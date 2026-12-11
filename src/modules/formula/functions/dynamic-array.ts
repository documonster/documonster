/**
 * Dynamic Array Functions — Native RuntimeValue Implementation
 */

import {
  asArrayArg,
  columnVector,
  forEachRun,
  getCell,
  rowVector,
  stripErrorCells,
  stripHiddenRowCells,
  stripSubtotalMaskedCells
} from "@formula/functions/_shared";
import {
  fnSUM,
  fnAVERAGE,
  fnMIN,
  fnMAX,
  fnCOUNT,
  fnCOUNTA,
  fnPRODUCT
} from "@formula/functions/math";
import {
  fnSTDEV,
  fnSTDEVP,
  fnVAR,
  fnVARP,
  fnMEDIAN,
  fnLARGE,
  fnSMALL,
  fnMODE,
  fnPERCENTILE,
  fnPERCENTILEEXC,
  fnQUARTILE,
  fnQUARTILEEXC
} from "@formula/functions/statistical";
import type { RuntimeValue, ScalarValue, ArrayValue } from "@formula/runtime/values";
import {
  RVKind,
  ERRORS,
  compareScalarsSameKind,
  rvNumber,
  rvArray,
  toNumberRV,
  toBooleanRV,
  topLeft,
  isError,
  isArray,
  arrayCell,
  BLANK,
  rvSparseArray,
  sameScalar,
  storedWidth,
  subArray
} from "@formula/runtime/values";

function isScalarError(v: ScalarValue): boolean {
  return v.kind === RVKind.Error;
}
function isScalarBlankOrEmpty(v: ScalarValue): boolean {
  return v.kind === RVKind.Blank || (v.kind === RVKind.String && v.value === "");
}

/**
 * Kind-priority ordering for cross-type sorting.
 *
 * `compareScalarsSameKind` returns `NaN` when the two operands have
 * different kinds, so SORT/SORTBY need a deterministic tiebreak. Excel's
 * workbook-grade sort groups values by kind — Numbers before Strings,
 * Strings before Booleans, Booleans before Blanks/Errors — which is the
 * priority we encode here.
 */
function kindPriority(k: RVKind): number {
  switch (k) {
    case RVKind.Number:
      return 0;
    case RVKind.String:
      return 1;
    case RVKind.Boolean:
      return 2;
    case RVKind.Blank:
      return 3;
    case RVKind.Error:
      return 4;
    default:
      return 5;
  }
}

/**
 * Locale-independent comparator for SORT / SORTBY.
 *
 * Uses `compareScalarsSameKind` for same-kind ordering (strings compared
 * case-insensitively, not via `localeCompare`, so results are stable
 * across machines) and falls back to `kindPriority` when the operands
 * differ in kind.
 */
function compareForSort(a: ScalarValue, b: ScalarValue): number {
  if (a.kind !== b.kind) {
    return kindPriority(a.kind) - kindPriority(b.kind);
  }
  const cmp = compareScalarsSameKind(a, b);
  return Number.isNaN(cmp) ? 0 : cmp;
}

export function fnFILTER(args: RuntimeValue[]): RuntimeValue {
  const dataArr = asArrayArg(args[0]);
  const includeArr = asArrayArg(args[1]);
  if (isError(dataArr)) {
    return dataArr;
  }
  if (isError(includeArr)) {
    return includeArr;
  }
  const ifEmpty = args.length > 2 && args[2].kind !== RVKind.Blank ? topLeft(args[2]) : null;

  // Decide filter orientation from the include vector's shape:
  //   - N×1 vector matching data.height → ROW filter (classic).
  //   - 1×N vector matching data.width  → COL filter (Excel supports
  //     both; previously we hard-required the row shape and silently
  //     rejected column filters with #VALUE!).
  // A 1×1 include vector is treated as a row filter over 1 row.
  const isRowFilter = includeArr.width === 1 && includeArr.height === dataArr.height;
  const isColFilter = !isRowFilter && includeArr.height === 1 && includeArr.width === dataArr.width;
  if (!isRowFilter && !isColFilter) {
    return ERRORS.VALUE;
  }

  const cellIsTruthy = (cell: ScalarValue): RuntimeValue | boolean => {
    if (cell.kind === RVKind.Error) {
      return cell;
    }
    if (cell.kind === RVKind.Boolean) {
      return cell.value;
    }
    if (cell.kind === RVKind.Number) {
      return cell.value !== 0;
    }
    // Blank / String / anything else → treated as FALSE.
    return false;
  };

  if (isRowFilter) {
    const resultRows: ScalarValue[][] = [];
    // The rows past the include vector's stored cells share one include value, so they are
    // kept or dropped together.
    let failure: RuntimeValue | undefined;
    forEachRun(columnVector(includeArr, 0), (cell, first, count) => {
      const truthy = cellIsTruthy(cell);
      if (typeof truthy !== "boolean") {
        failure = truthy;
        return false;
      }
      for (let r = first; truthy && r < first + count; r++) {
        const row: ScalarValue[] = [];
        for (let c = 0; c < dataArr.width; c++) {
          row.push(getCell(dataArr, r, c));
        }
        resultRows.push(row);
      }
      return true;
    });
    if (failure) {
      return failure;
    }
    if (resultRows.length === 0) {
      return ifEmpty !== null ? rvArray([[ifEmpty]]) : ERRORS.CALC;
    }
    return rvArray(resultRows);
  }

  // Column filter — pick a subset of columns across every row.
  const keepCols: number[] = [];
  let failure: RuntimeValue | undefined;
  forEachRun(rowVector(includeArr, 0), (cell, first, count) => {
    const truthy = cellIsTruthy(cell);
    if (typeof truthy !== "boolean") {
      failure = truthy;
      return false;
    }
    for (let c = first; truthy && c < first + count; c++) {
      keepCols.push(c);
    }
    return true;
  });
  if (failure) {
    return failure;
  }
  if (keepCols.length === 0) {
    return ifEmpty !== null ? rvArray([[ifEmpty]]) : ERRORS.CALC;
  }
  // Every row of the data past its stored rows is its fill, and so is every row of the result.
  const resultRows: ScalarValue[][] = [];
  const rowsToRead = dataArr.rows.length;
  for (let r = 0; r < rowsToRead; r++) {
    const row: ScalarValue[] = new Array<ScalarValue>(keepCols.length);
    for (let i = 0; i < keepCols.length; i++) {
      row[i] = getCell(dataArr, r, keepCols[i]);
    }
    resultRows.push(row);
  }
  return dataArr.fill === undefined
    ? rvArray(resultRows)
    : rvSparseArray(resultRows, dataArr.height, keepCols.length, dataArr.fill);
}

export function fnSORT(args: RuntimeValue[]): RuntimeValue {
  const dataArr = asArrayArg(args[0]);
  if (isError(dataArr)) {
    return dataArr;
  }
  const sortIndexV =
    args.length > 1 && args[1].kind !== RVKind.Blank ? toNumberRV(topLeft(args[1])) : rvNumber(1);
  if (isError(sortIndexV)) {
    return sortIndexV;
  }
  // Blank `sort_order` → Excel's default 1 (ascending). Without this
  // guard the blank coerces through `toNumberRV` to 0, which multiplies
  // the comparator output and produces a no-op sort — every pair is
  // treated as equal and the output order is engine-defined noise.
  const sortOrderV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(1);
  if (isError(sortOrderV)) {
    return sortOrderV;
  }
  // Excel restricts `sort_order` to exactly 1 or -1; any other integer
  // (0, 2, 3, …) is #VALUE!. Previously zero silently disabled the sort.
  if (sortOrderV.value !== 1 && sortOrderV.value !== -1) {
    return ERRORS.VALUE;
  }
  const byColV =
    args.length > 3
      ? toBooleanRV(topLeft(args[3]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(byColV)) {
    return byColV;
  }
  // Truncate the index so fractional inputs don't silently become NaN
  // when used as array subscripts. Then bounds-check against the axis
  // SORT will actually walk — this turns `SORT(arr, 0)` / out-of-range
  // values into the documented #VALUE! instead of a soft-fail.
  const sortIndex = Math.trunc(sortIndexV.value);
  if (byColV.value) {
    if (sortIndex < 1 || sortIndex > dataArr.height) {
      return ERRORS.VALUE;
    }
    const colIndices = Array.from({ length: dataArr.width }, (_, i) => i);
    const rowIdx = sortIndex - 1;
    colIndices.sort((a, b) => {
      const va = getCell(dataArr, rowIdx, a);
      const vb = getCell(dataArr, rowIdx, b);
      return compareForSort(va, vb) * sortOrderV.value;
    });
    // The rows past the stored ones are the fill, in any order of columns.
    const rows: ScalarValue[][] = [];
    for (let r = 0; r < dataArr.rows.length; r++) {
      rows.push(colIndices.map(c => getCell(dataArr, r, c)));
    }
    return rvSparseArray(rows, dataArr.height, dataArr.width, dataArr.fill ?? BLANK);
  }
  if (sortIndex < 1 || sortIndex > dataArr.width) {
    return ERRORS.VALUE;
  }
  const col = sortIndex - 1;
  const stored = dataArr.rows.length;
  const order = rowOrder(dataArr.height, stored);
  order.sort(
    (a, b) => compareForSort(getCell(dataArr, a, col), getCell(dataArr, b, col)) * sortOrderV.value
  );
  return rowsInOrder(dataArr, order, stored);
}

/**
 * The row indices to sort: those of the first `stored` rows, and — when there are more rows —
 * `stored` once, for all of them: they are alike, so they sort as one. `Array.prototype.sort` is
 * stable, and their index is after every stored row's, so they keep their place among rows that
 * sort equal to them, as each of them would.
 */
function rowOrder(height: number, stored: number): number[] {
  return Array.from({ length: Math.min(height, stored + 1) }, (_, i) => i);
}

/**
 * The rows of `arr` in `order` (from `rowOrder`): index `stored`, if present, is every row from
 * `stored` on. Coming last, they stay out of the result's stored rows.
 */
function rowsInOrder(arr: ArrayValue, order: readonly number[], stored: number): ArrayValue {
  const rows: ScalarValue[][] = [];
  const readRow = (r: number) => Array.from({ length: arr.width }, (_, c) => getCell(arr, r, c));
  for (let i = 0; i < order.length; i++) {
    if (order[i] < stored) {
      rows.push(readRow(order[i]));
    } else if (i === order.length - 1) {
      return rvSparseArray(rows, arr.height, arr.width, arr.fill ?? BLANK);
    } else {
      const fillRow = readRow(order[i]);
      for (let r = stored; r < arr.height; r++) {
        rows.push(fillRow);
      }
    }
  }
  return rvArray(rows);
}

export function fnUNIQUE(args: RuntimeValue[]): RuntimeValue {
  const dataArr = asArrayArg(args[0]);
  if (isError(dataArr)) {
    return dataArr;
  }
  const byColV =
    args.length > 1
      ? toBooleanRV(topLeft(args[1]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(byColV)) {
    return byColV;
  }
  const exactlyOnceV =
    args.length > 2
      ? toBooleanRV(topLeft(args[2]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(exactlyOnceV)) {
    return exactlyOnceV;
  }
  if (byColV.value) {
    const transposed: ScalarValue[][] = [];
    for (let c = 0; c < dataArr.width; c++) {
      const col: ScalarValue[] = [];
      for (let r = 0; r < dataArr.height; r++) {
        col.push(getCell(dataArr, r, c));
      }
      transposed.push(col);
    }
    const unique = applyUnique(transposed, exactlyOnceV.value);
    if (unique.length === 0) {
      return ERRORS.VALUE;
    }
    const numRows = unique[0].length;
    const result: ScalarValue[][] = [];
    for (let r = 0; r < numRows; r++) {
      result.push(unique.map(ci => ci[r]));
    }
    return rvArray(result);
  }
  // The rows past the stored ones are all the fill row: one entry, counted as often as it occurs.
  const dataRows: ScalarValue[][] = [];
  const stored = dataArr.rows.length;
  for (let r = 0; r < stored; r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < dataArr.width; c++) {
      row.push(getCell(dataArr, r, c));
    }
    dataRows.push(row);
  }
  const repeats = new Array<number>(dataRows.length).fill(1);
  if (stored < dataArr.height) {
    dataRows.push(new Array<ScalarValue>(dataArr.width).fill(dataArr.fill ?? BLANK));
    repeats.push(dataArr.height - stored);
  }
  const result = applyUnique(dataRows, exactlyOnceV.value, repeats);
  return result.length > 0 ? rvArray(result) : ERRORS.VALUE;
}

/** The distinct rows of `rows`, in order; `repeats[i]` is how many times row `i` occurs (1). */
function applyUnique(
  rows: ScalarValue[][],
  exactlyOnce: boolean,
  repeats?: readonly number[]
): ScalarValue[][] {
  const keyCount = new Map<string, number>();
  const keyToRows = new Map<string, ScalarValue[]>();
  const order: string[] = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    // Key the row by (kind, textual form) per cell so that UNIQUE preserves
    // Excel's type-aware equality: the number `1` and the string `"1"` are
    // distinct entries. Without the kind prefix they would collide because
    // `toStringRV` renders both as `"1"`.
    const key = row.map(c => `${c.kind}\u0001${scalarUniqueKey(c)}`).join("\u0002");
    if (!keyCount.has(key)) {
      order.push(key);
      keyToRows.set(key, row);
    }
    keyCount.set(key, (keyCount.get(key) ?? 0) + (repeats?.[i] ?? 1));
  }
  const result: ScalarValue[][] = [];
  for (const key of order) {
    if (exactlyOnce && (keyCount.get(key) ?? 0) > 1) {
      continue;
    }
    result.push(keyToRows.get(key)!);
  }
  return result;
}

/**
 * Produce a string that fully identifies a scalar for equality purposes,
 * distinguishing kinds that stringify identically but must not merge.
 */
function scalarUniqueKey(v: ScalarValue): string {
  if (v.kind === RVKind.Number) {
    // Using `toString` instead of localised formatting keeps NaN/Infinity
    // / -0 distinguishable from `0`, which matters for exact duplication
    // detection.
    return Object.is(v.value, -0) ? "-0" : String(v.value);
  }
  if (v.kind === RVKind.Boolean) {
    return v.value ? "1" : "0";
  }
  if (v.kind === RVKind.Error) {
    return v.code;
  }
  if (v.kind === RVKind.Blank) {
    return "";
  }
  return v.value.toLowerCase();
}

export function fnSORTBY(args: RuntimeValue[]): RuntimeValue {
  const dataArr = asArrayArg(args[0]);
  if (isError(dataArr)) {
    return dataArr;
  }
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  // Each `by_array` is one column as tall as `array` (it sorts the rows) or one row as wide
  // as it (it sorts the columns), and every key sorts the same way; anything else is #VALUE!.
  // A key one column wide is a column — a single value too — so `SORTBY(A1:A3, A1)` is
  // #VALUE!. Keys used to be read as columns whatever their shape, a missing cell as blank.
  const sortKeys: { arr: ArrayValue; order: number }[] = [];
  let byColumns: boolean | undefined;
  for (let i = 1; i < args.length; i += 2) {
    const keyArr = asArrayArg(args[i]);
    if (isError(keyArr)) {
      return keyArr;
    }
    const keyByColumns = keyArr.width !== 1;
    const fits = keyByColumns
      ? keyArr.height === 1 && keyArr.width === dataArr.width
      : keyArr.height === dataArr.height;
    if (!fits || (byColumns !== undefined && byColumns !== keyByColumns)) {
      return ERRORS.VALUE;
    }
    byColumns = keyByColumns;
    // Blank order → default 1 (ascending); anything other than ±1 is
    // #VALUE!. Mirrors the SORT validation — a blank used to produce
    // 0 via `toNumberRV`, silently disabling the sort key.
    const orderV =
      i + 1 < args.length && args[i + 1].kind !== RVKind.Blank
        ? toNumberRV(topLeft(args[i + 1]))
        : rvNumber(1);
    if (isError(orderV)) {
      return orderV;
    }
    if (orderV.value !== 1 && orderV.value !== -1) {
      return ERRORS.VALUE;
    }
    sortKeys.push({ arr: keyArr, order: orderV.value });
  }
  const columns = byColumns === true;
  // Sorting rows, the rows past every array's stored ones are alike and sort as one (`rowOrder`).
  const stored = columns
    ? dataArr.width
    : Math.max(dataArr.rows.length, ...sortKeys.map(sk => sk.arr.rows.length));
  const order = columns
    ? Array.from({ length: dataArr.width }, (_, i) => i)
    : rowOrder(dataArr.height, stored);
  // `Array.prototype.sort` is stable, so equal keys keep their order, as in Excel.
  order.sort((a, b) => {
    for (const sk of sortKeys) {
      const va = columns ? getCell(sk.arr, 0, a) : getCell(sk.arr, a, 0);
      const vb = columns ? getCell(sk.arr, 0, b) : getCell(sk.arr, b, 0);
      const cmp = compareForSort(va, vb);
      if (cmp !== 0) {
        return cmp * sk.order;
      }
    }
    return 0;
  });
  if (!columns) {
    return rowsInOrder(dataArr, order, stored);
  }
  const rows: ScalarValue[][] = [];
  for (let r = 0; r < dataArr.height; r++) {
    rows.push(order.map(c => getCell(dataArr, r, c)));
  }
  return rvArray(rows);
}

export function fnSUBTOTAL(args: RuntimeValue[]): RuntimeValue {
  const funcNumV = toNumberRV(topLeft(args[0]));
  if (isError(funcNumV)) {
    return funcNumV;
  }
  // Excel skips cells whose own formula is SUBTOTAL/AGGREGATE to avoid
  // double-counting when an outer aggregate spans a totals row or another
  // subtotal cell. `buildRangeArray` marks those cells via
  // `subtotalMask`; we strip them here before handing off to the
  // underlying aggregator.
  let dataArgs = stripSubtotalMaskedCells(args.slice(1));
  // Truncate toward zero: Excel rejects non-integer function codes, so
  // `SUBTOTAL(9.5, …)` should behave as `SUBTOTAL(9, …)` rather than
  // slipping through the switch and returning #VALUE!. (R6-P1-9)
  const rawFn = Math.trunc(funcNumV.value);
  const fn = rawFn > 100 ? rawFn - 100 : rawFn;
  // The 1xx variants (101-111) additionally skip hidden rows. Excel's
  // plain 1-11 codes only skip filter-hidden rows — but our worksheet
  // model carries a single `row.hidden` boolean that conflates the two
  // states, so we apply hidden-row stripping only to the 1xx variants
  // (matching manual-hide semantics; filter-hide remains a limitation
  // at the adapter layer, not here).
  if (rawFn > 100) {
    dataArgs = stripHiddenRowCells(dataArgs);
  }
  switch (fn) {
    case 1:
      return fnAVERAGE(dataArgs);
    case 2:
      return fnCOUNT(dataArgs);
    case 3:
      return fnCOUNTA(dataArgs);
    case 4:
      return fnMAX(dataArgs);
    case 5:
      return fnMIN(dataArgs);
    case 6:
      return fnPRODUCT(dataArgs);
    case 7:
      return fnSTDEV(dataArgs);
    case 8:
      return fnSTDEVP(dataArgs);
    case 9:
      return fnSUM(dataArgs);
    case 10:
      return fnVAR(dataArgs);
    case 11:
      return fnVARP(dataArgs);
    default:
      return ERRORS.VALUE;
  }
}

export function fnAGGREGATE(args: RuntimeValue[]): RuntimeValue {
  const funcNumV = toNumberRV(topLeft(args[0]));
  if (isError(funcNumV)) {
    return funcNumV;
  }
  // Resolve the "options" parameter (arg[1]). Excel's option codes
  // (0–7) control which cells to skip:
  //   0 or omitted → ignore nested SUBTOTAL/AGGREGATE
  //   1 → ignore hidden rows + nested
  //   2 → ignore errors + nested
  //   3 → ignore hidden rows + errors + nested
  //   4 → ignore nothing
  //   5 → ignore hidden rows (keep nested)
  //   6 → ignore errors (keep nested)
  //   7 → ignore hidden rows + errors (keep nested)
  const optV = args[1] !== undefined ? toNumberRV(topLeft(args[1])) : undefined;
  if (optV && isError(optV)) {
    return optV;
  }
  const option = optV ? Math.trunc(optV.value) : 0;
  const skipNested = option <= 3; // 0,1,2,3 skip nested SUBTOTAL/AGGREGATE
  const skipHidden = option === 1 || option === 3 || option === 5 || option === 7;
  const skipErrors = option === 2 || option === 3 || option === 6 || option === 7;
  let dataArgs = args.slice(2);
  if (skipNested) {
    dataArgs = stripSubtotalMaskedCells(dataArgs);
  }
  if (skipHidden) {
    dataArgs = stripHiddenRowCells(dataArgs);
  }
  if (skipErrors) {
    dataArgs = stripErrorCells(dataArgs);
  }
  // Excel rejects non-integer function codes; truncate toward zero
  // so AGGREGATE(9.5, …) behaves as AGGREGATE(9, …), matching SUBTOTAL.
  const fnCode = Math.trunc(funcNumV.value);
  switch (fnCode) {
    case 1:
      return fnAVERAGE(dataArgs);
    case 2:
      return fnCOUNT(dataArgs);
    case 3:
      return fnCOUNTA(dataArgs);
    case 4:
      return fnMAX(dataArgs);
    case 5:
      return fnMIN(dataArgs);
    case 6:
      return fnPRODUCT(dataArgs);
    case 7:
      return fnSTDEV(dataArgs);
    case 8:
      return fnSTDEVP(dataArgs);
    case 9:
      return fnSUM(dataArgs);
    case 10:
      return fnVAR(dataArgs);
    case 11:
      return fnVARP(dataArgs);
    case 12:
      return fnMEDIAN(dataArgs);
    case 13:
      return fnMODE(dataArgs);
    case 14:
      return fnLARGE(dataArgs);
    case 15:
      return fnSMALL(dataArgs);
    case 16:
      return fnPERCENTILE(dataArgs);
    case 17:
      return fnQUARTILE(dataArgs);
    case 18:
      return fnPERCENTILEEXC(dataArgs);
    case 19:
      return fnQUARTILEEXC(dataArgs);
    default:
      return ERRORS.VALUE;
  }
}

export function fnSEQUENCE(args: RuntimeValue[]): RuntimeValue {
  const rowsV = toNumberRV(topLeft(args[0]));
  if (isError(rowsV)) {
    return rowsV;
  }
  // Blank `cols` / `start` / `step` → Excel defaults 1 / 1 / 1. Without
  // the blank guards, `SEQUENCE(5, )` coerces blank → 0 → `colCount < 1`
  // → #NUM! instead of Excel's single-column sequence.
  const colsV =
    args.length > 1 && args[1].kind !== RVKind.Blank ? toNumberRV(topLeft(args[1])) : rvNumber(1);
  if (isError(colsV)) {
    return colsV;
  }
  const startV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(1);
  if (isError(startV)) {
    return startV;
  }
  const stepV =
    args.length > 3 && args[3].kind !== RVKind.Blank ? toNumberRV(topLeft(args[3])) : rvNumber(1);
  if (isError(stepV)) {
    return stepV;
  }
  // Excel truncates row/col counts toward zero and rejects anything
  // below 1. Without this guard `SEQUENCE(-3)` would produce an empty
  // ArrayValue which breaks downstream rectangularisation, and
  // `SEQUENCE(2.5, 2)` would generate 3 rows instead of Excel's 2.
  const rowCount = Math.trunc(rowsV.value);
  const colCount = Math.trunc(colsV.value);
  if (!Number.isFinite(rowCount) || !Number.isFinite(colCount) || rowCount < 1 || colCount < 1) {
    return ERRORS.NUM;
  }
  // Bound the output to the same 10M-cell budget the rest of the array
  // pipeline uses. SEQUENCE(1e9, 1e9) would otherwise try to allocate
  // 1e18 scalars before OOM-ing (R6-P1-4).
  if (rowCount * colCount > 10_000_000) {
    return ERRORS.NUM;
  }
  const result: ScalarValue[][] = [];
  let val = startV.value;
  for (let r = 0; r < rowCount; r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < colCount; c++) {
      row.push(rvNumber(val));
      val += stepV.value;
    }
    result.push(row);
  }
  return rvArray(result);
}

export function fnRANDARRAY(args: RuntimeValue[]): RuntimeValue {
  // Each arg has a distinct Excel default; blank must be distinguished
  // from an explicit 0, which would cause rows/cols validation to
  // reject the call. Blanks → engine defaults (rows=1, cols=1, min=0,
  // max=1, whole=FALSE).
  const rowsV =
    args.length > 0 && args[0].kind !== RVKind.Blank ? toNumberRV(topLeft(args[0])) : rvNumber(1);
  if (isError(rowsV)) {
    return rowsV;
  }
  const colsV =
    args.length > 1 && args[1].kind !== RVKind.Blank ? toNumberRV(topLeft(args[1])) : rvNumber(1);
  if (isError(colsV)) {
    return colsV;
  }
  const minV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(0);
  if (isError(minV)) {
    return minV;
  }
  const maxV =
    args.length > 3 && args[3].kind !== RVKind.Blank ? toNumberRV(topLeft(args[3])) : rvNumber(1);
  if (isError(maxV)) {
    return maxV;
  }
  const wholeV =
    args.length > 4 && args[4].kind !== RVKind.Blank
      ? toBooleanRV(topLeft(args[4]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(wholeV)) {
    return wholeV;
  }
  const rowCount = Math.trunc(rowsV.value);
  const colCount = Math.trunc(colsV.value);
  // Excel rejects rows/cols < 1 and min > max with #VALUE!, and when the
  // `whole` flag is TRUE it additionally requires integer min/max.
  if (
    !Number.isFinite(rowCount) ||
    !Number.isFinite(colCount) ||
    rowCount < 1 ||
    colCount < 1 ||
    minV.value > maxV.value
  ) {
    return ERRORS.VALUE;
  }
  if (wholeV.value && (!Number.isInteger(minV.value) || !Number.isInteger(maxV.value))) {
    return ERRORS.VALUE;
  }
  // Same 10M-cell budget as SEQUENCE / MAKEARRAY / broadcastBinaryOp —
  // otherwise `RANDARRAY(1e6, 1e6)` OOMs the host. (R6-P1-4)
  if (rowCount * colCount > 10_000_000) {
    return ERRORS.NUM;
  }
  const result: ScalarValue[][] = [];
  for (let r = 0; r < rowCount; r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < colCount; c++) {
      if (wholeV.value) {
        // Draw a uniform integer in [min, max] inclusive. The old code
        // did `Math.floor(min + random() * (max - min))` which excluded
        // `max` almost always.
        const span = maxV.value - minV.value + 1;
        row.push(rvNumber(minV.value + Math.floor(Math.random() * span)));
      } else {
        row.push(rvNumber(minV.value + Math.random() * (maxV.value - minV.value)));
      }
    }
    result.push(row);
  }
  return rvArray(result);
}

/** The cells TOCOL / TOROW leave out for `ignore`: 1 blanks, 2 errors, 3 both. */
function ignoredCells(ignore: number): (v: ScalarValue) => boolean {
  return v =>
    ((ignore === 1 || ignore === 3) && isScalarBlankOrEmpty(v)) ||
    ((ignore === 2 || ignore === 3) && isScalarError(v));
}

/**
 * How much of `arr` a reader that passes over the cells `ignored` accepts must visit: the stored
 * block when every cell outside it is such a cell, the whole array otherwise.
 */
function readBlock(
  arr: ArrayValue,
  ignored: (v: ScalarValue) => boolean
): { height: number; width: number } {
  return arr.fill !== undefined && ignored(arr.fill)
    ? { height: arr.rows.length, width: storedWidth(arr) }
    : arr;
}

export function fnTOCOL(args: RuntimeValue[]): RuntimeValue {
  if (!isArray(args[0])) {
    return rvArray([[topLeft(args[0])]]);
  }
  const arr = args[0] as ArrayValue;
  const ignoreV = args.length > 1 ? toNumberRV(topLeft(args[1])) : rvNumber(0);
  if (isError(ignoreV)) {
    return ignoreV;
  }
  const scanV =
    args.length > 2
      ? toBooleanRV(topLeft(args[2]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(scanV)) {
    return scanV;
  }
  const result: ScalarValue[][] = [];
  const ignored = ignoredCells(ignoreV.value);
  const addCell = (v: ScalarValue) => {
    if (!ignored(v)) {
      result.push([v]);
    }
  };
  // When the cells outside the stored block are ignored, only the stored block is read.
  const { height, width } = readBlock(arr, ignored);
  if (scanV.value) {
    for (let c = 0; c < width; c++) {
      for (let r = 0; r < height; r++) {
        addCell(getCell(arr, r, c));
      }
    }
  } else {
    for (let r = 0; r < height; r++) {
      for (let c = 0; c < width; c++) {
        addCell(getCell(arr, r, c));
      }
    }
  }
  return result.length > 0 ? rvArray(result) : ERRORS.CALC;
}

export function fnTOROW(args: RuntimeValue[]): RuntimeValue {
  if (!isArray(args[0])) {
    return rvArray([[topLeft(args[0])]]);
  }
  const arr = args[0] as ArrayValue;
  const ignoreV = args.length > 1 ? toNumberRV(topLeft(args[1])) : rvNumber(0);
  if (isError(ignoreV)) {
    return ignoreV;
  }
  const scanV =
    args.length > 2
      ? toBooleanRV(topLeft(args[2]))
      : { kind: RVKind.Boolean as const, value: false };
  if (isError(scanV)) {
    return scanV;
  }
  const result: ScalarValue[] = [];
  const ignored = ignoredCells(ignoreV.value);
  const addCell = (v: ScalarValue) => {
    if (!ignored(v)) {
      result.push(v);
    }
  };
  // When the cells outside the stored block are ignored, only the stored block is read.
  const { height, width } = readBlock(arr, ignored);
  if (scanV.value) {
    for (let c = 0; c < width; c++) {
      for (let r = 0; r < height; r++) {
        addCell(getCell(arr, r, c));
      }
    }
  } else {
    for (let r = 0; r < height; r++) {
      for (let c = 0; c < width; c++) {
        addCell(getCell(arr, r, c));
      }
    }
  }
  return result.length > 0 ? rvArray([result]) : ERRORS.CALC;
}

export function fnCHOOSEROWS(args: RuntimeValue[]): RuntimeValue {
  const d = asArrayArg(args[0]);
  if (isError(d)) {
    return d;
  }
  const result: ScalarValue[][] = [];
  for (let i = 1; i < args.length; i++) {
    const nV = toNumberRV(topLeft(args[i]));
    if (isError(nV)) {
      return nV;
    }
    // Excel truncates toward zero before the bounds check; without this,
    // `CHOOSEROWS(A1:A5, 2.5)` would compute `idx = 1.5` and end up
    // reading `d.rows[1.5]` (= undefined), throwing on the next index.
    const raw = Math.trunc(nV.value);
    if (raw === 0) {
      return ERRORS.VALUE;
    }
    const idx = raw > 0 ? raw - 1 : d.height + raw;
    if (idx < 0 || idx >= d.height) {
      return ERRORS.VALUE;
    }
    const row: ScalarValue[] = [];
    for (let c = 0; c < d.width; c++) {
      row.push(getCell(d, idx, c));
    }
    result.push(row);
  }
  return rvArray(result);
}

export function fnCHOOSECOLS(args: RuntimeValue[]): RuntimeValue {
  const d = asArrayArg(args[0]);
  if (isError(d)) {
    return d;
  }
  const ci: number[] = [];
  for (let i = 1; i < args.length; i++) {
    const nV = toNumberRV(topLeft(args[i]));
    if (isError(nV)) {
      return nV;
    }
    // Truncate fractional indices before the bounds check — see CHOOSEROWS
    // for the rationale (fractional indices silently crash getCell).
    const raw = Math.trunc(nV.value);
    if (raw === 0) {
      return ERRORS.VALUE;
    }
    const idx = raw > 0 ? raw - 1 : d.width + raw;
    if (idx < 0 || idx >= d.width) {
      return ERRORS.VALUE;
    }
    ci.push(idx);
  }
  // The rows past the stored ones are the fill, in any columns.
  const result: ScalarValue[][] = [];
  for (let r = 0; r < d.rows.length; r++) {
    result.push(ci.map(c => getCell(d, r, c)));
  }
  return rvSparseArray(result, d.height, ci.length, d.fill ?? BLANK);
}

export function fnVSTACK(args: RuntimeValue[]): RuntimeValue {
  const rows: ScalarValue[][] = [];
  let maxWidth = 0;
  let height = 0;
  for (const a of args) {
    const h = a.kind === RVKind.Array ? a.height : 1;
    height += h;
    if (h > 0) {
      maxWidth = Math.max(maxWidth, a.kind === RVKind.Array ? a.width : 1);
    }
  }
  if (height === 0) {
    return ERRORS.VALUE;
  }
  // The last array's rows past its stored ones end the result and stay its fill — when it is as
  // wide as the result, so that those rows need no padding. Every other array is read whole, as
  // its rows come before others: `VSTACK(A:A, B1)` is a million rows stored.
  const last = args[args.length - 1];
  const tailFill = last.kind === RVKind.Array && last.width === maxWidth ? last.fill : undefined;
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a.kind === RVKind.Array) {
      // By position: the same array can be passed more than once (`VSTACK(x, x)`).
      const readTo = tailFill !== undefined && i === args.length - 1 ? a.rows.length : a.height;
      for (let r = 0; r < readTo; r++) {
        const row: ScalarValue[] = [];
        for (let c = 0; c < a.width; c++) {
          row.push(arrayCell(a, r, c));
        }
        rows.push(row);
      }
    } else {
      rows.push([topLeft(a)]);
    }
  }
  // Pad with #N/A (not BLANK) to match Excel, and to stay symmetric with
  // HSTACK's existing behaviour. The previous code left short rows to be
  // rectangularised by `rvArray`, which used BLANK — visually wrong and
  // inconsistent with how HSTACK reports "missing" cells.
  for (const row of rows) {
    while (row.length < maxWidth) {
      row.push(ERRORS.NA);
    }
  }
  return tailFill !== undefined ? rvSparseArray(rows, height, maxWidth, tailFill) : rvArray(rows);
}

export function fnHSTACK(args: RuntimeValue[]): RuntimeValue {
  let maxRows = 0;
  const arrays: ArrayValue[] = [];
  for (const a of args) {
    if (a.kind === RVKind.Array) {
      arrays.push(a);
      if (a.height > maxRows) {
        maxRows = a.height;
      }
    } else {
      arrays.push(rvArray([[topLeft(a)]]));
      if (maxRows < 1) {
        maxRows = 1;
      }
    }
  }
  // When every array is as tall as the result and those that leave rows out fill them with the
  // same value, the rows past all of their stored ones are that value throughout. Otherwise every
  // row is read: `HSTACK(A:A, 1)` is a million rows stored.
  const fill = arrays.find(arr => arr.fill !== undefined)?.fill;
  const uniform =
    fill !== undefined &&
    arrays.every(
      arr => arr.height === maxRows && (arr.fill === undefined || sameScalar(arr.fill, fill))
    );
  const readTo = uniform ? Math.max(...arrays.map(arr => arr.rows.length)) : maxRows;
  const result: ScalarValue[][] = [];
  let width = 0;
  for (const arr of arrays) {
    width += arr.width;
  }
  for (let r = 0; r < readTo; r++) {
    const row: ScalarValue[] = [];
    for (const arr of arrays) {
      if (r < arr.height) {
        for (let c = 0; c < arr.width; c++) {
          row.push(arrayCell(arr, r, c));
        }
      } else {
        for (let c = 0; c < arr.width; c++) {
          row.push(ERRORS.NA);
        }
      }
    }
    result.push(row);
  }
  return uniform ? rvSparseArray(result, maxRows, width, fill) : rvArray(result);
}

export function fnTAKE(args: RuntimeValue[]): RuntimeValue {
  const d = asArrayArg(args[0]);
  if (isError(d)) {
    return d;
  }
  // An omitted `rows` / `columns` (`TAKE(a,,-2)`) arrives as Blank and keeps the whole
  // dimension; coerced, it would be 0 and leave nothing to take.
  const rowsV =
    args.length > 1 && args[1].kind !== RVKind.Blank
      ? toNumberRV(topLeft(args[1]))
      : rvNumber(d.height);
  if (isError(rowsV)) {
    return rowsV;
  }
  const colsV =
    args.length > 2 && args[2].kind !== RVKind.Blank
      ? toNumberRV(topLeft(args[2]))
      : rvNumber(d.width);
  if (isError(colsV)) {
    return colsV;
  }
  // Truncate toward zero before using these as array indices. Without
  // it, `TAKE(A1:A5, 2.7)` lands `rE = 2.7` in the slice bounds; V8
  // silently walks the integer range `0..2` but a misuse of the value
  // elsewhere (`d.rows[r]` with `r` fractional) would return undefined.
  const rows = Math.trunc(rowsV.value);
  const cols = Math.trunc(colsV.value);
  const rS = rows >= 0 ? 0 : Math.max(0, d.height + rows);
  const rE = rows >= 0 ? Math.min(rows, d.height) : d.height;
  const cS = cols >= 0 ? 0 : Math.max(0, d.width + cols);
  const cE = cols >= 0 ? Math.min(cols, d.width) : d.width;
  return rE > rS && cE > cS ? subArray(d, rS, rE, cS, cE) : ERRORS.CALC;
}

export function fnDROP(args: RuntimeValue[]): RuntimeValue {
  const d = asArrayArg(args[0]);
  if (isError(d)) {
    return d;
  }
  const rowsV = args.length > 1 ? toNumberRV(topLeft(args[1])) : rvNumber(0);
  if (isError(rowsV)) {
    return rowsV;
  }
  const colsV = args.length > 2 ? toNumberRV(topLeft(args[2])) : rvNumber(0);
  if (isError(colsV)) {
    return colsV;
  }
  // Truncate — see TAKE for rationale.
  const rows = Math.trunc(rowsV.value);
  const cols = Math.trunc(colsV.value);
  const rS = rows >= 0 ? rows : 0;
  const rE = rows >= 0 ? d.height : d.height + rows;
  const cS = cols >= 0 ? cols : 0;
  const cE = cols >= 0 ? d.width : d.width + cols;
  return rE > rS && cE > cS ? subArray(d, rS, rE, cS, cE) : ERRORS.CALC;
}

export function fnWRAPROWS(args: RuntimeValue[]): RuntimeValue {
  // `vector` must be one row or one column (a single value is one of each); a 2-D array is
  // #VALUE!, as Microsoft documents. It used to be flattened row by row.
  const arr = asArrayArg(args[0]);
  if (isError(arr)) {
    return arr;
  }
  if (arr.height !== 1 && arr.width !== 1) {
    return ERRORS.VALUE;
  }
  const flat: ScalarValue[] = [];
  for (let r = 0; r < arr.height; r++) {
    for (let c = 0; c < arr.width; c++) {
      flat.push(getCell(arr, r, c));
    }
  }
  const wcV = toNumberRV(topLeft(args[1]));
  if (isError(wcV)) {
    return wcV;
  }
  // Truncate toward zero before using as a stride — `i += 2.5` and
  // `row.length < 2.5` work by accidental float coercion in V8, but the
  // intent is an integer wrap width; encode it explicitly.
  const wc = Math.trunc(wcV.value);
  // Microsoft: #NUM! when wrap_count is less than 1.
  if (wc < 1) {
    return ERRORS.NUM;
  }
  const pad: ScalarValue = args.length > 2 ? topLeft(args[2]) : ERRORS.NA;
  const result: ScalarValue[][] = [];
  for (let i = 0; i < flat.length; i += wc) {
    const row = flat.slice(i, i + wc);
    while (row.length < wc) {
      row.push(pad);
    }
    result.push(row);
  }
  return rvArray(result);
}

export function fnWRAPCOLS(args: RuntimeValue[]): RuntimeValue {
  // `vector` must be one row or one column (a single value is one of each); a 2-D array is
  // #VALUE!, as Microsoft documents. It used to be flattened row by row.
  const arr = asArrayArg(args[0]);
  if (isError(arr)) {
    return arr;
  }
  if (arr.height !== 1 && arr.width !== 1) {
    return ERRORS.VALUE;
  }
  const flat: ScalarValue[] = [];
  for (let r = 0; r < arr.height; r++) {
    for (let c = 0; c < arr.width; c++) {
      flat.push(getCell(arr, r, c));
    }
  }
  const wcV = toNumberRV(topLeft(args[1]));
  if (isError(wcV)) {
    return wcV;
  }
  const wc = Math.trunc(wcV.value);
  // Microsoft: #NUM! when wrap_count is less than 1.
  if (wc < 1) {
    return ERRORS.NUM;
  }
  const pad: ScalarValue = args.length > 2 ? topLeft(args[2]) : ERRORS.NA;
  const numCols = Math.ceil(flat.length / wc);
  const result: ScalarValue[][] = [];
  for (let r = 0; r < wc; r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < numCols; c++) {
      const idx = c * wc + r;
      row.push(idx < flat.length ? flat[idx] : pad);
    }
    result.push(row);
  }
  return rvArray(result);
}

export function fnEXPAND(args: RuntimeValue[]): RuntimeValue {
  const d = asArrayArg(args[0]);
  if (isError(d)) {
    return d;
  }
  // An omitted `rows` / `columns` (`EXPAND(a,,3)`) arrives as Blank and keeps the source's size.
  const rowsV =
    args.length > 1 && args[1].kind !== RVKind.Blank
      ? toNumberRV(topLeft(args[1]))
      : rvNumber(d.height);
  if (isError(rowsV)) {
    return rowsV;
  }
  const colsV =
    args.length > 2 && args[2].kind !== RVKind.Blank
      ? toNumberRV(topLeft(args[2]))
      : rvNumber(d.width);
  if (isError(colsV)) {
    return colsV;
  }
  // Excel requires the target to be at least as large as the source, and
  // both dimensions to be positive. Without Math.trunc the inner loop
  // runs `c < rowsV.value` comparisons against a float, which produces
  // an off-by-one depending on the fractional part (R6-P1-5).
  const rowCount = Math.trunc(rowsV.value);
  const colCount = Math.trunc(colsV.value);
  if (
    !Number.isFinite(rowCount) ||
    !Number.isFinite(colCount) ||
    rowCount < d.height ||
    colCount < d.width
  ) {
    return ERRORS.VALUE;
  }
  // Cap the output size to the same 10M-cell budget the other dynamic
  // array producers use (see MAKEARRAY, broadcastBinaryOp).
  if (rowCount * colCount > 10_000_000) {
    return ERRORS.NUM;
  }
  const pad: ScalarValue = args.length > 3 ? topLeft(args[3]) : ERRORS.NA;
  const result: ScalarValue[][] = [];
  for (let r = 0; r < rowCount; r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < colCount; c++) {
      row.push(r < d.height && c < d.width ? getCell(d, r, c) : pad);
    }
    result.push(row);
  }
  return rvArray(result);
}
