/**
 * Lookup / Reference Functions — Native RuntimeValue Implementation
 */

import type { CellVector } from "@formula/functions/_shared";
import {
  asArrayArg,
  columnVector,
  excelWildcardToRegex,
  findFirst,
  findLast,
  forEachRun,
  getCell,
  hasUnescapedWildcard,
  rowVector,
  unescapeExcelWildcard
} from "@formula/functions/_shared";
import type { RuntimeValue, ScalarValue, ArrayValue, ErrorValue } from "@formula/runtime/values";
import {
  RVKind,
  ERRORS,
  rvNumber,
  rvString,
  rvArray,
  toNumberRV,
  toBooleanRV,
  toStringRV,
  topLeft,
  scalarEquals,
  compareScalarsSameKind,
  isError,
  isArray,
  arrayCell,
  rvSparseArray,
  storedWidth,
  subArray
} from "@formula/runtime/values";

// ============================================================================
// Helpers
// ============================================================================

/** Compare two scalar values for same-type ordering. */
function sameType(a: ScalarValue, b: ScalarValue): boolean {
  return a.kind === b.kind;
}

function scalarIsString(
  v: ScalarValue
): v is { readonly kind: RVKind.String; readonly value: string } {
  return v.kind === RVKind.String;
}

// ============================================================================
// Functions
// ============================================================================

export function fnROW(args: RuntimeValue[]): RuntimeValue {
  // The reference-aware path is handled in evaluator.ts via tryEvaluateRefFunction.
  // This fallback is only reached when the argument is not a reference (e.g.
  // ROW(INDIRECT("A5")) or ROW({1,2,3})), which Excel rejects as #VALUE!.
  return ERRORS.VALUE;
}

export function fnCOLUMN(args: RuntimeValue[]): RuntimeValue {
  // See fnROW. Non-reference argument → #VALUE!.
  return ERRORS.VALUE;
}

export function fnROWS(args: RuntimeValue[]): RuntimeValue {
  const a = args[0];
  if (a.kind === RVKind.Array) {
    return rvNumber(a.height);
  }
  return rvNumber(1);
}

export function fnCOLUMNS(args: RuntimeValue[]): RuntimeValue {
  const a = args[0];
  if (a.kind === RVKind.Array) {
    return rvNumber(a.width);
  }
  return rvNumber(1);
}

/**
 * The cells `INDEX(array, row_num, [column_num])` selects from a `height` × `width` source, as
 * 0-based inclusive offsets — shared by the array form (which returns values) and the evaluator's
 * reference form (which returns a reference to them). `whole` when both indexes are 0 (or
 * omitted), which selects the source itself.
 */
export function selectIndexArea(
  height: number,
  width: number,
  rowArg: RuntimeValue | undefined,
  colArg: RuntimeValue | undefined
): { top: number; left: number; bottom: number; right: number; whole: boolean } | ErrorValue {
  // One row and no column_num: the one index counts along the row, as Microsoft documents
  // ("If array contains only one row or column, the corresponding row_num or column_num
  // argument is optional") — `INDEX({1,2},2)` is 2 and `INDEX(A1:C1,2)` is B1. A column
  // works this way already, its index being the row.
  if (height === 1 && width > 1 && rowArg !== undefined && colArg === undefined) {
    return selectIndexArea(height, width, rvNumber(1), rowArg);
  }
  const rowNumV = rowArg !== undefined ? toNumberRV(topLeft(rowArg)) : rvNumber(0);
  if (isError(rowNumV)) {
    return rowNumV;
  }
  // Excel truncates fractional indices toward zero before bounds checks.
  const rowNum = Math.trunc(rowNumV.value);
  const colNumV = colArg !== undefined ? toNumberRV(topLeft(colArg)) : rvNumber(0);
  if (isError(colNumV)) {
    return colNumV;
  }
  const colNum = Math.trunc(colNumV.value);
  if (rowNum < 0 || colNum < 0) {
    return ERRORS.VALUE;
  }
  if (rowNum > height || colNum > width) {
    return ERRORS.REF;
  }
  // 0 selects every row (column) — the whole column (row) of the other index.
  return {
    top: rowNum === 0 ? 0 : rowNum - 1,
    bottom: rowNum === 0 ? height - 1 : rowNum - 1,
    left: colNum === 0 ? 0 : colNum - 1,
    right: colNum === 0 ? width - 1 : colNum - 1,
    whole: rowNum === 0 && colNum === 0
  };
}

export function fnINDEX(args: RuntimeValue[]): RuntimeValue {
  // A single value is a 1×1 array, so `INDEX(A1, 2)` is #REF! rather than A1.
  const arr = asArrayArg(args[0]);
  if (isError(arr)) {
    return arr;
  }
  const sel = selectIndexArea(arr.height, arr.width, args[1], args[2]);
  if ("kind" in sel) {
    return sel;
  }
  if (sel.whole) {
    return arr;
  }
  // One cell is its value: `INDEX(A1:A5, 2)` is A2, not a 1×1 array.
  if (sel.top === sel.bottom && sel.left === sel.right) {
    return arrayCell(arr, sel.top, sel.left);
  }
  return subArray(arr, sel.top, sel.bottom + 1, sel.left, sel.right + 1);
}

export function fnMATCH(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const lookupArr = asArrayArg(args[1]);
  if (isError(lookupArr)) {
    return lookupArr;
  }
  // Blank `match_type` → Excel default 1 (largest value ≤ lookup, ascending sort).
  // Previously a blank coerced to 0 via toNumberRV and silently flipped the
  // function to exact-match mode — a behaviour gap vs. Excel's documented
  // default.
  const matchTypeV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(1);
  if (isError(matchTypeV)) {
    return matchTypeV;
  }
  const matchType = matchTypeV.value;
  // Microsoft: lookup_array is one row or one column. A 2-D one is #N/A — it used to be read
  // row by row, answering a position in a range that has none.
  if (lookupArr.height !== 1 && lookupArr.width !== 1) {
    return ERRORS.NA;
  }

  const vector = lookupArr.height === 1 ? rowVector(lookupArr, 0) : columnVector(lookupArr, 0);

  if (matchType === 0) {
    // Exact match (with wildcard support for string lookups). The shared
    // `excelWildcardToRegex` converter applies the same `~*`, `~?`, `~~`
    // escape rules used by SEARCH, XLOOKUP, and SUMIF so behaviour is
    // consistent across the engine.
    const lookupStr = scalarIsString(lookupValue) ? lookupValue.value : null;
    const hasWildcard = lookupStr !== null && hasUnescapedWildcard(lookupStr);
    let wildcardRe: RegExp | null = null;
    if (hasWildcard && lookupStr !== null) {
      try {
        wildcardRe = new RegExp("^" + excelWildcardToRegex(lookupStr) + "$", "i");
      } catch {
        wildcardRe = null;
      }
    }
    // Pre-compute the literal (unescaped + lowercased) lookup string
    // once. The old code called `unescapeExcelWildcard(lookupValue.value).toLowerCase()`
    // inside the hot per-cell loop, paying O(n) per cell for what is
    // a constant expression. (For ranges without strings the literal
    // is never consulted — `scalarIsString(fi)` short-circuits first.)
    const lookupLiteralLc =
      lookupStr !== null && !hasWildcard ? unescapeExcelWildcard(lookupStr).toLowerCase() : null;
    const found = findFirst(vector, fi => {
      if (scalarEquals(fi, lookupValue)) {
        return true;
      }
      if (scalarIsString(fi) && scalarIsString(lookupValue)) {
        if (wildcardRe) {
          return wildcardRe.test(fi.value);
        }
        // No unescaped wildcard — but the pattern may still contain
        // `~*` / `~?` / `~~` escape sequences that should reduce to
        // their literal character before comparison. Calling
        // `unescapeExcelWildcard` here matches the treatment that
        // SEARCH and the criteria predicate use; without it,
        // `MATCH("a~*b", ...)` would literally look for `"a~*b"`
        // instead of `"a*b"`.
        return lookupLiteralLc !== null && fi.value.toLowerCase() === lookupLiteralLc;
      }
      return false;
    });
    return found >= 0 ? rvNumber(found + 1) : ERRORS.NA;
  }

  // Sorted ascending (match_type 1): the largest value <= lookupValue. Sorted descending (-1):
  // the smallest value >= lookupValue. Either way the walk stops at the first value past it.
  const ascending = matchType === 1 || matchType > 0;
  const bestIdx = lastBeforeOvershoot(vector, lookupValue, ascending);
  return bestIdx >= 0 ? rvNumber(bestIdx + 1) : ERRORS.NA;
}

/**
 * The last position of `vector`, walking from the start, whose value has `target`'s kind and is
 * at most `target` (`ascending`) or at least it (otherwise), stopping at the first such value past
 * it; -1 when there is none. Values of another kind are passed over. This is how MATCH and
 * VLOOKUP read a sorted range approximately.
 */
function lastBeforeOvershoot(vector: CellVector, target: ScalarValue, ascending: boolean): number {
  let bestIdx = -1;
  forEachRun(vector, (v, first, count) => {
    if (v.kind !== target.kind) {
      return true;
    }
    const cmp = compareScalarsSameKind(v, target);
    if (!Number.isFinite(cmp)) {
      return true;
    }
    if (ascending ? cmp <= 0 : cmp >= 0) {
      bestIdx = first + count - 1;
      return true;
    }
    return false;
  });
  return bestIdx;
}

export function fnVLOOKUP(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const table = asArrayArg(args[1]);
  if (isError(table)) {
    return table;
  }
  const colIndexV = toNumberRV(topLeft(args[2]));
  if (isError(colIndexV)) {
    return colIndexV;
  }
  // VLOOKUP truncates the column index toward zero before bounds checks.
  const colIndex = Math.trunc(colIndexV.value);
  // Blank `range_lookup` → Excel default TRUE. A blank coerces through
  // `toBooleanRV` to FALSE which silently flips to exact match —
  // opposite of Excel's documented default.
  const rangeLookupV =
    args.length > 3 && args[3].kind !== RVKind.Blank
      ? toBooleanRV(topLeft(args[3]))
      : { kind: RVKind.Boolean as const, value: true };
  if (isError(rangeLookupV)) {
    return rangeLookupV;
  }
  const rangeLookup = rangeLookupV.value;

  if (colIndex < 1 || colIndex > table.width) {
    return ERRORS.REF;
  }

  if (!rangeLookup) {
    // Exact match — `scalarEquals` already handles case-insensitive string
    // comparison (see runtime/values.ts), so the earlier `scalarStringEquals`
    // fallback was dead code.
    //
    // Excel's VLOOKUP supports wildcards (`*`, `?`, `~*`, `~?`, `~~`) in
    // the exact-match mode (range_lookup=FALSE). Three paths, chosen by
    // what the lookup string contains:
    //   - unescaped wildcard (`*` or `?`) → regex match
    //   - only escape sequences (`~*`, `~?`, `~~`) → unescape then
    //     literal case-insensitive compare (so `"a~*b"` matches `"a*b"`)
    //   - neither → plain `scalarEquals`
    const lookupStr = lookupValue.kind === RVKind.String ? lookupValue.value : null;
    let wildcardRe: RegExp | null = null;
    let literalLc: string | null = null;
    if (lookupStr !== null && hasUnescapedWildcard(lookupStr)) {
      try {
        wildcardRe = new RegExp("^" + excelWildcardToRegex(lookupStr) + "$", "i");
      } catch {
        wildcardRe = null;
      }
    } else if (lookupStr !== null && /~[*?~]/.test(lookupStr)) {
      literalLc = unescapeExcelWildcard(lookupStr).toLowerCase();
    }
    const r = findFirst(columnVector(table, 0), cell =>
      matchesExactly(cell, lookupValue, wildcardRe, literalLc)
    );
    return r >= 0 ? getCell(table, r, colIndex - 1) : ERRORS.NA;
  }

  // Approximate match: sorted ascending by first column. Binary-search
  // style isn't safe here (Excel allows mixed-type entries which break
  // monotonicity), so walk until we overshoot.
  const bestRow = lastBeforeOvershoot(columnVector(table, 0), lookupValue, true);
  return bestRow >= 0 ? getCell(table, bestRow, colIndex - 1) : ERRORS.NA;
}

/** VLOOKUP's and HLOOKUP's exact match of `cell` against `lookupValue`, wildcards included. */
function matchesExactly(
  cell: ScalarValue,
  lookupValue: ScalarValue,
  wildcardRe: RegExp | null,
  literalLc: string | null
): boolean {
  if (scalarEquals(cell, lookupValue)) {
    return true;
  }
  if (wildcardRe && cell.kind === RVKind.String && wildcardRe.test(cell.value)) {
    return true;
  }
  return (
    literalLc !== null && cell.kind === RVKind.String && cell.value.toLowerCase() === literalLc
  );
}

export function fnHLOOKUP(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const table = asArrayArg(args[1]);
  if (isError(table)) {
    return table;
  }
  const rowIndexV = toNumberRV(topLeft(args[2]));
  if (isError(rowIndexV)) {
    return rowIndexV;
  }
  // HLOOKUP truncates the row index toward zero before bounds checks.
  const rowIndex = Math.trunc(rowIndexV.value);
  // Blank `range_lookup` → Excel default TRUE (see VLOOKUP rationale).
  const rangeLookupV =
    args.length > 3 && args[3].kind !== RVKind.Blank
      ? toBooleanRV(topLeft(args[3]))
      : { kind: RVKind.Boolean as const, value: true };
  if (isError(rangeLookupV)) {
    return rangeLookupV;
  }
  const rangeLookup = rangeLookupV.value;

  if (rowIndex < 1 || rowIndex > table.height) {
    return ERRORS.REF;
  }

  if (!rangeLookup) {
    // Exact match — supports wildcards on string lookups (see VLOOKUP
    // for full rationale; the paths mirror one another).
    const lookupStr = lookupValue.kind === RVKind.String ? lookupValue.value : null;
    let wildcardRe: RegExp | null = null;
    let literalLc: string | null = null;
    if (lookupStr !== null && hasUnescapedWildcard(lookupStr)) {
      try {
        wildcardRe = new RegExp("^" + excelWildcardToRegex(lookupStr) + "$", "i");
      } catch {
        wildcardRe = null;
      }
    } else if (lookupStr !== null && /~[*?~]/.test(lookupStr)) {
      literalLc = unescapeExcelWildcard(lookupStr).toLowerCase();
    }
    const c = findFirst(rowVector(table, 0), cell =>
      matchesExactly(cell, lookupValue, wildcardRe, literalLc)
    );
    return c >= 0 ? getCell(table, rowIndex - 1, c) : ERRORS.NA;
  }

  // Approximate match: pick the largest value <= lookupValue. We don't
  // break early when we overshoot because HLOOKUP's legacy behaviour
  // scans the whole row even for unsorted data.
  const bestCol = findLastLessEqual(rowVector(table, 0), lookupValue);
  return bestCol >= 0 ? getCell(table, rowIndex - 1, bestCol) : ERRORS.NA;
}

export function fnXLOOKUP(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const lookupArr = asArrayArg(args[1]);
  const returnArr = asArrayArg(args[2]);
  if (isError(lookupArr)) {
    return lookupArr;
  }
  if (isError(returnArr)) {
    return returnArr;
  }
  // Blank `if_not_found` → treat as omitted (default #N/A). Without
  // this guard, an explicitly-blank fourth slot would produce BLANK as
  // the fallback, which differs from Excel's "omitted → #N/A" default
  // and from what a user intuitively expects.
  const ifNotFound = args.length > 3 && args[3].kind !== RVKind.Blank ? topLeft(args[3]) : null;
  // Blank `match_mode` → 0 (exact); any non-{-1, 0, 1, 2} is rejected.
  const matchModeV =
    args.length > 4 && args[4].kind !== RVKind.Blank ? toNumberRV(topLeft(args[4])) : rvNumber(0);
  if (isError(matchModeV)) {
    return matchModeV;
  }
  const matchMode = matchModeV.value;
  if (matchMode !== 0 && matchMode !== -1 && matchMode !== 1 && matchMode !== 2) {
    return ERRORS.VALUE;
  }
  // Blank `search_mode` → 1 (first-to-last). Previously a blank coerced
  // to 0 which silently passed through but is not a valid search mode.
  const searchModeV =
    args.length > 5 && args[5].kind !== RVKind.Blank ? toNumberRV(topLeft(args[5])) : rvNumber(1);
  if (isError(searchModeV)) {
    return searchModeV;
  }
  const searchMode = searchModeV.value;
  if (searchMode !== 1 && searchMode !== -1 && searchMode !== 2 && searchMode !== -2) {
    return ERRORS.VALUE;
  }

  // lookup_array is one column (a vertical lookup: return_array has as many rows, and any
  // number of columns, which come back as a row) or one row (horizontal: as many columns,
  // rows coming back as a column). Anything else is #VALUE!, as in Excel; a return_array of
  // the wrong size used to read its missing cells as blank. A one-cell lookup_array is
  // vertical when return_array is one row tall, otherwise horizontal.
  const vertical = lookupArr.width === 1 && returnArr.height === lookupArr.height;
  const horizontal = lookupArr.height === 1 && returnArr.width === lookupArr.width;
  if (!vertical && !horizontal) {
    return ERRORS.VALUE;
  }
  const isRow = !vertical;

  const vector = isRow ? rowVector(lookupArr, 0) : columnVector(lookupArr, 0);
  let foundIdx = -1;

  const doCompare = (a: ScalarValue, b: ScalarValue): number => {
    // Use `compareScalarsSameKind` (shared with sorting / linear match)
    // instead of `localeCompare`. `localeCompare` is locale-sensitive and
    // can disagree with the `toLowerCase+===` equality check used on the
    // linear-search path — binary search would then skip the exact cell
    // that linear search would find (e.g. Turkish dotless I, ß→ss, etc.).
    // See R6-P1-11.
    const cmp = compareScalarsSameKind(a, b);
    return Number.isFinite(cmp) ? cmp : 0;
  };

  // ── Binary search for sorted data (searchMode = ±2) ──
  // Excel assumes the data is sorted ascending (2) or descending (-2). The
  // array must contain values of a single type compatible with `lookupValue`;
  // cells of an incompatible type make the sort invalid and binary search
  // cannot produce a meaningful result, so we fall back to #N/A in that
  // scenario (matching Excel's behaviour when the data is "not sorted").
  //
  // Supports matchMode 0 (exact), -1 (exact or next smaller), 1 (exact or
  // next larger). Wildcard matchMode (2) is incompatible with binary search
  // by definition — Excel silently downgrades to linear scan, which we do
  // by leaving `searchMode` as 1 below.
  const isBinary = (searchMode === 2 || searchMode === -2) && matchMode !== 2;
  if (isBinary) {
    const ascending = searchMode === 2;
    let lo = 0;
    let hi = vector.length - 1;
    let exact = -1;
    let nextSmaller = -1; // largest index with value < lookupValue (ascending)
    let nextLarger = -1; // smallest index with value > lookupValue (ascending)
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      const v = vector.at(mid);
      if (!sameType(v, lookupValue)) {
        // Heterogeneous array — binary search preconditions violated.
        exact = -1;
        nextSmaller = -1;
        nextLarger = -1;
        break;
      }
      const cmp = doCompare(v, lookupValue);
      if (cmp === 0) {
        exact = mid;
        break;
      }
      // In descending order, the ordering is inverted: treat `cmp > 0` on
      // the left half as "still greater than target" → search right.
      const goLeft = ascending ? cmp > 0 : cmp < 0;
      if (goLeft) {
        // mid is larger (ascending) or smaller (descending) than target
        if (ascending) {
          nextLarger = nextLarger === -1 || mid < nextLarger ? mid : nextLarger;
        } else {
          nextSmaller = nextSmaller === -1 || mid < nextSmaller ? mid : nextSmaller;
        }
        hi = mid - 1;
      } else {
        if (ascending) {
          nextSmaller = nextSmaller === -1 || mid > nextSmaller ? mid : nextSmaller;
        } else {
          nextLarger = nextLarger === -1 || mid > nextLarger ? mid : nextLarger;
        }
        lo = mid + 1;
      }
    }
    if (exact !== -1) {
      foundIdx = exact;
    } else if (matchMode === -1) {
      foundIdx = nextSmaller;
    } else if (matchMode === 1) {
      foundIdx = nextLarger;
    } else {
      foundIdx = -1;
    }
  } else if (matchMode === 0) {
    // Exact match
    const find = searchMode === -1 ? findLast : findFirst;
    foundIdx = find(vector, cell => scalarEquals(cell, lookupValue));
  } else if (matchMode === -1 || matchMode === 1) {
    // Exact match, or else the next smaller (-1) or next larger (1). Among equal candidates
    // the first wins, so a run of equal cells is one candidate at its start.
    let best = -1;
    forEachRun(vector, (cell, first) => {
      if (!sameType(cell, lookupValue)) {
        return true;
      }
      const cmp = doCompare(cell, lookupValue);
      if (cmp === 0) {
        best = first;
        return false;
      }
      if (
        cmp * matchMode > 0 &&
        (best === -1 || doCompare(cell, vector.at(best)) * matchMode < 0)
      ) {
        best = first;
      }
      return true;
    });
    foundIdx = best;
  } else if (matchMode === 2) {
    // Wildcard match — uses the shared Excel wildcard converter so SEARCH,
    // MATCH, XLOOKUP, and SUMIF/COUNTIF agree on `~*`, `~?`, `~~` escaping.
    const lookupStr = toStringRV(lookupValue);
    const pattern = excelWildcardToRegex(lookupStr);
    let re: RegExp | null = null;
    try {
      re = new RegExp("^" + pattern + "$", "i");
    } catch {
      // An invalid pattern is compared as text (below).
    }
    foundIdx = findFirst(vector, cell =>
      re ? re.test(toStringRV(cell)) : toStringRV(cell).toLowerCase() === lookupStr.toLowerCase()
    );
  }

  if (foundIdx === -1) {
    return ifNotFound !== null ? ifNotFound : ERRORS.NA;
  }

  // Return from return array
  if (isRow) {
    // Horizontal lookup: the lookup axis is the column axis of the return
    // array, so `foundIdx` selects a column. A single-row return array
    // yields a scalar; a multi-row return array yields a column vector.
    if (returnArr.height === 1) {
      return getCell(returnArr, 0, foundIdx);
    }
    const col: ScalarValue[][] = [];
    for (let r = 0; r < returnArr.height; r++) {
      col.push([getCell(returnArr, r, foundIdx)]);
    }
    return rvArray(col);
  }
  // Vertical lookup: `foundIdx` selects a row; a single-column return
  // array yields a scalar; a multi-column array yields a row vector.
  if (returnArr.width === 1) {
    return getCell(returnArr, foundIdx, 0);
  }
  const row: ScalarValue[] = [];
  for (let c = 0; c < returnArr.width; c++) {
    row.push(getCell(returnArr, foundIdx, c));
  }
  return rvArray([row]);
}

export function fnXMATCH(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const lookupArr = asArrayArg(args[1]);
  if (isError(lookupArr)) {
    return lookupArr;
  }
  // One row or one column, as for XLOOKUP; a 2-D lookup_array is #VALUE! (it was searched
  // down its first column only).
  if (lookupArr.height !== 1 && lookupArr.width !== 1) {
    return ERRORS.VALUE;
  }
  // Blank `match_mode` → 0 (exact). Same validation as XLOOKUP.
  const matchModeV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(0);
  if (isError(matchModeV)) {
    return matchModeV;
  }
  const matchMode = matchModeV.value;
  if (matchMode !== 0 && matchMode !== -1 && matchMode !== 1 && matchMode !== 2) {
    return ERRORS.VALUE;
  }
  const searchModeV =
    args.length > 3 && args[3].kind !== RVKind.Blank ? toNumberRV(topLeft(args[3])) : rvNumber(1);
  if (isError(searchModeV)) {
    return searchModeV;
  }
  const searchMode = searchModeV.value;
  if (searchMode !== 1 && searchMode !== -1 && searchMode !== 2 && searchMode !== -2) {
    return ERRORS.VALUE;
  }

  const vector = lookupArr.height === 1 ? rowVector(lookupArr, 0) : columnVector(lookupArr, 0);
  const find = searchMode === -1 ? findLast : findFirst;
  const position = (i: number): RuntimeValue => (i >= 0 ? rvNumber(i + 1) : ERRORS.NA);

  // Wildcard matching — `*` and `?` (with `~` escape) — is only meaningful when the lookup value
  // is a string; for any other lookup value Excel falls back to plain comparison.
  if (matchMode === 0 || (matchMode === 2 && lookupValue.kind !== RVKind.String)) {
    return position(find(vector, cell => scalarEquals(cell, lookupValue)));
  }

  if (matchMode === 2 && lookupValue.kind === RVKind.String) {
    const pattern = lookupValue.value;
    const matcher = hasUnescapedWildcard(pattern)
      ? new RegExp(`^${excelWildcardToRegex(pattern)}$`, "iu")
      : null;
    const literal = matcher ? null : unescapeExcelWildcard(pattern).toLowerCase();
    return position(
      find(
        vector,
        cell =>
          cell.kind === RVKind.String &&
          (matcher ? matcher.test(cell.value) : cell.value.toLowerCase() === literal)
      )
    );
  }

  // Next-smaller-or-equal (-1): the largest item <= lookupValue; next-larger-or-equal (1): the
  // smallest item >= lookupValue. The first of equal items wins, so a run of equal cells is one
  // candidate at its start.
  let best = -1;
  forEachRun(vector, (cell, first) => {
    const cmp = compareScalarsSameKind(cell, lookupValue);
    if (Number.isNaN(cmp)) {
      return;
    }
    if (
      cmp * matchMode >= 0 &&
      (best === -1 || compareScalarsSameKind(cell, vector.at(best)) * matchMode < 0)
    ) {
      best = first;
    }
  });
  return position(best);
}

export function fnADDRESS(args: RuntimeValue[]): RuntimeValue {
  const rowNumV = toNumberRV(topLeft(args[0]));
  if (isError(rowNumV)) {
    return rowNumV;
  }
  const rowNum = Math.trunc(rowNumV.value);
  const colNumV = toNumberRV(topLeft(args[1]));
  if (isError(colNumV)) {
    return colNumV;
  }
  const colNum = Math.trunc(colNumV.value);
  // ADDRESS rejects non-positive row/col with #VALUE!. Without this guard
  // ADDRESS(0, 1) would silently return "$A$0" and ADDRESS(1, 0) would
  // produce "$$1" (no column letter) — neither is a legal cell reference.
  if (!Number.isFinite(rowNum) || !Number.isFinite(colNum) || rowNum < 1 || colNum < 1) {
    return ERRORS.VALUE;
  }
  // Blank `abs_num` → Excel default 1 (fully absolute). Without the
  // blank guard, `toNumberRV(BLANK)` coerces to 0 which falls outside
  // the 1..4 range and surfaces a spurious #VALUE!.
  const absNumV =
    args.length > 2 && args[2].kind !== RVKind.Blank ? toNumberRV(topLeft(args[2])) : rvNumber(1);
  if (isError(absNumV)) {
    return absNumV;
  }
  const absNum = Math.trunc(absNumV.value);
  // Excel only accepts abs_num ∈ {1, 2, 3, 4}; anything else is #VALUE!.
  if (absNum < 1 || absNum > 4) {
    return ERRORS.VALUE;
  }
  // a1 style (true/default) vs r1c1 (false)
  const a1Arg = args.length > 3 ? topLeft(args[3]) : { kind: RVKind.Boolean as const, value: true };
  const a1 = a1Arg.kind === RVKind.Boolean ? a1Arg.value : true;
  const sheetText = args.length > 4 ? toStringRV(topLeft(args[4])) : "";

  if (!a1) {
    // R1C1 style
    const rPart = absNum === 1 || absNum === 2 ? `R${rowNum}` : `R[${rowNum}]`;
    const cPart = absNum === 1 || absNum === 3 ? `C${colNum}` : `C[${colNum}]`;
    const prefix = sheetText ? `${renderSheetPrefix(sheetText)}!` : "";
    return rvString(prefix + rPart + cPart);
  }

  // Convert column number to letters
  let col = "";
  let cv = colNum;
  while (cv > 0) {
    cv--;
    col = String.fromCharCode(65 + (cv % 26)) + col;
    cv = Math.floor(cv / 26);
  }

  let result: string;
  switch (absNum) {
    case 1:
      result = "$" + col + "$" + rowNum;
      break;
    case 2:
      result = col + "$" + rowNum;
      break;
    case 3:
      result = "$" + col + rowNum;
      break;
    case 4:
      result = col + rowNum;
      break;
    default:
      // Unreachable — `absNum` is already validated to {1, 2, 3, 4} above.
      result = "$" + col + "$" + rowNum;
  }

  if (sheetText) {
    result = renderSheetPrefix(sheetText) + "!" + result;
  }
  return rvString(result);
}

/**
 * Quote a sheet name for use in a reference prefix the way Excel does:
 *   - plain `Name` (letters, digits, underscore, leading non-digit) → as-is
 *   - anything else → wrapped in single quotes with embedded `'` doubled
 */
function renderSheetPrefix(name: string): string {
  if (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name)) {
    return name;
  }
  return `'${name.replace(/'/g, "''")}'`;
}

export function fnLOOKUP(args: RuntimeValue[]): RuntimeValue {
  const lookupValue = topLeft(args[0]);
  if (lookupValue.kind === RVKind.Error) {
    return lookupValue;
  }
  const lookupArr = asArrayArg(args[1]);
  if (isError(lookupArr)) {
    return lookupArr;
  }

  const resultArr = args.length > 2 ? asArrayArg(args[2]) : null;
  if (resultArr && isError(resultArr)) {
    return resultArr;
  }
  if (resultArr) {
    const isRow = lookupArr.height === 1;
    const vector = isRow ? rowVector(lookupArr, 0) : columnVector(lookupArr, 0);
    const bestIdx = findLastLessEqual(vector, lookupValue);
    if (bestIdx === -1) {
      return ERRORS.NA;
    }
    // result_vector is one row or one column, of either orientation, and its cell at the found
    // position is the result; a 2-D one, or a position past its end, is #N/A (as Excel answers).
    // A reference has already been stretched from its first cell to the lookup's length by the
    // evaluator, which is how Excel reads a shorter one; a missing cell used to be blank.
    if (resultArr.height !== 1 && resultArr.width !== 1) {
      return ERRORS.NA;
    }
    const length = resultArr.height === 1 ? resultArr.width : resultArr.height;
    if (bestIdx >= length) {
      return ERRORS.NA;
    }
    return resultArr.height === 1 ? getCell(resultArr, 0, bestIdx) : getCell(resultArr, bestIdx, 0);
  }

  const rows = lookupArr.height;
  const cols = lookupArr.width;
  if (cols === 0) {
    return ERRORS.NA;
  }
  if (cols >= rows) {
    // Array-form LOOKUP, horizontal orientation: lookup runs along first
    // row; result is pulled from the last row of the same column.
    const bestIdx = findLastLessEqual(rowVector(lookupArr, 0), lookupValue);
    return bestIdx >= 0 ? getCell(lookupArr, rows - 1, bestIdx) : ERRORS.NA;
  }
  // Array-form LOOKUP, vertical orientation: lookup runs down first column;
  // result is pulled from the last column of the same row.
  const bestIdx = findLastLessEqual(columnVector(lookupArr, 0), lookupValue);
  return bestIdx >= 0 ? getCell(lookupArr, bestIdx, cols - 1) : ERRORS.NA;
}

/**
 * Linear scan for the largest same-kind value that is `<= target`.
 * Returns the flat-index of that value, or `-1` when no same-kind
 * value qualifies. Uses `compareScalarsSameKind` so numbers compare by
 * value, strings case-insensitively — the same ordering Excel uses
 * for legacy LOOKUP / VLOOKUP / HLOOKUP approximate matches.
 */
function findLastLessEqual(vector: CellVector, target: ScalarValue): number {
  return findLast(vector, v => {
    if (v.kind !== target.kind) {
      return false;
    }
    const cmp = compareScalarsSameKind(v, target);
    return Number.isFinite(cmp) && cmp <= 0;
  });
}

export function fnTRANSPOSE(args: RuntimeValue[]): RuntimeValue {
  if (!isArray(args[0])) {
    const sv = topLeft(args[0]);
    // Excel propagates errors through TRANSPOSE rather than burying them
    // inside a 1×1 array — callers that then aggregate the result (e.g.
    // `SUM(TRANSPOSE(#N/A))`) expect the error to surface. R8-P1 fix.
    if (sv.kind === RVKind.Error) {
      return sv;
    }
    return rvArray([[sv]]);
  }
  const arr = args[0] as ArrayValue;
  // The stored block turns over with the array; the cells outside it stay its fill.
  const rows = arr.rows.length;
  const cols = storedWidth(arr);
  const result: ScalarValue[][] = [];
  for (let c = 0; c < cols; c++) {
    const row: ScalarValue[] = [];
    for (let r = 0; r < rows; r++) {
      row.push(arr.rows[r][c]);
    }
    result.push(row);
  }
  return arr.fill === undefined
    ? rvArray(result)
    : rvSparseArray(result, arr.width, arr.height, arr.fill);
}

export function fnAREAS(args: RuntimeValue[]): RuntimeValue {
  if (args.length === 0) {
    return ERRORS.VALUE;
  }
  // Normally unreachable — the evaluator's reference-aware path in
  // `evaluateCall` intercepts AREAS before eager dereference happens,
  // so by the time this fallback runs the reference has already been
  // flattened into a dereferenced array (losing the area count).
  // Keep the fallback behaviour aligned with the intercept path:
  // arrays and scalars that reach here are not references and should
  // surface as `#VALUE!`.
  const a = args[0];
  if (a.kind === RVKind.Error) {
    return a;
  }
  if (a.kind === RVKind.Reference) {
    return rvNumber(a.areas.length);
  }
  return ERRORS.VALUE;
}
