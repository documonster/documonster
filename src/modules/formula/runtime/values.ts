/**
 * Runtime Value System — The engine's canonical value representation.
 *
 * Every value that flows through the formula evaluator is a `RuntimeValue`.
 * This is a properly tagged discriminated union that all function
 * implementations operate on directly — no adapter layer.
 *
 * ## Design Principles
 *
 * 1. **No Date objects** — dates are represented as their Excel serial
 *    number (a plain `number`). Date formatting is an output concern.
 * 2. **No monkey-patched arrays** — `ArrayValue` is a proper type with
 *    explicit `height`, `width`, and optional origin metadata.
 * 3. **Reference is a first-class value** — `ReferenceValue` can flow
 *    through the evaluator and be passed to functions.
 * 4. **Error codes are strict** — `ErrorValue` uses a typed code enum.
 * 5. **Lambda is a value** — `LambdaValue` is part of the value union.
 */

import type { BoundExpr } from "@formula/compile/bound-ast";
import type { ErrorCode } from "@formula/integration/workbook-snapshot";

// ============================================================================
// Value Tag Enum
// ============================================================================

export const enum RVKind {
  /** Empty cell / blank. Numeric value 0, string value "". */
  Blank = 0,
  /** A number (includes dates as serial numbers). */
  Number = 1,
  /** A string. */
  String = 2,
  /** A boolean (TRUE / FALSE). */
  Boolean = 3,
  /** An error value (#N/A, #VALUE!, etc.). */
  Error = 4,
  /** A 2D array of scalar values. */
  Array = 5,
  /** A cell or area reference (lazy — not yet resolved to values). */
  Reference = 6,
  /** A lambda (closure). */
  Lambda = 7
}

// ============================================================================
// Scalar Value Types
// ============================================================================

export interface BlankValue {
  readonly kind: RVKind.Blank;
}

export interface NumberValue {
  readonly kind: RVKind.Number;
  readonly value: number;
}

export interface StringValue {
  readonly kind: RVKind.String;
  readonly value: string;
}

export interface BooleanValue {
  readonly kind: RVKind.Boolean;
  readonly value: boolean;
}

export interface ErrorValue {
  readonly kind: RVKind.Error;
  readonly code: ErrorCode;
}

// ============================================================================
// Array Value
// ============================================================================

/**
 * A 2D array of scalar values.
 *
 * `rows[r][c]` is a `ScalarValue`. Arrays are always rectangular.
 * Origin metadata (for implicit intersection) is carried inline.
 *
 * An array read from a range that runs past the sheet's data — `A:A`, `$B$1:$C$1000000` — keeps
 * the range's size, which is part of its value (`ROWS(A:A+0)` is 1048576, `A:A=""` is TRUE a
 * million times), but stores only the block that holds data: `rows` is then a top-left block
 * smaller than `height` × `width`, and every cell outside it is `fill`. Such an array never
 * reaches a host function (`denseArray` expands it first), so the public shape is unchanged.
 */
export interface ArrayValue {
  readonly kind: RVKind.Array;
  /**
   * Rows of scalar values. rows[0] is the first row. With `fill`, only the stored top-left
   * block: `rows.length` rows (at most `height`) of one length (at most `width`).
   */
  readonly rows: readonly (readonly ScalarValue[])[];
  /**
   * The value of every cell outside `rows`, present only when `rows` is smaller than the array.
   * Read a cell with `arrayCell`, count these cells with `fillCount`.
   * @internal
   */
  readonly fill?: ScalarValue;
  /** Number of rows. */
  readonly height: number;
  /** Number of columns. */
  readonly width: number;
  /** Origin row in the worksheet (1-based). Used for implicit intersection. */
  readonly originRow?: number;
  /** Origin column in the worksheet (1-based). Used for implicit intersection. */
  readonly originCol?: number;
  /**
   * Per-cell mask marking cells whose source formula is SUBTOTAL or
   * AGGREGATE. When a range is passed to an outer SUBTOTAL/AGGREGATE
   * call, those cells must be skipped so their results are not
   * double-counted (Excel semantics — standard totals-row behavior).
   *
   * Same shape as `rows`: `subtotalMask[r][c]` is true when the cell
   * should be excluded from outer SUBTOTAL/AGGREGATE aggregation.
   * Omitted when no cell in the array is a SUBTOTAL/AGGREGATE output.
   * A cell outside `rows` (see `fill`) is never one.
   */
  readonly subtotalMask?: readonly (readonly boolean[])[];
  /**
   * Per-row mask marking rows whose source worksheet row is hidden.
   * Used by SUBTOTAL's 1xx-variant codes (101-111) and by AGGREGATE
   * options 5/7 to skip hidden rows. `hiddenRowMask[r]` is true when
   * row `r` of the array should be excluded under those semantics.
   * Omitted when no row in the array is hidden. It covers the rows of `rows`: the cells below
   * them are `fill`, the same whether their row is hidden or not.
   */
  readonly hiddenRowMask?: readonly boolean[];
}

// ============================================================================
// Reference Value
// ============================================================================

/**
 * The shape of a reference.
 */
export type RefArea = {
  readonly sheet: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
};

/**
 * A reference value that represents one or more areas in the workbook.
 *
 * References are first-class values in the new engine — they can be
 * passed to functions, returned from functions, and stored in variables.
 * They are resolved to actual values lazily when needed.
 */
export interface ReferenceValue {
  readonly kind: RVKind.Reference;
  /** The areas this reference covers. Usually one, but UNION produces multiple. */
  readonly areas: readonly RefArea[];
  /** Whether this reference originated from a single-cell ref (A1) vs an area ref (A1:A1). */
  readonly singleCell?: boolean;
}

// ============================================================================
// Lambda Value
// ============================================================================

/**
 * A lambda closure value.
 */
export interface LambdaValue {
  readonly kind: RVKind.Lambda;
  /** Parameter names (uppercase). */
  readonly params: readonly string[];
  /** The body expression to evaluate when called. */
  readonly body: BoundExpr;
  /** Captured variable bindings from the enclosing scope. */
  readonly closureBindings?: ReadonlyMap<string, RuntimeValue>;
}

// ============================================================================
// Discriminated Unions
// ============================================================================

/**
 * A scalar value (non-array, non-reference, non-lambda).
 */
export type ScalarValue = BlankValue | NumberValue | StringValue | BooleanValue | ErrorValue;

/**
 * Any value that can flow through the evaluator.
 */
export type RuntimeValue =
  | BlankValue
  | NumberValue
  | StringValue
  | BooleanValue
  | ErrorValue
  | ArrayValue
  | ReferenceValue
  | LambdaValue;

// ============================================================================
// Singleton Constants
// ============================================================================

/** The singleton blank value. */
export const BLANK: BlankValue = { kind: RVKind.Blank };

/** Common error values. */
export const ERRORS = {
  VALUE: { kind: RVKind.Error, code: "#VALUE!" } as ErrorValue,
  REF: { kind: RVKind.Error, code: "#REF!" } as ErrorValue,
  NAME: { kind: RVKind.Error, code: "#NAME?" } as ErrorValue,
  DIV0: { kind: RVKind.Error, code: "#DIV/0!" } as ErrorValue,
  NA: { kind: RVKind.Error, code: "#N/A" } as ErrorValue,
  NUM: { kind: RVKind.Error, code: "#NUM!" } as ErrorValue,
  NULL: { kind: RVKind.Error, code: "#NULL!" } as ErrorValue,
  SPILL: { kind: RVKind.Error, code: "#SPILL!" } as ErrorValue,
  CALC: { kind: RVKind.Error, code: "#CALC!" } as ErrorValue
} as const;

// ============================================================================
// Constructor Helpers
// ============================================================================

export function rvNumber(value: number): NumberValue {
  return { kind: RVKind.Number, value };
}

export function rvString(value: string): StringValue {
  return { kind: RVKind.String, value };
}

export function rvBoolean(value: boolean): BooleanValue {
  return { kind: RVKind.Boolean, value };
}

export function rvError(code: ErrorCode): ErrorValue {
  return { kind: RVKind.Error, code };
}

export function rvArray(
  rows: ScalarValue[][],
  originRow?: number,
  originCol?: number,
  subtotalMask?: readonly (readonly boolean[])[],
  hiddenRowMask?: readonly boolean[]
): ArrayValue {
  const height = rows.length;
  // Determine max width across all rows for rectangular normalisation.
  let width = 0;
  for (const row of rows) {
    if (row.length > width) {
      width = row.length;
    }
  }
  // Pad short rows with BLANK so the resulting ArrayValue is rectangular.
  // The old implementation did `row.push(BLANK)` directly — mutating the
  // caller's arrays. Callers that shared row references across multiple
  // `rvArray` calls could observe surprise modifications; we now copy any
  // row that needs padding and leave the caller's arrays untouched.
  let normalisedRows: ScalarValue[][] = rows;
  if (height > 0 && width > 0) {
    let anyNeedPadding = false;
    for (const row of rows) {
      if (row.length < width) {
        anyNeedPadding = true;
        break;
      }
    }
    if (anyNeedPadding) {
      normalisedRows = new Array<ScalarValue[]>(height);
      for (let r = 0; r < height; r++) {
        const row = rows[r];
        if (row.length === width) {
          normalisedRows[r] = row;
          continue;
        }
        const padded = new Array<ScalarValue>(width);
        for (let c = 0; c < row.length; c++) {
          padded[c] = row[c];
        }
        for (let c = row.length; c < width; c++) {
          padded[c] = BLANK;
        }
        normalisedRows[r] = padded;
      }
    }
  }
  return buildArrayValue(
    normalisedRows,
    height,
    width,
    originRow,
    originCol,
    subtotalMask,
    hiddenRowMask
  );
}

/**
 * Fast-path rectangular ArrayValue constructor.
 *
 * Callers that have already produced strictly-rectangular `rows` (every
 * row is the same length — the length they explicitly `new Array(width)`
 * allocated) can skip the two-pass width-scan + padding loop in
 * `rvArray`. Examples: `buildRangeArray`, `broadcastBinaryOp`,
 * `evaluateArrayLiteral`, `TRANSPOSE` — they all know `width` up front.
 *
 * Rows MUST be rectangular; passing ragged data will silently surface as
 * `undefined` cells downstream.
 */
export function rvArrayRect(
  rows: ScalarValue[][],
  height: number,
  width: number,
  originRow?: number,
  originCol?: number,
  subtotalMask?: readonly (readonly boolean[])[],
  hiddenRowMask?: readonly boolean[]
): ArrayValue {
  return buildArrayValue(rows, height, width, originRow, originCol, subtotalMask, hiddenRowMask);
}

function buildArrayValue(
  rows: readonly (readonly ScalarValue[])[],
  height: number,
  width: number,
  originRow: number | undefined,
  originCol: number | undefined,
  subtotalMask: readonly (readonly boolean[])[] | undefined,
  hiddenRowMask: readonly boolean[] | undefined
): ArrayValue {
  return originRow !== undefined
    ? {
        kind: RVKind.Array,
        rows,
        height,
        width,
        originRow,
        originCol,
        ...(subtotalMask ? { subtotalMask } : {}),
        ...(hiddenRowMask ? { hiddenRowMask } : {})
      }
    : {
        kind: RVKind.Array,
        rows,
        height,
        width,
        ...(subtotalMask ? { subtotalMask } : {}),
        ...(hiddenRowMask ? { hiddenRowMask } : {})
      };
}

/**
 * The most cells an array computed from others may have, or one may be expanded to — counting the
 * cells its fill stands for: past it the operation is `#CALC!`. A reference is read at any size, as
 * `A:XFD`; it is `A:XFD + 1`, or a reader holding every cell of `A:XFD`, that is refused.
 */
export const MAX_ARRAY_CELLS = 100_000_000;

/** Whether expanding `arr` — every cell its fill stands for held one by one — passes `MAX_ARRAY_CELLS`. */
export function tooLargeToExpand(arr: ArrayValue): boolean {
  return arr.fill !== undefined && arr.height * arr.width > MAX_ARRAY_CELLS;
}

/**
 * A `height` × `width` array that stores only its top-left block `rows` — every other cell is
 * `fill` (see `ArrayValue.fill`). `rows` must be rectangular and no larger than the array; a
 * block that covers the whole array makes an ordinary one.
 */
export function rvSparseArray(
  rows: readonly (readonly ScalarValue[])[],
  height: number,
  width: number,
  fill: ScalarValue,
  originRow?: number,
  originCol?: number,
  subtotalMask?: readonly (readonly boolean[])[],
  hiddenRowMask?: readonly boolean[]
): ArrayValue {
  if (height === 0 || width === 0) {
    // No cell at all, so none is left out: an ordinary empty array.
    const empty = Array.from({ length: height }, () => []);
    return buildArrayValue(empty, height, width, originRow, originCol, undefined, undefined);
  }
  const stored = rows.length === 0 || rows[0].length === 0 ? [] : rows;
  if (stored.length === height && stored[0].length === width) {
    return buildArrayValue(
      stored,
      height,
      width,
      originRow,
      originCol,
      subtotalMask,
      hiddenRowMask
    );
  }
  const array = buildArrayValue(
    stored,
    height,
    width,
    originRow,
    originCol,
    stored.length > 0 ? subtotalMask : undefined,
    stored.length > 0 ? hiddenRowMask : undefined
  );
  return { ...array, fill };
}

/** The cell at row `r`, column `c` (0-based, inside the array) of `arr`, stored or not. */
export function arrayCell(arr: ArrayValue, r: number, c: number): ScalarValue {
  const row = arr.rows[r];
  return row !== undefined && c < row.length ? row[c] : (arr.fill ?? BLANK);
}

/** The width of the block `arr` stores — its `width`, unless it has a `fill`. */
export function storedWidth(arr: ArrayValue): number {
  return arr.rows.length === 0 ? 0 : arr.rows[0].length;
}

/** How many cells of `arr` lie outside its stored block and are `fill`. */
export function fillCount(arr: ArrayValue): number {
  return arr.fill === undefined ? 0 : arr.height * arr.width - arr.rows.length * storedWidth(arr);
}

/**
 * `arr` with every cell in `rows`, for a reader that indexes them directly — a host function, or
 * an operation whose cells do not keep their places. The rows below the stored block share one
 * row, as their masks do: an array's rows are read-only.
 */
export function denseArray(arr: ArrayValue): ArrayValue {
  const fill = arr.fill;
  if (fill === undefined) {
    return arr;
  }
  const { height, width } = arr;
  const stored = arr.rows.length;
  const rows = new Array<ScalarValue[]>(height);
  for (let r = 0; r < stored; r++) {
    const row = arr.rows[r].slice();
    row.length = width;
    rows[r] = row.fill(fill, arr.rows[r].length);
  }
  if (stored < height) {
    const fillRow = new Array<ScalarValue>(width).fill(fill);
    for (let r = stored; r < height; r++) {
      rows[r] = fillRow;
    }
  }
  let subtotalMask: boolean[][] | undefined;
  if (arr.subtotalMask) {
    const unmasked = new Array<boolean>(width).fill(false);
    subtotalMask = new Array<boolean[]>(height);
    for (let r = 0; r < height; r++) {
      const row = arr.subtotalMask[r];
      subtotalMask[r] =
        row === undefined ? unmasked : [...row, ...unmasked.slice(row.length, width)];
    }
  }
  let hiddenRowMask: boolean[] | undefined;
  if (arr.hiddenRowMask) {
    hiddenRowMask = new Array<boolean>(height).fill(false);
    arr.hiddenRowMask.forEach((hidden, r) => (hiddenRowMask![r] = hidden));
  }
  return buildArrayValue(
    rows,
    height,
    width,
    arr.originRow,
    arr.originCol,
    subtotalMask,
    hiddenRowMask
  );
}

/**
 * The rows to visit for a reader that goes through every cell of `arr` in reading order and does
 * nothing with a cell `ignores` accepts: the stored rows alone when every cell outside them is
 * such a cell, every row otherwise — `undefined` when that is too many (`tooLargeToExpand`).
 */
export function rowsToVisit(
  arr: ArrayValue,
  ignores: (cell: ScalarValue) => boolean
): readonly (readonly ScalarValue[])[] | undefined {
  if (arr.fill === undefined || ignores(arr.fill)) {
    return arr.rows;
  }
  return tooLargeToExpand(arr) ? undefined : denseArray(arr).rows;
}

/**
 * Visit the cells of arrays of one size together, in reading order, as runs: `visit(cells,
 * count)` stands for `count` (at least one) positions in a row whose cells, one per array, are
 * `cells` — an array `visit` reads before it returns, as it is reused. Inside
 * the block the arrays store between them each position is a run of one; the rest of a row past
 * that block, and the rows below it, are a run each, since every array holds its fill there. A
 * `false` from `visit` stops the walk.
 */
export function forEachCellRun(
  arrays: readonly ArrayValue[],
  visit: (cells: readonly ScalarValue[], count: number) => boolean | void
): void {
  const { height, width } = arrays[0];
  let blockRows = 0;
  let blockCols = 0;
  for (const arr of arrays) {
    blockRows = Math.max(blockRows, arr.rows.length);
    blockCols = Math.max(blockCols, storedWidth(arr));
  }
  if (blockRows === 0 || blockCols === 0) {
    blockRows = 0;
    blockCols = 0;
  }
  const fills = arrays.map(arr => arr.fill ?? BLANK);
  // One buffer for every position inside the block: `visit` reads it before the next one.
  const cells = new Array<ScalarValue>(arrays.length);
  for (let r = 0; r < blockRows; r++) {
    for (let c = 0; c < blockCols; c++) {
      for (let i = 0; i < arrays.length; i++) {
        cells[i] = arrayCell(arrays[i], r, c);
      }
      if (visit(cells, 1) === false) {
        return;
      }
    }
    if (blockCols < width && visit(fills, width - blockCols) === false) {
      return;
    }
  }
  if (blockRows < height && width > 0) {
    visit(fills, (height - blockRows) * width);
  }
}

/**
 * Rows `top`…`bottom - 1` and columns `left`…`right - 1` of `arr` (0-based, inside it), keeping
 * the cells it leaves out left out.
 */
export function subArray(
  arr: ArrayValue,
  top: number,
  bottom: number,
  left: number,
  right: number
): ArrayValue {
  const rows: ScalarValue[][] = [];
  const storedEnd = Math.min(bottom, arr.rows.length);
  for (let r = top; r < storedEnd; r++) {
    const row: ScalarValue[] = [];
    for (let c = left; c < right; c++) {
      row.push(arrayCell(arr, r, c));
    }
    rows.push(row);
  }
  return rvSparseArray(rows, bottom - top, right - left, arr.fill ?? BLANK);
}

/** Whether `cell` is empty — what most readers of a range pass over. */
export function isBlankCell(cell: ScalarValue): boolean {
  return cell.kind === RVKind.Blank;
}

/**
 * `fn` applied to every cell of `arr`, as an array of the same size. The cells outside the stored
 * block are alike, so `fn` runs once for all of them.
 */
export function mapArray(
  arr: ArrayValue,
  fn: (cell: ScalarValue) => ScalarValue,
  originRow?: number,
  originCol?: number
): ArrayValue {
  const rows = arr.rows.map(row => row.map(fn));
  return arr.fill === undefined
    ? buildArrayValue(rows, arr.height, arr.width, originRow, originCol, undefined, undefined)
    : rvSparseArray(rows, arr.height, arr.width, fn(arr.fill), originRow, originCol);
}

export function rvRef(
  sheet: string,
  top: number,
  left: number,
  bottom: number,
  right: number
): ReferenceValue {
  return {
    kind: RVKind.Reference,
    areas: [{ sheet, top, left, bottom, right }]
  };
}

export function rvCellRef(sheet: string, row: number, col: number): ReferenceValue {
  return {
    kind: RVKind.Reference,
    areas: [{ sheet, top: row, left: col, bottom: row, right: col }],
    singleCell: true
  };
}

export function rvLambda(
  params: string[],
  body: BoundExpr,
  closureBindings?: ReadonlyMap<string, RuntimeValue>
): LambdaValue {
  return { kind: RVKind.Lambda, params, body, closureBindings };
}

// ============================================================================
// Type Guards
// ============================================================================

export function isError(v: RuntimeValue): v is ErrorValue {
  return v.kind === RVKind.Error;
}

export function isArray(v: RuntimeValue): v is ArrayValue {
  return v.kind === RVKind.Array;
}

export function isLambda(v: RuntimeValue): v is LambdaValue {
  return v.kind === RVKind.Lambda;
}

export function isScalar(v: RuntimeValue): v is ScalarValue {
  return (
    v.kind === RVKind.Blank ||
    v.kind === RVKind.Number ||
    v.kind === RVKind.String ||
    v.kind === RVKind.Boolean ||
    v.kind === RVKind.Error
  );
}

// ============================================================================
// Coercion Helpers
// ============================================================================

/**
 * Parse a user-facing numeric string the way Excel does.
 *
 * Accepts:
 *   - plain decimals: `"1"`, `"-1.5"`, `"+.25"`
 *   - scientific notation: `"1.2e3"`, `"2E-4"`
 *   - percentage suffix: `"50%"` → 0.5
 *   - leading/trailing whitespace around the above
 *
 * Rejects (unlike JavaScript's `Number()`):
 *   - empty strings and whitespace-only (`" "` would become 0)
 *   - `"Infinity"`, `"-Infinity"`, `"NaN"` (Excel treats as text)
 *   - hexadecimal (`"0x10"`), octal, binary literals
 *   - currency symbols, thousands separators, locale-specific formats
 *     (these are out of scope for the engine; callers should strip before
 *     calling)
 *
 * Returns `#VALUE!` on any rejection so the error bubbles naturally
 * through formula evaluation.
 */
function parseNumericString(raw: string): NumberValue | ErrorValue {
  const s = raw.trim();
  if (s === "") {
    return ERRORS.VALUE;
  }
  let body = s;
  let percentFactor = 1;
  if (body.endsWith("%")) {
    percentFactor = 0.01;
    body = body.slice(0, -1).trim();
    if (body === "") {
      return ERRORS.VALUE;
    }
  }
  // Require at least one digit somewhere; this shuts the door on
  // "Infinity", "NaN", "0x10", "1e" (Excel's own lexer refuses these).
  // The strict decimal grammar below also rejects "1_000" etc.
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    return ERRORS.VALUE;
  }
  const n = Number(body);
  if (!Number.isFinite(n)) {
    return ERRORS.VALUE;
  }
  return rvNumber(n * percentFactor);
}

/**
 * Coerce a runtime value to a number.
 * - Blank → 0
 * - Number → itself
 * - Boolean → 1 / 0
 * - String → parse or #VALUE!
 * - Error → propagate
 */
export function toNumberRV(v: RuntimeValue): NumberValue | ErrorValue {
  switch (v.kind) {
    case RVKind.Number:
      return v;
    case RVKind.Blank:
      return rvNumber(0);
    case RVKind.Boolean:
      return rvNumber(v.value ? 1 : 0);
    case RVKind.String: {
      return parseNumericString(v.value);
    }
    case RVKind.Error:
      return v;
    default:
      return ERRORS.VALUE;
  }
}

/**
 * Coerce a runtime value to a string.
 */
export function toStringRV(v: RuntimeValue): string {
  switch (v.kind) {
    case RVKind.String:
      return v.value;
    case RVKind.Number:
      return String(v.value);
    case RVKind.Boolean:
      return v.value ? "TRUE" : "FALSE";
    case RVKind.Blank:
      return "";
    case RVKind.Error:
      return v.code;
    default:
      return "";
  }
}

/**
 * Coerce a runtime value to a boolean.
 */
export function toBooleanRV(v: RuntimeValue): BooleanValue | ErrorValue {
  switch (v.kind) {
    case RVKind.Boolean:
      return v;
    case RVKind.Number:
      return rvBoolean(v.value !== 0);
    case RVKind.Blank:
      return rvBoolean(false);
    case RVKind.String: {
      const u = v.value.toUpperCase();
      if (u === "TRUE") {
        return rvBoolean(true);
      }
      if (u === "FALSE") {
        return rvBoolean(false);
      }
      return ERRORS.VALUE;
    }
    case RVKind.Error:
      return v;
    default:
      return ERRORS.VALUE;
  }
}

/**
 * Structural equality of scalar values.
 *
 * - Different kinds → false
 * - Number / Boolean / Blank → strict value equality (Blank always equal)
 * - String → case-insensitive comparison (Excel semantics)
 * - Error → not equal (errors do not compare equal to each other)
 */
/**
 * Three-way compare two scalars that share a kind.
 *
 * Returns a negative number if `a < b`, zero if equal, positive if `a > b`.
 * Returns `NaN` when the kinds differ or cannot be ordered (e.g. errors);
 * callers decide how to surface the incomparability — sort helpers usually
 * skip NaN pairs, while comparison operators route to a kind-priority
 * tiebreak. Strings are compared case-insensitively to match Excel.
 */
export function compareScalarsSameKind(a: ScalarValue, b: ScalarValue): number {
  if (a.kind !== b.kind) {
    return Number.NaN;
  }
  switch (a.kind) {
    case RVKind.Number:
      return a.value - (b as NumberValue).value;
    case RVKind.String: {
      const al = a.value.toLowerCase();
      const bl = (b as StringValue).value.toLowerCase();
      return al < bl ? -1 : al > bl ? 1 : 0;
    }
    case RVKind.Boolean: {
      const bv = (b as BooleanValue).value;
      return a.value === bv ? 0 : a.value ? 1 : -1;
    }
    case RVKind.Blank:
      return 0;
    default:
      return Number.NaN;
  }
}

/** Whether `a` and `b` are the same value — the same kind and, as stored, the same contents. */
export function sameScalar(a: ScalarValue, b: ScalarValue): boolean {
  switch (a.kind) {
    case RVKind.Blank:
      return b.kind === RVKind.Blank;
    case RVKind.Error:
      return b.kind === RVKind.Error && a.code === b.code;
    default:
      return b.kind === a.kind && Object.is(a.value, (b as typeof a).value);
  }
}

export function scalarEquals(a: ScalarValue, b: ScalarValue): boolean {
  if (a.kind !== b.kind) {
    return false;
  }
  switch (a.kind) {
    case RVKind.Number:
      return a.value === (b as NumberValue).value;
    case RVKind.String:
      return a.value.toLowerCase() === (b as StringValue).value.toLowerCase();
    case RVKind.Boolean:
      return a.value === (b as BooleanValue).value;
    case RVKind.Blank:
      return true;
    default:
      return false;
  }
}

/**
 * What a formula cell holds for the result `v`: an empty cell is 0 — as the whole result, or as
 * an element of an array the formula spills — because that is the value Excel stores and shows
 * (`=A9` over an empty A9 is 0, and so is the empty element of `=A1:A3`). It is the cell's value,
 * so a formula reading that cell sees 0 too (`ISBLANK` is FALSE). Only the result is converted:
 * inside an expression an empty cell stays empty (`A9=""` is TRUE). An empty string is not an
 * empty cell and stays `""`.
 */
export function toCellResult(v: RuntimeValue): RuntimeValue {
  if (v.kind === RVKind.Blank) {
    return ZERO;
  }
  if (v.kind !== RVKind.Array) {
    return v;
  }
  const fill = v.fill?.kind === RVKind.Blank ? ZERO : v.fill;
  if (fill === v.fill && !v.rows.some(row => row.some(cell => cell.kind === RVKind.Blank))) {
    return v;
  }
  return {
    ...v,
    rows: v.rows.map(row => row.map(cell => (cell.kind === RVKind.Blank ? ZERO : cell))),
    ...(fill ? { fill } : {})
  };
}

const ZERO: NumberValue = { kind: RVKind.Number, value: 0 };

/**
 * Get the top-left scalar from any value (for implicit intersection fallback).
 */
export function topLeft(v: RuntimeValue): ScalarValue {
  if (isScalar(v)) {
    return v;
  }
  if (v.kind === RVKind.Array) {
    if (v.height === 0 || v.width === 0) {
      return BLANK;
    }
    return arrayCell(v, 0, 0);
  }
  // Reference, Lambda → need context to resolve
  return ERRORS.VALUE;
}

// ============================================================================
// Snapshot Value Conversion
// ============================================================================

/**
 * Convert a SnapshotCellValue to a RuntimeValue.
 */
export function fromSnapshotValue(
  v: number | string | boolean | { error: string } | null
): ScalarValue {
  if (v === null) {
    return BLANK;
  }
  if (typeof v === "number") {
    return rvNumber(v);
  }
  if (typeof v === "string") {
    return rvString(v);
  }
  if (typeof v === "boolean") {
    return rvBoolean(v);
  }
  if (typeof v === "object" && "error" in v) {
    return rvError(v.error as ErrorCode);
  }
  return BLANK;
}
