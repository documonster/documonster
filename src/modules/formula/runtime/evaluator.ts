/**
 * Evaluator — Execute BoundExpr using the RuntimeValue system.
 *
 * The evaluator operates on BoundExpr (from the compile phase),
 * WorkbookSnapshot (from the snapshot phase), and RuntimeValue
 * (the value system).
 */

import { parseDefinedNameRange } from "@formula/compile/address-utils";
import type { BindingContext } from "@formula/compile/binder";
import { bind } from "@formula/compile/binder";
import type {
  BoundExpr,
  BoundCellRef,
  BoundAreaRef,
  BoundCall,
  BoundSpecialCall,
  BoundNameExpr,
  BoundLambda
} from "@formula/compile/bound-ast";
import { BoundExprKind, nameExprKey, nameExprLocalKey } from "@formula/compile/bound-ast";
import type { CompiledFormula } from "@formula/compile/compiled-formula";
import type { DynamicReads } from "@formula/compile/dependency-analysis";
import {
  LAST_COL,
  LAST_ROW,
  lookupResultShape,
  stretchArea
} from "@formula/compile/stretched-range";
import {
  resolveStructuredRefRows,
  buildTableGeometry,
  resolveStructuredRefColumns
} from "@formula/compile/structured-ref-utils";
import { FormulaError } from "@formula/errors";
import { selectIndexArea } from "@formula/functions/lookup";
import type { WorkbookSnapshot, WorksheetSnapshot } from "@formula/integration/workbook-snapshot";
import {
  snapshotCellKey,
  formulaCellKey,
  resolveDefinedName as resolveDefinedNameFromSnapshot
} from "@formula/integration/workbook-snapshot";
import { isSpillAvailable, previousGhostOwner } from "@formula/materialize/spill-availability";
import type { SpillRegion } from "@formula/materialize/writeback-plan";
import type { FunctionRuntimeContext } from "@formula/runtime/function-context";
import { lookupFunction } from "@formula/runtime/function-registry";
import type { FunctionDescriptor } from "@formula/runtime/function-registry";
import { LiveSpills } from "@formula/runtime/live-spills";
import { RangeReadCache } from "@formula/runtime/range-read-cache";
import type {
  RuntimeValue,
  ScalarValue,
  ArrayValue,
  LambdaValue,
  ErrorValue,
  RefArea
} from "@formula/runtime/values";
import {
  RVKind,
  BLANK,
  ERRORS,
  rvNumber,
  rvString,
  rvBoolean,
  rvError,
  rvArray,
  rvArrayRect,
  rvSparseArray,
  arrayCell,
  denseArray,
  mapArray,
  storedWidth,
  rvRef,
  rvCellRef,
  rvLambda,
  isError,
  isScalar,
  isLambda,
  toNumberRV,
  toStringRV,
  toBooleanRV,
  topLeft,
  toCellResult,
  scalarEquals,
  sameScalar,
  forEachCellRun,
  subArray,
  MAX_ARRAY_CELLS,
  tooLargeToExpand,
  compareScalarsSameKind,
  fromSnapshotValue
} from "@formula/runtime/values";
import {
  FUNCTION_ID_BY_NAME,
  functionClasses,
  futureFunctionClasses,
  paramClassAt,
  type FunctionClasses
} from "@formula/syntax/function-table";
import { parse } from "@formula/syntax/parser";
import { SPILL_OPERATOR, stripFunctionPrefix } from "@formula/syntax/token-types";
import { tokenize } from "@formula/syntax/tokenizer";
import { excelNameKey, sheetNameKey } from "@utils/name-key";

// ============================================================================
// Eval Session
// ============================================================================

/**
 * Cached formula evaluation result with both scalar and raw forms.
 * The scalar form is used by dependent formulas (implicit intersection applied).
 * The raw form preserves the full array for dynamic array / CSE materialization.
 */
interface CachedResult {
  /** Scalar (implicit-intersected, dereferenced) result. */
  readonly scalar: RuntimeValue;
  /** Raw (full array) result. Only differs from scalar for array formulas. */
  readonly raw: RuntimeValue;
}

/**
 * A map that reports every change made to it — `undefined` for `clear` — so that what depends on
 * its contents can tell when to stop trusting a copy.
 */
class ReportingMap<V> extends Map<string, V> {
  constructor(private readonly changed: (key: string | undefined) => void) {
    super();
  }

  override set(key: string, value: V): this {
    super.set(key, value);
    this.changed(key);
    return this;
  }

  override delete(key: string): boolean {
    const had = super.delete(key);
    if (had) {
      this.changed(key);
    }
    return had;
  }

  override clear(): void {
    super.clear();
    this.changed(undefined);
  }
}

/**
 * Per-calculation mutable state.
 */
export class EvalSession {
  /** Cells currently on the evaluation call stack (circular-ref detection). */
  readonly evaluating = new Set<string>();
  /**
   * Unified formula result cache.
   * Each entry holds both the scalar form (for dependents) and the raw form
   * (for materialize). This replaces the previous separate cache/rawCache
   * pattern with a single, self-documenting structure.
   */
  readonly resultCache: Map<string, CachedResult> = new ReportingMap(key => this.noteChange(key));
  /** Cache for runtime name resolution (defined names that need parsing). */
  readonly nameCache = new Map<string, RuntimeValue>();
  /** Fallback values for circular references during iterative calculation. */
  readonly circularFallback: Map<string, RuntimeValue> = new ReportingMap(key =>
    this.noteChange(key)
  );
  /** Full previous-iteration results used when reading circular spill elements. */
  readonly circularRawFallback: Map<string, RuntimeValue> = new ReportingMap(key =>
    this.noteChange(key)
  );
  /**
   * The ranges read so far, for the next formula that reads one of them. Every change above
   * — a result, a fallback — and every spill appearing or going is reported to it.
   */
  readonly reads = new RangeReadCache();

  /**
   * The spills of this calculation, one rectangle per master (`addSpill`, `removeSpill`).
   *
   * Populated as soon as a dynamic-array formula is evaluated and yields
   * an array result. Downstream formulas that read a cell inside the
   * spill region look the master's cached array up through it and
   * return the correct element — even before materialize has written
   * the ghost cells to the snapshot.
   */
  readonly liveSpills = new LiveSpills();
  /**
   * The last row and column any live spill of this session has reached, per sheet (keyed by
   * `sheetNameKey`). A spill can land below or right of the snapshot's used range, which is
   * where a read stops, so the read extent takes this in. It only grows: a spill that is
   * later withdrawn leaves blanks behind, and reading those costs time, not correctness.
   */
  readonly spillExtents = new Map<string, { rows: number; cols: number }>();
  /**
   * The previous calculation's spills. Their cells that still hold what was spilled there are
   * logically absent during this calculation (`previousGhostOwner`): a new spill may take them
   * over, and where it no longer reaches, they read as blank rather than as stale values.
   */
  previousSpills: ReadonlyMap<string, SpillRegion> = new Map();

  /**
   * Runtime dependency recorder — tracks cell accesses made during evaluation.
   *
   * When a formula with `hasDynamicRefs` (INDIRECT/OFFSET) is being evaluated,
   * every `getCellValue` call records the cell it read, and every
   * `buildRangeArray` call the area — one rectangle, however many cells. After
   * evaluation they are added to the compiled static dependencies, and expand
   * as those do, to produce a complete dependency graph.
   *
   * Key: formula cell key being evaluated → what it read.
   * Only populated for formulas that have `hasDynamicRefs === true`.
   */
  readonly dynamicDeps = new Map<string, RecordedReads>();

  /**
   * The formula cell key currently being recorded (null if recording is off).
   * Set before evaluating a formula with dynamic refs, cleared after.
   */
  recordingKey: string | null = null;

  /**
   * Current LAMBDA invocation depth. Guards against unbounded recursion
   * (e.g. `LAMBDA(x, x(x))(LAMBDA(x, x(x)))`) that would otherwise overflow
   * the JS call stack. Excel documents a recursion limit of ~256.
   */
  lambdaDepth = 0;

  /**
   * How many calls have been made to a function that may answer differently for the same
   * arguments (`UNREPEATABLE_FUNCTIONS`, a host function that is not `repeatable`). A lambda call during which
   * this did not change answers the same when made again with the same arguments.
   */
  unrepeatableCalls = 0;

  /**
   * AST cache for INDIRECT re-parsing. INDIRECT receives a runtime string
   * describing a reference; re-parsing it per invocation would be wasted
   * work, so we memoise the `bound` expression keyed on the reference
   * text. This belongs to the session (per-calculation lifetime) rather
   * than the snapshot because the bindings depend on the evaluation
   * context.
   */
  readonly indirectAstCache = new Map<string, BoundExpr>();

  makeKey(sheet: string, row: number, col: number): string {
    return formulaCellKey(sheet, row, col);
  }

  /** Record that `masterKey` spills `height` × `width` cells from `top`:`left` of `sheet`. */
  addSpill(
    masterKey: string,
    sheet: string,
    top: number,
    left: number,
    height: number,
    width: number
  ): void {
    const footprint = this.liveSpills.add(masterKey, sheet, top, left, height, width);
    this.reads.noteArea(sheet, footprint.top, footprint.left, footprint.bottom, footprint.right);
    const sheetKey = sheetNameKey(sheet);
    const reached = this.spillExtents.get(sheetKey);
    if (!reached) {
      this.spillExtents.set(sheetKey, { rows: footprint.bottom, cols: footprint.right });
    } else {
      reached.rows = Math.max(reached.rows, footprint.bottom);
      reached.cols = Math.max(reached.cols, footprint.right);
    }
  }

  /** Forget the spill of `masterKey`, if it has one. */
  removeSpill(masterKey: string): void {
    const footprint = this.liveSpills.remove(masterKey);
    if (footprint) {
      this.reads.noteArea(
        footprint.sheet,
        footprint.top,
        footprint.left,
        footprint.bottom,
        footprint.right
      );
    }
  }

  /**
   * The value of the formula cell `key` may have changed, and with it what its spill shows;
   * `undefined` when any may have.
   */
  private noteChange(key: string | undefined): void {
    if (key === undefined) {
      this.reads.flush();
      return;
    }
    const bang = key.lastIndexOf("!");
    const colon = key.lastIndexOf(":");
    const sheet = key.slice(0, bang);
    this.reads.noteCell(sheet, Number(key.slice(bang + 1, colon)), Number(key.slice(colon + 1)));
    const footprint = this.liveSpills.footprintOf(key);
    if (footprint) {
      this.reads.noteArea(sheet, footprint.top, footprint.left, footprint.bottom, footprint.right);
    }
  }

  /**
   * Record a cell access for the currently-recording formula.
   */
  recordAccess(sheet: string, row: number, col: number): void {
    if (this.recordingKey === null) {
      return;
    }
    const reads = this.recordedReads(this.recordingKey);
    const key = formulaCellKey(sheet, row, col);
    if (!reads.cellKeys.has(key)) {
      reads.cellKeys.add(key);
      reads.cells.push({ sheet, row, col });
    }
  }

  /** Record that the currently-recording formula read an area as a whole. */
  recordAreaAccess(sheet: string, top: number, left: number, bottom: number, right: number): void {
    if (this.recordingKey === null) {
      return;
    }
    const reads = this.recordedReads(this.recordingKey);
    const key = `${sheet}!${top}:${left}:${bottom}:${right}`;
    if (!reads.areaKeys.has(key)) {
      reads.areaKeys.add(key);
      reads.areas.push({ sheet, top, left, bottom, right });
    }
  }

  /** Begin recording for the formula `key`, discarding what it read before. */
  startRecording(key: string): void {
    this.recordingKey = key;
    this.dynamicDeps.set(key, noReads());
  }

  private recordedReads(key: string): RecordedReads {
    let reads = this.dynamicDeps.get(key);
    if (!reads) {
      reads = noReads();
      this.dynamicDeps.set(key, reads);
    }
    return reads;
  }
}

function noReads(): RecordedReads {
  return { cells: [], cellKeys: new Set(), areas: [], areaKeys: new Set() };
}

/** What one formula read while recording: `DynamicReads`, and their keys so each is kept once. */
interface RecordedReads extends DynamicReads {
  readonly cells: { sheet: string; row: number; col: number }[];
  readonly cellKeys: Set<string>;
  readonly areas: RefArea[];
  readonly areaKeys: Set<string>;
}

// ============================================================================
// Eval Context
// ============================================================================

/**
 * The evaluation context. Carries the snapshot and compiled formula map
 * for the evaluator to access cell values and resolve names at runtime.
 * Short-lived per-calculation state (caches, iteration flags, etc.) lives
 * on `EvalSession` instead.
 */
export interface EvalContext {
  /** The workbook snapshot. */
  readonly snapshot: WorkbookSnapshot;
  /** Map from formula cell key to CompiledFormula. */
  readonly compiledFormulas: ReadonlyMap<string, CompiledFormula>;
  /** The current sheet name (for relative references). */
  currentSheet: string;
  /** Current cell address being evaluated. */
  currentAddress?: { sheet: string; row: number; col: number };
  /** Local variable bindings from LET expressions. */
  localBindings?: Map<string, RuntimeValue>;
  /**
   * User-registered functions that take precedence over the built-in
   * registry. Lookup happens in `evaluateCall` — a matching
   * descriptor here shadows any built-in of the same name. Keys are
   * canonical uppercase names (prefix-stripped on register).
   */
  readonly userFunctions?: ReadonlyMap<string, FunctionDescriptor>;
  /** Workbook date system passed explicitly to native functions. */
  readonly date1904: boolean;
  /**
   * Pre-built native-function context for this calculation. Reused across every
   * `invoke` call so hot paths do not allocate one object per function call.
   */
  readonly functionContext: FunctionRuntimeContext;
}

// ============================================================================
// Main Evaluate Function
// ============================================================================

/**
 * Exhaustiveness helper — TypeScript narrows `never` here to prove that
 * every discriminated-union variant was handled. At runtime this should be
 * unreachable; if a new variant is added without a case, compilation fails.
 */
function assertNever(x: never): never {
  throw new FormulaError(`unexpected variant: ${JSON.stringify(x)}`);
}

/**
 * Evaluate a BoundExpr to produce a RuntimeValue.
 */
export function evaluate(expr: BoundExpr, ctx: EvalContext, session: EvalSession): RuntimeValue {
  switch (expr.kind) {
    case BoundExprKind.Literal:
      return evaluateLiteral(expr);

    case BoundExprKind.CellRef:
      // Inlined: the wrapper function did nothing beyond forwarding.
      // Cell refs are the hottest AST node in the evaluator; saving one
      // call frame per reference meaningfully shortens the trace for
      // workbooks with tens of thousands of cells.
      return rvCellRef(expr.sheet, expr.row, expr.col);

    case BoundExprKind.AreaRef:
      return rvRef(expr.sheet, expr.top, expr.left, expr.bottom, expr.right);

    case BoundExprKind.ColRangeRef:
      return evaluateColRange(expr);

    case BoundExprKind.RowRangeRef:
      return evaluateRowRange(expr);

    case BoundExprKind.Ref3D:
      return evaluateRef3D(expr);

    case BoundExprKind.BinaryOp:
      return evaluateBinaryOp(expr.op, expr.left, expr.right, ctx, session);

    case BoundExprKind.UnaryOp:
      return evaluateUnaryOp(expr.op, expr.operand, ctx, session);

    case BoundExprKind.Percent:
      return evaluatePercent(expr.operand, ctx, session);

    case BoundExprKind.Call:
      return expr.callee === undefined
        ? evaluateCall(expr, ctx, session)
        : evaluateInvoke(expr.callee, expr.args, ctx, session);

    case BoundExprKind.SpecialCall:
      return evaluateSpecialCall(expr, ctx, session);

    case BoundExprKind.Array:
      return evaluateArrayLiteral(expr, ctx, session);

    case BoundExprKind.NameExpr:
      return evaluateNameExpr(expr, ctx, session);

    case BoundExprKind.Lambda:
      return evaluateLambdaExpr(expr, ctx);

    case BoundExprKind.StructuredRef:
      return evaluateStructuredRef(expr, ctx, session);

    case BoundExprKind.UnionRef:
      return evaluateUnionRef(expr, ctx, session);

    default:
      return assertNever(expr);
  }
}

// ============================================================================
// Literal
// ============================================================================

function evaluateLiteral(expr: {
  value: number | string | boolean | null;
  errorCode?: string;
}): ScalarValue {
  if (expr.errorCode) {
    return rvError(expr.errorCode as ErrorValue["code"]);
  }
  if (expr.value === null) {
    return BLANK;
  }
  if (typeof expr.value === "number") {
    return rvNumber(expr.value);
  }
  if (typeof expr.value === "string") {
    return rvString(expr.value);
  }
  if (typeof expr.value === "boolean") {
    return rvBoolean(expr.value);
  }
  return BLANK;
}

// ============================================================================
// Cell Reference
// ============================================================================

// ============================================================================
// Cell / Area Reference — inlined at the `evaluate` switch above.
// ============================================================================
// Single-arg wrappers used to exist here (`evaluateCellRef` / `evaluateAreaRef`);
// they did nothing beyond forwarding to `rvCellRef` / `rvRef`. Since the
// evaluator dispatches these on every cell in every formula, we inline
// them at the caller to shave one call frame.

// A whole column or row is a reference to all of it — `ROWS(A:A)` is 1048576 and `MATCH` counts
// from row 1 — and so is the array it is read as: `buildRangeArray` keeps the area's size and
// stores only the cells up to the sheet's used area.
function evaluateColRange(expr: {
  sheet: string;
  leftCol: number;
  rightCol: number;
}): RuntimeValue {
  return rvRef(expr.sheet, 1, expr.leftCol, LAST_ROW, expr.rightCol);
}

function evaluateRowRange(expr: {
  sheet: string;
  topRow: number;
  bottomRow: number;
}): RuntimeValue {
  return rvRef(expr.sheet, expr.topRow, 1, expr.bottomRow, LAST_COL);
}

/** The last row and column of a sheet that can hold a value; every cell beyond is blank. */
interface ReadExtent {
  readonly rows: number;
  readonly cols: number;
}

/**
 * The extent of `sheet`: its used range, or further where a live spill of this session reached.
 */
function usedExtent(sheet: string, ctx: EvalContext, session: EvalSession): ReadExtent {
  const key = sheetNameKey(sheet);
  return sheetExtent(ctx.snapshot.worksheetsByName.get(key), key, session);
}

/** `usedExtent` of the sheet `ws`, whose `sheetNameKey` is `key`. */
function sheetExtent(
  ws: WorksheetSnapshot | undefined,
  key: string,
  session: EvalSession
): ReadExtent {
  const dims = ws?.dimensions;
  const spilled = session.spillExtents.get(key);
  return {
    rows: Math.max(dims?.bottom ?? 0, spilled?.rows ?? 0),
    cols: Math.max(dims?.right ?? 0, spilled?.cols ?? 0)
  };
}

function evaluateRef3D(expr: {
  sheets: readonly string[];
  inner: BoundCellRef | BoundAreaRef;
}): RuntimeValue {
  const areas: RefArea[] = [];
  for (const sheet of expr.sheets) {
    if (expr.inner.kind === BoundExprKind.CellRef) {
      areas.push({
        sheet,
        top: expr.inner.row,
        left: expr.inner.col,
        bottom: expr.inner.row,
        right: expr.inner.col
      });
    } else {
      // A whole column or row stays whole; `buildRangeArray` reads only each sheet's data.
      const { top, left, bottom, right } = expr.inner;
      areas.push({ sheet, top, left, bottom, right });
    }
  }
  return { kind: RVKind.Reference, areas };
}

// ============================================================================
// Build Range Array from Snapshot
// ============================================================================

/**
 * The cells of `sheet`'s area `top`:`left`–`bottom`:`right`, as an array of the area's size. Only
 * the cells up to the sheet's extent (`usedExtent`) are looked up and stored; every cell beyond
 * is blank and is the array's `fill`, so `A:A` or `$B$1:$C$1000000` costs what the data costs.
 */
function buildRangeArray(
  ctx: EvalContext,
  session: EvalSession,
  sheet: string,
  top: number,
  left: number,
  bottom: number,
  right: number
): ArrayValue {
  const ws = ctx.snapshot.worksheetsByName.get(sheetNameKey(sheet));
  // Use the canonical sheet name for cache-key computation so that a
  // mis-cased sheet identifier (e.g. `sheet1` when the workbook has
  // `Sheet1`) doesn't bypass the compiled-formula / result caches. The
  // map is keyed by snapshot.worksheets[].name, so any divergence would
  // cause spurious re-compilation.
  const canonicalSheet = ws?.name ?? sheet;
  session.recordAreaAccess(canonicalSheet, top, left, bottom, right);

  // Missing worksheet: every cell is blank. The tokenizer and binder usually report these as
  // #REF! at compile time, but `evaluateRef3D` and runtime INDIRECT can still synthesise refs
  // into non-existent sheets.
  if (!ws) {
    return rvSparseArray([], bottom - top + 1, right - left + 1, BLANK, top, left);
  }
  // A range read before is handed out again while nothing inside it has changed.
  const readKey = `${canonicalSheet}!${top}:${left}:${bottom}:${right}`;
  const kept = session.reads.get(readKey);
  if (kept) {
    return kept;
  }
  const stamp = session.reads.stamp();
  const array = readRangeCells(ctx, session, ws, top, left, bottom, right);
  session.reads.offer(readKey, array, stamp, canonicalSheet, top, left, bottom, right);
  return array;
}

/** `buildRangeArray`'s read of the cells themselves. */
function readRangeCells(
  ctx: EvalContext,
  session: EvalSession,
  ws: WorksheetSnapshot,
  top: number,
  left: number,
  bottom: number,
  right: number
): ArrayValue {
  const { cells, hiddenRows: wsHiddenRows, name: canonicalSheet } = ws;
  const compiledFormulas = ctx.compiledFormulas;
  const resultCache = session.resultCache;
  const height = bottom - top + 1;
  const width = right - left + 1;
  // Looked up per cell only where they can hold anything: a spill on this sheet, a ghost of the
  // previous calculation's.
  const spills = session.liveSpills.hasSheet(canonicalSheet);
  const ghosts = session.previousSpills.size > 0;

  const rows: ScalarValue[][] = [];
  // Positions of SUBTOTAL/AGGREGATE outputs and of hidden rows, made into masks at the end — only
  // when the range has any, so a plain data range carries no extra metadata.
  const subtotalCells: (readonly [number, number])[] = [];
  const hiddenRows: number[] = [];
  // How far the data reaches. It is taken again before a row or column is given up on, because a
  // formula this read evaluates may spill past it — always below and right of itself, so never
  // into a row or column already given up on.
  const sheetKey = sheetNameKey(canonicalSheet);
  let limit = sheetExtent(ws, sheetKey, session);
  let storedCols = 0;
  for (let r = top; r <= bottom; r++) {
    if (r > limit.rows) {
      limit = sheetExtent(ws, sheetKey, session);
      if (r > limit.rows) {
        break;
      }
    }
    const ri = r - top;
    const row: ScalarValue[] = [];
    // Record row visibility — SUBTOTAL 1xx / AGGREGATE opt 5/7 use it.
    if (wsHiddenRows?.has(r)) {
      hiddenRows.push(ri);
    }
    for (let c = left; c <= right; c++) {
      const ci = c - left;
      if (c > limit.cols) {
        limit = sheetExtent(ws, sheetKey, session);
        if (c > limit.cols) {
          break;
        }
      }

      const cell = cells.get(snapshotCellKey(r, c));
      if (!cell) {
        // No snapshot cell yet — might still be inside a live spill
        // (e.g. reading A2..A5 while A1 = SEQUENCE(5) is still being
        // materialized). See `readLiveSpill` for the lookup path.
        const live = spills ? readLiveSpill(canonicalSheet, r, c, session) : undefined;
        row[ci] = live ? topLeft(live) : BLANK;
        continue;
      }

      if (cell.formulaKind !== "none" && cell.formula) {
        const fKey = formulaCellKey(canonicalSheet, r, c);
        const compiled = compiledFormulas.get(fKey);
        // Mark SUBTOTAL/AGGREGATE output cells so an outer SUBTOTAL /
        // AGGREGATE over this range knows to skip them (Excel's
        // no-double-count semantics).
        if (compiled?.isSubtotalOutput) {
          subtotalCells.push([ri, ci]);
        }
        const cached = resultCache.get(fKey);
        if (cached !== undefined) {
          row[ci] = topLeft(cached.scalar);
          continue;
        }
        if (compiled) {
          row[ci] = topLeft(evaluateFormula(compiled, ctx, session));
          continue;
        }
      }

      // Non-formula snapshot cell — but it might still be a ghost slot
      // that a fresh dynamic-array spill is about to overwrite. Prefer
      // the live value when a master is registered so this-pass SUM /
      // LOOKUP / etc. see the new spill immediately.
      const live = spills ? readLiveSpill(canonicalSheet, r, c, session) : undefined;
      if (live) {
        row[ci] = topLeft(live);
        continue;
      }
      if (ghosts && previousGhostOwner(session.previousSpills, ws.id, r, c, cell) !== undefined) {
        row[ci] = BLANK;
        continue;
      }
      row[ci] = topLeft(fromSnapshotValue(cell.value));
    }
    storedCols = Math.max(storedCols, row.length);
    rows.push(row);
  }
  // The stored block is rectangular: a row read before a spill widened the extent is blank there.
  for (const row of rows) {
    if (row.length < storedCols) {
      const read = row.length;
      row.length = storedCols;
      row.fill(BLANK, read);
    }
  }
  let subtotalMask: boolean[][] | undefined;
  if (subtotalCells.length > 0) {
    // Rows without such a cell share one row of `false`.
    const unmasked = new Array<boolean>(storedCols).fill(false);
    subtotalMask = new Array<boolean[]>(rows.length).fill(unmasked);
    for (const [ri, ci] of subtotalCells) {
      if (subtotalMask[ri] === unmasked) {
        subtotalMask[ri] = unmasked.slice();
      }
      subtotalMask[ri][ci] = true;
    }
  }
  let hiddenRowMask: boolean[] | undefined;
  if (hiddenRows.length > 0) {
    hiddenRowMask = new Array<boolean>(rows.length).fill(false);
    for (const ri of hiddenRows) {
      hiddenRowMask[ri] = true;
    }
  }
  return rvSparseArray(rows, height, width, BLANK, top, left, subtotalMask, hiddenRowMask);
}

// ============================================================================
// Dereference: Reference → concrete value
// ============================================================================

/**
 * Resolve a `ReferenceValue` to its concrete value (scalar or array).
 * - Single-cell references (from CellRef nodes) resolve to a scalar.
 * - Area references (even 1x1 from A1:A1) produce an array.
 * - A reference to more than one area (a 3-D reference, a union) is `#VALUE!`, as Excel has it,
 *   except to a function that takes one (`multiArea`, `MULTI_AREA_FUNCTIONS`): it then reads as
 *   the cells of each area in turn, as wide as the widest. Those functions take the cells and
 *   not their places, so the blank cells past each area's data are counted at the end, as the
 *   array's fill, rather than stored between the areas.
 * Non-reference values are returned unchanged.
 */
function dereferenceValue(
  v: RuntimeValue,
  ctx: EvalContext,
  session: EvalSession,
  multiArea = false
): RuntimeValue {
  if (v.kind !== RVKind.Reference) {
    return v;
  }
  if (v.areas.length === 0) {
    return BLANK;
  }
  // Single-cell references (from CellRef nodes) resolve to scalar
  if (v.singleCell) {
    const area = v.areas[0];
    return getCellValue(area.sheet, area.top, area.left, ctx, session);
  }
  const readArea = (area: RefArea): ArrayValue =>
    buildRangeArray(ctx, session, area.sheet, area.top, area.left, area.bottom, area.right);
  // Single area — build range array
  if (v.areas.length === 1) {
    return readArea(v.areas[0]);
  }
  if (!multiArea) {
    return ERRORS.VALUE;
  }
  const arrays = v.areas.map(readArea);
  const width = Math.max(...arrays.map(arr => arr.width));
  let height = 0;
  const allRows: ScalarValue[][] = [];
  // Masks follow the stored rows; they are made only once an area has one.
  let mergedSubtotal: boolean[][] | undefined;
  let mergedHidden: boolean[] | undefined;
  for (const arr of arrays) {
    height += arr.height;
    const startRow = allRows.length;
    for (const row of arr.rows) {
      const padded = row.slice();
      padded.length = width;
      allRows.push(padded.fill(BLANK, row.length));
    }
    if (arr.subtotalMask && !mergedSubtotal) {
      mergedSubtotal = Array.from({ length: startRow }, () => []);
    }
    if (arr.hiddenRowMask && !mergedHidden) {
      mergedHidden = new Array<boolean>(startRow).fill(false);
    }
    if (mergedSubtotal || mergedHidden) {
      arr.rows.forEach((_, r) => {
        mergedSubtotal?.push(arr.subtotalMask ? [...arr.subtotalMask[r]] : []);
        mergedHidden?.push(arr.hiddenRowMask?.[r] ?? false);
      });
    }
  }
  return rvSparseArray(
    allRows,
    height,
    width,
    BLANK,
    undefined,
    undefined,
    mergedSubtotal,
    mergedHidden
  );
}

// ============================================================================
// Get Cell Value from Snapshot
// ============================================================================

function getCellValue(
  sheetName: string,
  row: number,
  col: number,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const ws = ctx.snapshot.worksheetsByName.get(sheetNameKey(sheetName));
  if (!ws) {
    // Record the access before returning — still a valid dependency
    // edge even if the sheet is missing (it'll surface as BLANK
    // downstream, but an INDIRECT-produced read should still register).
    if (session.recordingKey !== null) {
      session.recordAccess(sheetName, row, col);
    }
    return BLANK;
  }
  // Normalise to the canonical sheet name so downstream cache keys
  // (compiled formulas, result cache, spill map) all hit the same
  // entries regardless of how the caller cased the input.
  const canonicalSheet = ws.name;
  // Record this access for runtime dependency tracking. Inline guard
  // avoids the function call overhead in the common case where no
  // recording is active (formulas without dynamic refs).
  if (session.recordingKey !== null) {
    session.recordAccess(canonicalSheet, row, col);
  }

  const cellKey = snapshotCellKey(row, col);
  const cell = ws.cells.get(cellKey);
  if (!cell) {
    // The cell isn't in the snapshot, but we might still have a live
    // spill value for it — look up the master formula and extract the
    // right array element. Matters when a downstream formula like
    // `SUM(A1:A5)` runs before materialize writes the ghost cells for
    // `A1 = SEQUENCE(5)` into the snapshot.
    return readLiveSpill(canonicalSheet, row, col, session) ?? BLANK;
  }

  // If this cell has a formula, evaluate it
  if (cell.formulaKind !== "none" && cell.formula) {
    // Use `ws.name` (the snapshot's canonical case) rather than the
    // caller's `sheetName`, which could arrive mis-cased (e.g. the
    // user wrote `sheet1!A1` but the workbook has `Sheet1`). The
    // compiled-formula map is keyed by the canonical form, so a
    // mis-cased key would produce a spurious cache-miss + re-compile
    // per read — and worse, a different key than the one the
    // write-back cycle will later upsert.
    const fKey = formulaCellKey(canonicalSheet, row, col);

    // Check cache — return scalar form for dependency resolution
    const cached = session.resultCache.get(fKey);
    if (cached !== undefined) {
      return cached.scalar;
    }

    // Get compiled formula
    const compiled = ctx.compiledFormulas.get(fKey);
    if (compiled) {
      return evaluateFormula(compiled, ctx, session);
    }
  }

  // Non-formula cell — but it might also be a ghost for a live spill
  // (e.g. a value that exists in the snapshot from a previous calc
  // cycle but is about to be overwritten by a fresh spill). Prefer the
  // live value when a master is registered.
  const spill = readLiveSpill(canonicalSheet, row, col, session);
  if (spill) {
    return spill;
  }
  if (previousGhostOwner(session.previousSpills, ws.id, row, col, cell) !== undefined) {
    return BLANK;
  }
  return fromSnapshotValue(cell.value);
}

/**
 * Retrieve the spill-target value at (sheetName, row, col) from an
 * already-evaluated dynamic-array master. Returns `undefined` when no
 * master is registered for that cell — callers fall back to the
 * snapshot value or BLANK.
 */
function readLiveSpill(
  sheetName: string,
  row: number,
  col: number,
  session: EvalSession
): RuntimeValue | undefined {
  const spill = session.liveSpills.find(sheetName, row, col);
  if (!spill) {
    return undefined;
  }
  const current = session.resultCache.get(spill.masterKey)?.raw;
  const raw = current ?? session.circularRawFallback.get(spill.masterKey);
  if (!raw || raw.kind !== RVKind.Array) {
    return undefined;
  }
  const r = row - spill.top;
  const c = col - spill.left;
  return r < raw.height && c < raw.width ? arrayCell(raw, r, c) : undefined;
}

// ============================================================================
// Evaluate a Compiled Formula
// ============================================================================

/**
 * Shared implementation for evaluateFormula and evaluateFormulaRaw.
 *
 * Handles key computation, cache lookup, circular reference detection,
 * expression evaluation, and result caching.
 */
function evaluateFormulaInner(
  compiled: CompiledFormula,
  ctx: EvalContext,
  session: EvalSession
): CachedResult {
  const inst = compiled.instance;
  const key = session.makeKey(inst.sheetName, inst.row, inst.col);

  // Check cache
  const cached = session.resultCache.get(key);
  if (cached !== undefined) {
    return cached;
  }

  // Circular reference detection. Under iterative calculation the driver
  // (calculate-formulas-impl.ts) seeds `circularFallback` with the previous
  // iteration's result so the re-entrant lookup receives a stable value.
  // Outside of iterative mode the map is empty — we return 0 as the fallback,
  // matching Excel's "iterate with 0 seed" convention. This keeps simple
  // cycles like A1=A1+1 producing a number instead of an error, which is the
  // established behaviour for this engine (tests depend on this). For strict
  // circular-reference error reporting, enable iterative calculation and
  // observe convergence failure, or configure a custom fallback value.
  if (session.evaluating.has(key)) {
    const fallback = session.circularFallback.get(key);
    const val = fallback !== undefined ? fallback : rvNumber(0);
    return { scalar: val, raw: val };
  }

  session.evaluating.add(key);
  const prevAddress = ctx.currentAddress;
  const prevSheet = ctx.currentSheet;
  const prevRecording = session.recordingKey;
  ctx.currentAddress = { sheet: inst.sheetName, row: inst.row, col: inst.col };
  ctx.currentSheet = inst.sheetName;
  // Enable runtime dependency recording for formulas with dynamic refs
  if (compiled.hasDynamicRefs) {
    session.startRecording(key);
  }

  try {
    const result = evaluate(compiled.bound, ctx, session);
    // The cell's value: an empty result is 0 (`toCellResult`), for every reader of the cell and
    // every host the result is written to.
    const raw = toCellResult(dereferenceValue(result, ctx, session));
    const isDyn = compiled.instance.isDynamicArray || compiled.isDynamicArrayFunction;
    // A dynamic-array master shows the first cell of what it spills; an ordinary formula is intersected with its cell.
    const scalar = isDyn
      ? topLeft(raw)
      : toCellResult(dereferenceValue(implicitIntersect(result, ctx), ctx, session));
    session.removeSpill(key);
    const spillBlocked =
      isDyn &&
      raw.kind === RVKind.Array &&
      (raw.height > 1 || raw.width > 1) &&
      !canExposeLiveSpill(compiled, raw, ctx, session);
    const entry: CachedResult = spillBlocked
      ? { scalar: ERRORS.SPILL, raw: ERRORS.SPILL }
      : { scalar, raw };
    session.resultCache.set(key, entry);
    // Register the spill region if this is a dynamic-array formula
    // whose result is a multi-cell array. Downstream formulas that
    // read into the spill range (e.g. `=SUM(A1:A5)` over a
    // `=SEQUENCE(5)` master) can now pick up the ghost-cell values
    // before materialize writes them back to the snapshot.
    if (!spillBlocked && isDyn && raw.kind === RVKind.Array && (raw.height > 1 || raw.width > 1)) {
      session.addSpill(key, inst.sheetName, inst.row, inst.col, raw.height, raw.width);
    }
    return entry;
  } catch (err) {
    // Cache a #CALC! sentinel so a re-entrant lookup for the same cell does
    // not trigger repeated (exponentially growing) re-evaluation under
    // iterative calc or dependent recomputation. The exception is re-thrown
    // so the outer caller can still log / translate it into a sheet error.
    const fallback: CachedResult = { scalar: ERRORS.CALC, raw: ERRORS.CALC };
    session.resultCache.set(key, fallback);
    throw err;
  } finally {
    session.evaluating.delete(key);
    ctx.currentAddress = prevAddress;
    ctx.currentSheet = prevSheet;
    session.recordingKey = prevRecording;
  }
}

function canExposeLiveSpill(
  compiled: CompiledFormula,
  raw: ArrayValue,
  ctx: EvalContext,
  session: EvalSession
): boolean {
  const inst = compiled.instance;
  return isSpillAvailable({
    snapshot: ctx.snapshot,
    sheetName: inst.sheetName,
    sourceRow: inst.row,
    sourceCol: inst.col,
    rows: raw.height,
    cols: raw.width,
    sheetId: inst.sheetId,
    previousSpills: session.previousSpills,
    claims: session.liveSpills.overlapping(
      inst.sheetName,
      inst.row,
      inst.col,
      inst.row + raw.height - 1,
      inst.col + raw.width - 1
    )
  });
}

/**
 * Evaluate a compiled formula and return its **scalar** result.
 *
 * This is the standard evaluation path for regular (non-array) formulas.
 * The result is:
 * 1. Evaluated from the bound expression tree
 * 2. Implicit-intersected to a single value/reference
 * 3. Dereferenced if it's a reference
 * 4. Cached for subsequent lookups by dependent formulas
 *
 * Use `evaluateFormulaRaw` instead when the full array result is needed
 * (dynamic array formulas, CSE formulas).
 */
export function evaluateFormula(
  compiled: CompiledFormula,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  return evaluateFormulaInner(compiled, ctx, session).scalar;
}

/**
 * Evaluate a compiled formula and return the **raw** (possibly array) result.
 *
 * This is the evaluation path for dynamic array and CSE formulas where
 * the full array shape must be preserved for spill/distribution.
 *
 * Semantics:
 * - Both scalar and raw forms are stored in `session.resultCache` as a
 *   `CachedResult{scalar, raw}`. Dependent scalar formulas see the scalar
 *   form; the materialize layer retrieves the raw form.
 * - The return value is the full dereferenced result — may be an ArrayValue
 *   with height > 1 or width > 1.
 */
export function evaluateFormulaRaw(
  compiled: CompiledFormula,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  return evaluateFormulaInner(compiled, ctx, session).raw;
}

// ============================================================================
// Binary Operations
// ============================================================================

function evaluateBinaryOp(
  op: string,
  leftExpr: BoundExpr,
  rightExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  // Intersection operator (whitespace between two refs). Must be handled
  // BEFORE dereferencing so we can inspect the reference areas.
  if (op === " ") {
    return evaluateIntersection(leftExpr, rightExpr, ctx, session);
  }

  // Range operator `:` — union of two references into the bounding
  // rectangle. Needed when one side is a function call (e.g.
  // `B11:INDIRECT("B" & ROW()-1)`). Both sides must be references or
  // coerce to references; otherwise Excel returns #REF!.
  if (op === ":") {
    return evaluateRangeUnion(leftExpr, rightExpr, ctx, session);
  }

  const left = dereferenceValue(evaluate(leftExpr, ctx, session), ctx, session);
  const right = dereferenceValue(evaluate(rightExpr, ctx, session), ctx, session);

  const lIsArr = left.kind === RVKind.Array;
  const rIsArr = right.kind === RVKind.Array;

  if (lIsArr || rIsArr) {
    return broadcastBinaryOp(op, left, right);
  }

  return applyScalarBinaryOp(op, topLeft(left), topLeft(right));
}

/**
 * Excel's intersection operator — a whitespace character separating two
 * references (e.g. `A1:A10 B1:B10`).
 *
 * Semantics:
 * - Both operands must evaluate to single-area references. Otherwise the
 *   result is `#VALUE!` (matches Excel's behaviour when non-refs or
 *   multi-area refs are intersected).
 * - Intersection is the rectangle overlap of the two areas on the same
 *   sheet.
 * - If the areas do not overlap (or are on different sheets) the result
 *   is `#NULL!`, Excel's canonical "empty intersection" error.
 */
function evaluateIntersection(
  leftExpr: BoundExpr,
  rightExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const left = evaluate(leftExpr, ctx, session);
  const right = evaluate(rightExpr, ctx, session);

  if (isError(left)) {
    return left;
  }
  if (isError(right)) {
    return right;
  }
  if (left.kind !== RVKind.Reference || right.kind !== RVKind.Reference) {
    return ERRORS.VALUE;
  }
  if (left.areas.length !== 1 || right.areas.length !== 1) {
    return ERRORS.VALUE;
  }

  const la = left.areas[0];
  const ra = right.areas[0];

  if (sheetNameKey(la.sheet) !== sheetNameKey(ra.sheet)) {
    return ERRORS.NULL;
  }

  const top = Math.max(la.top, ra.top);
  const left_ = Math.max(la.left, ra.left);
  const bottom = Math.min(la.bottom, ra.bottom);
  const right_ = Math.min(la.right, ra.right);

  if (top > bottom || left_ > right_) {
    return ERRORS.NULL;
  }

  return rvRef(la.sheet, top, left_, bottom, right_);
}

/**
 * Range operator `:` applied at runtime. Normally `A1:B2` is merged by
 * the tokenizer, but patterns like `A1:INDIRECT("B5")` leave the colon
 * as a standalone operator. Both operands must evaluate to references
 * (single-cell or area); the result is the bounding rectangle of the
 * two reference ranges on the same sheet.
 *
 * Semantics:
 *   - Both sides must be references. Literal numbers / strings → #VALUE!.
 *   - References must live on the same sheet → else #REF!.
 *   - Multi-area references on either side → #REF! (Excel behavior).
 */
function evaluateRangeUnion(
  leftExpr: BoundExpr,
  rightExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const left = evaluate(leftExpr, ctx, session);
  const right = evaluate(rightExpr, ctx, session);

  if (isError(left)) {
    return left;
  }
  if (isError(right)) {
    return right;
  }
  if (left.kind !== RVKind.Reference || right.kind !== RVKind.Reference) {
    return ERRORS.VALUE;
  }
  if (left.areas.length !== 1 || right.areas.length !== 1) {
    return ERRORS.REF;
  }

  const la = left.areas[0];
  const ra = right.areas[0];

  if (sheetNameKey(la.sheet) !== sheetNameKey(ra.sheet)) {
    return ERRORS.REF;
  }

  // Bounding rectangle that spans both areas — this is the union /
  // range-op semantics (Excel), distinct from intersection which uses
  // min/max in the opposite direction.
  const top = Math.min(la.top, ra.top);
  const left_ = Math.min(la.left, ra.left);
  const bottom = Math.max(la.bottom, ra.bottom);
  const right_ = Math.max(la.right, ra.right);

  return rvRef(la.sheet, top, left_, bottom, right_);
}

function applyScalarBinaryOp(op: string, left: ScalarValue, right: ScalarValue): ScalarValue {
  if (isError(left)) {
    return left;
  }
  if (isError(right)) {
    return right;
  }

  // Concatenation
  if (op === "&") {
    const lStr = toStringRV(left);
    const rStr = toStringRV(right);
    return rvString(lStr + rStr);
  }

  // Comparison
  if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") {
    return rvBoolean(compareScalars(left, right, op));
  }

  // Arithmetic
  const lNum = toNumberRV(left);
  if (isError(lNum)) {
    return lNum;
  }
  const rNum = toNumberRV(right);
  if (isError(rNum)) {
    return rNum;
  }

  let result: number;
  switch (op) {
    case "+":
      result = lNum.value + rNum.value;
      break;
    case "-":
      result = lNum.value - rNum.value;
      break;
    case "*":
      result = lNum.value * rNum.value;
      break;
    case "/":
      if (rNum.value === 0) {
        return ERRORS.DIV0;
      }
      result = lNum.value / rNum.value;
      break;
    case "^":
      // Excel distinguishes `0 ^ n` for n < 0 (→ #DIV/0!, since it's
      // semantically 1/0) from other overflows (→ #NUM!). The generic
      // `isFinite` check below loses that distinction, so route the
      // division-by-zero case explicitly first. 0^0 is conventionally 1
      // (matches Excel and POWER()).
      if (lNum.value === 0) {
        if (rNum.value < 0) {
          return ERRORS.DIV0;
        }
        if (rNum.value === 0) {
          return rvNumber(1);
        }
      }
      result = Math.pow(lNum.value, rNum.value);
      if (Number.isNaN(result)) {
        // `Math.pow(-1, 0.5)` etc. — complex result; Excel reports #NUM!.
        return ERRORS.NUM;
      }
      break;
    default:
      return ERRORS.VALUE;
  }

  return !isFinite(result) ? ERRORS.NUM : rvNumber(result);
}

function compareScalars(left: ScalarValue, right: ScalarValue, op: string): boolean {
  let cmp: number;

  // Fast path — same kind, no blanks. Covers the vast majority of
  // comparisons and avoids the blank-normalisation allocation dance
  // below. compareScalarsSameKind handles Number/String/Boolean/Blank
  // intrinsically; the NaN case only arises for Error kinds.
  if (left.kind === right.kind && left.kind !== RVKind.Blank) {
    cmp = compareScalarsSameKind(left, right);
    if (!Number.isFinite(cmp)) {
      cmp = 0;
    }
  } else {
    // Normalize blanks to a neutral form of the opposing kind so formulas like
    // `"" = A1` (where A1 is blank) compare equal. Without this normalisation
    // Excel would route us to the cross-type tiebreak below.
    const l =
      left.kind === RVKind.Blank
        ? right.kind === RVKind.String
          ? rvString("")
          : right.kind === RVKind.Boolean
            ? rvBoolean(false)
            : rvNumber(0)
        : left;
    const r =
      right.kind === RVKind.Blank
        ? left.kind === RVKind.String
          ? rvString("")
          : left.kind === RVKind.Boolean
            ? rvBoolean(false)
            : rvNumber(0)
        : right;

    if (l.kind === r.kind) {
      cmp = compareScalarsSameKind(l, r);
      if (!Number.isFinite(cmp)) {
        cmp = 0;
      }
    } else {
      // Excel orders scalar kinds: Number < String < Boolean < Error/Blank.
      cmp = scalarKindOrder(l) - scalarKindOrder(r);
    }
  }

  switch (op) {
    case "=":
      return cmp === 0;
    case "<>":
      return cmp !== 0;
    case "<":
      return cmp < 0;
    case ">":
      return cmp > 0;
    case "<=":
      return cmp <= 0;
    case ">=":
      return cmp >= 0;
    default:
      return false;
  }
}

/** Kind-priority used by Excel when comparing scalars of different kinds. */
function scalarKindOrder(v: ScalarValue): number {
  switch (v.kind) {
    case RVKind.Number:
      return 0;
    case RVKind.String:
      return 1;
    case RVKind.Boolean:
      return 2;
    default:
      return 3; // Error / Blank — callers rarely reach this branch.
  }
}

/** Per function name, its operand classes when it returns one value, or `null` when it is never applied elementwise. */
const ELEMENTWISE_CLASSES = new Map<string, FunctionClasses | null>();

function elementwiseClasses(name: string): FunctionClasses | null {
  let classes = ELEMENTWISE_CLASSES.get(name);
  if (classes === undefined) {
    const id = FUNCTION_ID_BY_NAME.get(name);
    const found = id === undefined ? futureFunctionClasses(name) : functionClasses(id);
    classes = found.returns === "V" ? found : null;
    ELEMENTWISE_CLASSES.set(name, classes);
  }
  return classes;
}

/**
 * The parameters taking one value in a function that came from the Analysis ToolPak (`EOMONTH`,
 * `YEARFRAC`, the engineering and bond functions, …) or from one of them (`WORKDAY.INTL`, …): the
 * `RR` parameters of `iftab` 384–476. Such a parameter refuses a reference to more than one cell —
 * `EOMONTH(A1:A3,0)` is #VALUE! — while an array (`EOMONTH(+A1:A3,0)`) is applied element by
 * element. `CUMIPMT` takes a range there all the same (`TOOLPAK_RANGES_TAKEN`). `undefined` for
 * any other function.
 */
function toolPakValueParams(name: string): ((index: number) => boolean) | undefined {
  if (TOOLPAK_VALUE_PARAMS.has(name)) {
    return TOOLPAK_VALUE_PARAMS.get(name);
  }
  let params: ((index: number) => boolean) | undefined;
  const derived = TOOLPAK_DERIVED_VALUE_PARAMS.get(name);
  if (derived !== undefined) {
    params = index => index < derived;
  } else {
    const id = FUNCTION_ID_BY_NAME.get(name);
    if (id !== undefined && id >= 384 && id <= 476) {
      const classes = functionClasses(id);
      params = index => {
        const param = paramClassAt(classes, index);
        return !param.valueType && param.conversion === "repeat";
      };
    }
  }
  TOOLPAK_VALUE_PARAMS.set(name, params);
  return params;
}

/** The Analysis ToolPak functions whose parameters taking one value take a range too. */
const TOOLPAK_RANGES_TAKEN: ReadonlySet<string> = new Set(["CUMIPMT"]);

/** Per function name, `toolPakValueParams`. */
const TOOLPAK_VALUE_PARAMS = new Map<string, ((index: number) => boolean) | undefined>();

/** The functions derived from Analysis ToolPak ones, and how many leading parameters take one value. */
const TOOLPAK_DERIVED_VALUE_PARAMS: ReadonlyMap<string, number> = new Map([
  ["WORKDAY.INTL", 3],
  ["NETWORKDAYS.INTL", 3],
  ["ERF.PRECISE", 1],
  ["ERFC.PRECISE", 1]
]);

/** Whether `v` is a reference to more than one cell. */
function isMultiCellReference(v: RuntimeValue): boolean {
  return (
    v.kind === RVKind.Reference &&
    !v.singleCell &&
    (v.areas.length > 1 || v.areas.some(a => a.top !== a.bottom || a.left !== a.right))
  );
}

/**
 * Call a function, applying it element by element over an array handed to a parameter that takes one value.
 *
 * Which parameters those are is the operand-class table Excel's own token streams follow
 * (`@formula/syntax/function-table`): a value parameter (`V…`) that does not convert its argument to an array.
 * `LEN(B1:B5)`, `ABS(A1:A5)`, `ROUND(A1:A5,{0,1})` and `ISNUMBER(A1:A5)` give an array, one call per element, as Excel
 * computes them over arrays; `SUM`, `SUMPRODUCT`, `INDEX`'s array and `ROWS` take their arrays whole and are called
 * once. Only a function returning one value is applied this way — a function returning an array or a reference shapes
 * its own result. Arrays of different sizes are paired as Excel pairs them: a single row or column repeats along the
 * other dimension, and past the end of a shorter one the element is `#N/A`.
 *
 * Where Excel would intersect a range instead — an ordinary formula stored as one — the caller has already marked it
 * with `@`, so nothing reaches here as an array.
 */
function invokeElementwise(
  desc: FunctionDescriptor,
  name: string,
  args: RuntimeValue[],
  ctx: EvalContext
): RuntimeValue {
  let lifted: boolean[] | undefined;
  let height = 1;
  let width = 1;
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (arg.kind !== RVKind.Array || (arg.height === 1 && arg.width === 1)) {
      continue;
    }
    const classes = elementwiseClasses(name);
    if (classes === null) {
      break;
    }
    const param = paramClassAt(classes, i);
    const takesOneValue = param.valueType
      ? param.conversion === "repeat" || param.conversion === "value"
      : toolPakValueParams(name)?.(i) === true;
    if (!takesOneValue) {
      continue;
    }
    lifted ??= new Array<boolean>(args.length).fill(false);
    lifted[i] = true;
    height = Math.max(height, arg.height);
    width = Math.max(width, arg.width);
  }
  if (lifted === undefined) {
    return desc.invoke(args, ctx.functionContext);
  }
  // Elements that read the same arguments get the same answer, so the cells an array leaves out
  // are computed once — except by a volatile function, which is called for every element:
  // `RANDBETWEEN(+A1:A1000, 9)` draws a thousand numbers, not one.
  const operands = args.filter(
    (arg, i): arg is ArrayValue => lifted![i] && arg.kind === RVKind.Array
  );
  return combineCells(
    height,
    width,
    operands,
    (r, c) => {
      const callArgs = args.map((arg, i) =>
        lifted![i] && arg.kind === RVKind.Array ? elementAt(arg, r, c) : arg
      );
      return topLeft(desc.invoke(callArgs, ctx.functionContext));
    },
    undefined,
    undefined,
    elementwiseClasses(name)?.volatile === true
  );
}

function elementAt(arr: ArrayValue, r: number, c: number): ScalarValue {
  const row = arr.height === 1 ? 0 : r;
  const col = arr.width === 1 ? 0 : c;
  return row < arr.height && col < arr.width ? arrayCell(arr, row, col) : ERRORS.NA;
}

/** The most cells an operation computes one by one; more is `#CALC!`. */
const MAX_COMPUTED_CELLS = 10_000_000;

/**
 * The `height` × `width` array whose cell (r, c) is `cellAt(r, c)`, which reads `operands` there.
 * Only the cells where some operand holds a stored cell are computed one by one, the rest once:
 * `A:A = ""` computes the rows that hold data, `A:A * B1:K1` ten cells per such row and one row
 * for the million below. A shorter operand, read as `#N/A` past its end, and `everyCell` (a
 * function that may answer differently for the same arguments) have every cell computed.
 * `#CALC!` past `MAX_COMPUTED_CELLS` computed or `MAX_ARRAY_CELLS` in all.
 */
function combineCells(
  height: number,
  width: number,
  operands: readonly ArrayValue[],
  cellAt: (r: number, c: number) => ScalarValue,
  originRow?: number,
  originCol?: number,
  everyCell = false
): ArrayValue | ErrorValue {
  if (height * width > MAX_ARRAY_CELLS) {
    return ERRORS.CALC;
  }
  // The rows and columns over which some operand changes cell by cell: those of a stored cell
  // of an operand as tall (wide) as the result. One repeated down (across) the result does not
  // change from row to row (column to column).
  let blockRows = everyCell ? height : 0;
  let blockCols = everyCell ? width : 0;
  let aligned = true;
  for (const a of operands) {
    const tall = a.height === height;
    const wide = a.width === width;
    if ((!tall && a.height !== 1) || (!wide && a.width !== 1)) {
      // A shorter array, padded past its end: computed cell by cell.
      blockRows = height;
      blockCols = width;
      continue;
    }
    aligned &&= (tall && wide) || (a.height === 1 && a.width === 1);
    if (tall) {
      blockRows = Math.max(blockRows, a.fill === undefined ? height : a.rows.length);
    }
    if (wide) {
      blockCols = Math.max(blockCols, a.fill === undefined ? width : storedWidth(a));
    }
  }
  const full = blockRows === height && blockCols === width;
  // The block, then the corner past it (sparse) or each row's rest and the row below (dense).
  const computed = full
    ? height * width
    : aligned
      ? blockRows * blockCols + 1
      : (blockRows + (blockRows < height ? 1 : 0)) * (blockCols + (blockCols < width ? 1 : 0));
  if (computed > MAX_COMPUTED_CELLS) {
    return ERRORS.CALC;
  }
  if (full) {
    const rows = new Array<ScalarValue[]>(height);
    for (let r = 0; r < height; r++) {
      const row = new Array<ScalarValue>(width);
      for (let c = 0; c < width; c++) {
        row[c] = cellAt(r, c);
      }
      rows[r] = row;
    }
    return rvArrayRect(rows, height, width, originRow, originCol);
  }
  // A row of the result: its first `blockCols` cells one by one, the rest one value.
  const rowAt = (r: number, cols: number): ScalarValue[] => {
    const row = new Array<ScalarValue>(cols);
    for (let c = 0; c < Math.min(cols, blockCols); c++) {
      row[c] = cellAt(r, c);
    }
    if (blockCols < cols) {
      row.fill(cellAt(r, width - 1), blockCols);
    }
    return row;
  };
  if (aligned) {
    // Past the block every cell is one value, (height - 1, width - 1)'s: the array leaves it out.
    const rows: ScalarValue[][] = [];
    for (let r = 0; r < blockRows; r++) {
      rows.push(rowAt(r, blockCols));
    }
    return rvSparseArray(rows, height, width, cellAt(height - 1, width - 1), originRow, originCol);
  }
  const rows = new Array<ScalarValue[]>(height);
  for (let r = 0; r < blockRows; r++) {
    rows[r] = rowAt(r, width);
  }
  if (blockRows < height) {
    // Every row past the block is the same: one row, shared — an array's rows are read-only.
    const below = rowAt(height - 1, width);
    for (let r = blockRows; r < height; r++) {
      rows[r] = below;
    }
  }
  return rvArrayRect(rows, height, width, originRow, originCol);
}

function broadcastBinaryOp(op: string, left: RuntimeValue, right: RuntimeValue): RuntimeValue {
  const lArr = left.kind === RVKind.Array ? left : null;
  const rArr = right.kind === RVKind.Array ? right : null;

  const lRows = lArr ? lArr.height : 1;
  const lCols = lArr ? lArr.width : 1;
  const rRows = rArr ? rArr.height : 1;
  const rCols = rArr ? rArr.width : 1;

  const outRows = Math.max(lRows, rRows);
  const outCols = Math.max(lCols, rCols);

  // Arrays of different sizes are paired as Excel pairs them: a single row or column repeats along
  // the other dimension, and past the end of a shorter one the element is `#N/A`
  // (`{1,2,3}+{1,2}` is `{2,4,#N/A}`).
  // A side that is not an array is the same value at every (r, c): worked out once.
  const lScalar: ScalarValue | undefined = lArr ? undefined : topLeft(left);
  const rScalar: ScalarValue | undefined = rArr ? undefined : topLeft(right);
  const operands: ArrayValue[] = [];
  if (lArr) {
    operands.push(lArr);
  }
  if (rArr) {
    operands.push(rArr);
  }

  // Propagate origin metadata
  const originRow = lArr?.originRow ?? rArr?.originRow;
  const originCol = lArr?.originCol ?? rArr?.originCol;
  return combineCells(
    outRows,
    outCols,
    operands,
    (r, c) =>
      applyScalarBinaryOp(
        op,
        lArr ? elementAt(lArr, r, c) : (lScalar as ScalarValue),
        rArr ? elementAt(rArr, r, c) : (rScalar as ScalarValue)
      ),
    originRow,
    originCol
  );
}

// ============================================================================
// Unary Operations
// ============================================================================

function evaluateUnaryOp(
  op: string,
  operandExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (op === SPILL_OPERATOR) {
    return evaluateSpillRange(operandExpr, ctx, session);
  }

  const rawVal = evaluate(operandExpr, ctx, session);

  // @ implicit intersection
  if (op === "@") {
    const intersected = implicitIntersect(rawVal, ctx);
    return dereferenceValue(intersected, ctx, session);
  }

  const val = dereferenceValue(rawVal, ctx, session);

  if (val.kind === RVKind.Array) {
    return val.height * val.width > MAX_ARRAY_CELLS
      ? ERRORS.CALC
      : mapArray(val, cell => applyScalarUnary(op, cell), val.originRow, val.originCol);
  }

  return applyScalarUnary(op, topLeft(val));
}

/**
 * `A1#` / `ANCHORARRAY(A1)`: the range the dynamic array anchored at `A1` spills into. A cell that holds no
 * dynamic-array formula, or one whose spill is blocked, has no such range, and Excel answers `#REF!`. A dynamic-array
 * formula with a single-value result is its own one-cell range.
 */
function evaluateSpillRange(
  operandExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const ref = evaluate(operandExpr, ctx, session);
  if (ref.kind !== RVKind.Reference || ref.areas.length !== 1) {
    return ERRORS.REF;
  }
  const { sheet, top, left } = ref.areas[0]!;
  const ws = ctx.snapshot.worksheetsByName.get(sheetNameKey(sheet));
  if (!ws) {
    return ERRORS.REF;
  }
  // Evaluate the anchor first: its result is what says how far it spills.
  getCellValue(ws.name, top, left, ctx, session);
  const key = formulaCellKey(ws.name, top, left);
  const compiled = ctx.compiledFormulas.get(key);
  if (!compiled || !(compiled.instance.isDynamicArray || compiled.isDynamicArrayFunction)) {
    return ERRORS.REF;
  }
  const raw = session.resultCache.get(key)?.raw;
  if (raw === undefined || (raw.kind === RVKind.Error && raw.code === ERRORS.SPILL.code)) {
    return ERRORS.REF;
  }
  if (raw.kind !== RVKind.Array) {
    return rvRef(ws.name, top, left, top, left);
  }
  return rvRef(ws.name, top, left, top + raw.height - 1, left + raw.width - 1);
}

function applyScalarUnary(op: string, val: ScalarValue): ScalarValue {
  if (isError(val)) {
    return val;
  }
  const n = toNumberRV(val);
  if (isError(n)) {
    return n;
  }
  switch (op) {
    case "-":
      return rvNumber(-n.value);
    case "+":
      return n;
    default:
      return ERRORS.VALUE;
  }
}

// ============================================================================
// Percent
// ============================================================================

function evaluatePercent(
  operandExpr: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const val = dereferenceValue(evaluate(operandExpr, ctx, session), ctx, session);
  if (val.kind === RVKind.Array && val.height * val.width > MAX_ARRAY_CELLS) {
    return ERRORS.CALC;
  }
  if (val.kind === RVKind.Array) {
    return mapArray(val, cell => {
      if (isError(cell)) {
        return cell;
      }
      const n = toNumberRV(cell);
      if (isError(n)) {
        return n;
      }
      return rvNumber(n.value / 100);
    });
  }
  const scalar = topLeft(val);
  if (isError(scalar)) {
    return scalar;
  }
  const n = toNumberRV(scalar);
  if (isError(n)) {
    return n;
  }
  return rvNumber(n.value / 100);
}

// ============================================================================
// Function Call (Eager)
// ============================================================================

/**
 * The built-ins that may answer differently each time they are called with the same arguments
 * within one calculation: those that draw a random number or read the clock. `INDIRECT`, `OFFSET`,
 * `CELL` and `INFO` are volatile — recalculated every time — yet answer the same for the same
 * arguments while one calculation lasts.
 */
const UNREPEATABLE_FUNCTIONS: ReadonlySet<string> = new Set([
  "RAND",
  "RANDBETWEEN",
  "RANDARRAY",
  "NOW",
  "TODAY"
]);

/**
 * The functions that take a reference to more than one area — a 3-D reference (`SUM(Jan:Dec!B3)`)
 * or a union (`SUM((A1:A3, C1:C3))`): those Excel lists for 3-D references, with the legacy names
 * of its `STDEV.S` and `VAR.S` family. Each takes the cells, not their places. A host function
 * takes one as well, as an Excel add-in function gets a multi-area range.
 */
const MULTI_AREA_FUNCTIONS: ReadonlySet<string> = new Set([
  "AVERAGE",
  "AVERAGEA",
  "COUNT",
  "COUNTA",
  "HARMEAN",
  "KURT",
  "LARGE",
  "MAX",
  "MAXA",
  "MEDIAN",
  "MIN",
  "MINA",
  "PERCENTILE",
  "PERCENTILE.EXC",
  "PERCENTILE.INC",
  "PERCENTRANK",
  "PERCENTRANK.EXC",
  "PERCENTRANK.INC",
  "PRODUCT",
  "QUARTILE",
  "QUARTILE.EXC",
  "QUARTILE.INC",
  "RANK",
  "RANK.AVG",
  "RANK.EQ",
  "SKEW",
  "SMALL",
  "STDEV",
  "STDEV.P",
  "STDEV.S",
  "STDEVA",
  "STDEVP",
  "STDEVPA",
  "SUM",
  "TRIMMEAN",
  "VAR",
  "VAR.P",
  "VAR.S",
  "VARA",
  "VARP",
  "VARPA"
]);

function evaluateCall(expr: BoundCall, ctx: EvalContext, session: EvalSession): RuntimeValue {
  // Reference functions: ROW, COLUMN, ROWS, COLUMNS
  // (Accept _XLFN. prefixed names transparently.)
  const canonical = stripFunctionPrefix(expr.name);
  const host = ctx.userFunctions?.get(canonical);
  if (host ? !(host.repeatable ?? host.volatile !== true) : UNREPEATABLE_FUNCTIONS.has(canonical)) {
    session.unrepeatableCalls++;
  }
  const refResult = tryEvaluateRefFunction(canonical, expr.args, ctx);
  if (refResult !== undefined) {
    return refResult;
  }

  // Reference-producing functions like INDIRECT/OFFSET yield a
  // ReferenceValue at runtime. ROW/COLUMN/ROWS/COLUMNS need to inspect
  // the resulting reference's address rather than its dereferenced value,
  // so we evaluate the argument *without* dereferencing and extract the
  // geometry directly. Only the 1-arg reference-only forms go down this
  // path; scalar/array arguments still fall through to the eager fallback
  // below, which returns #VALUE! for ROW/COLUMN and the correct count for
  // ROWS/COLUMNS.
  if (expr.args.length === 1 && isSimpleRefFunction(canonical)) {
    const raw = evaluate(expr.args[0], ctx, session);
    if (raw.kind === RVKind.Reference && raw.areas.length > 0) {
      // ROW / COLUMN pick the top-left coordinate of the first area —
      // matches Excel's reference-position rule for multi-area refs.
      // ROWS / COLUMNS match the flattened shape that `dereferenceValue`
      // would produce: for a multi-area union we stack all areas
      // vertically, so ROWS sums every area's height and COLUMNS takes
      // the max width. This keeps `ROWS(union)` consistent with
      // `SUMPRODUCT(–(union=union))` / `SUM(union)` — all of which see
      // the stacked view — instead of silently dropping the tail areas.
      const areas = raw.areas;
      switch (canonical) {
        case "ROW":
          return rvNumber(areas[0].top);
        case "COLUMN":
          return rvNumber(areas[0].left);
        case "ROWS": {
          if (areas.length === 1) {
            return rvNumber(areas[0].bottom - areas[0].top + 1);
          }
          let total = 0;
          for (const a of areas) {
            total += a.bottom - a.top + 1;
          }
          return rvNumber(total);
        }
        case "COLUMNS": {
          if (areas.length === 1) {
            return rvNumber(areas[0].right - areas[0].left + 1);
          }
          let maxW = 0;
          for (const a of areas) {
            const w = a.right - a.left + 1;
            if (w > maxW) {
              maxW = w;
            }
          }
          return rvNumber(maxW);
        }
      }
    }
  }

  // ── Reference-aware functions (ISREF, CELL) ──
  // These inspect the argument's reference-ness rather than its dereferenced
  // value. Handled here so the raw BoundExpr / ReferenceValue is visible.
  if (canonical === "ISREF") {
    return evaluateISREF(expr.args, ctx, session);
  }
  if (canonical === "CELL") {
    return evaluateCELL(expr.args, ctx, session);
  }

  // ── INDEX of a reference returns a reference ──
  if (canonical === "INDEX" && host === undefined) {
    return evaluateINDEX(expr.args, ctx, session);
  }

  // ── AREAS reference-aware path ──
  // `AREAS((A1:B2, D4:E5))` should return 2, not 1. The standard
  // eager-dereference path flattens multi-area references into a single
  // stacked ArrayValue, losing the area count. Intercept here so we
  // see the raw ReferenceValue.
  if (canonical === "AREAS" && expr.args.length === 1) {
    const raw = evaluate(expr.args[0], ctx, session);
    if (isError(raw)) {
      return raw;
    }
    if (raw.kind === RVKind.Reference) {
      return rvNumber(raw.areas.length);
    }
    // AREAS expects a reference-producing argument. Non-references
    // (literals, scalars, arrays) are rejected with #VALUE! in Excel,
    // not silently coerced to `1`. Previously we returned 1 which hid
    // caller bugs like `AREAS(42)` that should surface as errors.
    return ERRORS.VALUE;
  }

  // ── Criteria functions and LOOKUP read their ranges as references ──
  // To stretch an argument from its first cell, and to count the empty cells of a whole column
  // without reading them. A user function of the same name takes precedence, as for every call.
  if (host === undefined) {
    if (CRITERIA_RANGE_ARGUMENTS.has(canonical)) {
      return evaluateCriteriaCall(canonical, expr.args, ctx, session);
    }
    if (canonical === "LOOKUP" && expr.args.length === 3) {
      return evaluateLOOKUP(expr.args, ctx, session);
    }
  }

  // Evaluate all arguments eagerly and dereference references — but an Analysis ToolPak
  // function refuses a range where it takes one value (`toolPakValueParams`).
  const raw = expr.args.map(arg => evaluate(arg, ctx, session));
  const toolPak =
    host !== undefined || TOOLPAK_RANGES_TAKEN.has(canonical)
      ? undefined
      : toolPakValueParams(canonical);
  if (toolPak && raw.some((v, i) => toolPak(i) && isMultiCellReference(v))) {
    return ERRORS.VALUE;
  }
  const multiArea = host !== undefined || MULTI_AREA_FUNCTIONS.has(canonical);
  const args: RuntimeValue[] = raw.map(v => dereferenceValue(v, ctx, session, multiArea));

  // Look up function via the canonical (prefix-stripped) name computed
  // above. Previously we passed `expr.name`, forcing `lookupFunction`
  // to re-strip the prefix on every call; reusing `canonical` skips
  // that redundant check.
  //
  // User-registered functions take precedence over the built-in
  // registry — this lets callers shadow a built-in (e.g. replace
  // `IRR` with a domain-specific variant) or register entirely new
  // names (`MYFN`). The resulting descriptor still goes through the
  // same arity check.
  if (host) {
    // Validate arity first — same rule as built-ins.
    if (args.length < host.minArity || args.length > host.maxArity) {
      return ERRORS.VALUE;
    }
    // User-supplied code can throw; catch at the boundary so a buggy
    // custom function surfaces as `#VALUE!` rather than tearing down
    // the whole calculation pass. Any RuntimeValue return (including
    // error values the user constructed intentionally) passes through.
    // A host function reads an array's `rows` as all of it, so it gets every cell stored — in
    // rows of its own: the array may be one the session keeps for its next read of the range.
    if (args.some(arg => arg.kind === RVKind.Array && tooLargeToExpand(arg))) {
      return ERRORS.CALC;
    }
    try {
      return host.invoke(
        args.map(arg => (arg.kind === RVKind.Array ? hostArray(arg) : arg)),
        ctx.functionContext
      );
    } catch {
      return ERRORS.VALUE;
    }
  }
  const desc = lookupFunction(canonical);
  if (desc) {
    // Validate arity — produce #VALUE! for wrong argument count
    if (args.length < desc.minArity || args.length > desc.maxArity) {
      return ERRORS.VALUE;
    }
    // Context-aware overrides for functions that need evaluator state
    switch (canonical) {
      case "SHEET": {
        // SHEET() → current sheet number; SHEET(ref) → sheet number of ref
        if (args.length === 0) {
          const idx = ctx.snapshot.worksheets.findIndex(
            ws => sheetNameKey(ws.name) === sheetNameKey(ctx.currentSheet)
          );
          return rvNumber(idx >= 0 ? idx + 1 : 1);
        }
        return desc.invoke(args, ctx.functionContext);
      }
      case "SHEETS": {
        // SHEETS() → total sheet count
        if (args.length === 0) {
          return rvNumber(ctx.snapshot.worksheets.length);
        }
        return desc.invoke(args, ctx.functionContext);
      }
      case "ISFORMULA":
        return evaluateISFORMULA(expr.args, ctx, session);
      case "FORMULATEXT":
        return evaluateFORMULATEXT(expr.args, ctx, session);
      default:
        return invokeElementwise(desc, canonical, args, ctx);
    }
  }

  // Check if name resolves to a lambda (defined name or local binding)
  const lambda = resolveLambdaName(expr.name, args, ctx, session);
  if (lambda !== undefined) {
    return lambda;
  }

  return ERRORS.NAME;
}

/** `arr` as a host function receives it: every cell stored, in rows and masks of its own. */
function hostArray(arr: ArrayValue): ArrayValue {
  const dense = denseArray(arr);
  return {
    ...dense,
    rows: dense.rows.map(row => row.slice()),
    ...(dense.subtotalMask ? { subtotalMask: dense.subtotalMask.map(row => row.slice()) } : {}),
    ...(dense.hiddenRowMask ? { hiddenRowMask: dense.hiddenRowMask.slice() } : {})
  };
}

/** A built-in, called with values, after the arity check every call gets. */
function invokeBuiltin(name: string, args: RuntimeValue[], ctx: EvalContext): RuntimeValue {
  const desc = lookupFunction(name);
  if (!desc) {
    return ERRORS.NAME;
  }
  if (args.length < desc.minArity || args.length > desc.maxArity) {
    return ERRORS.VALUE;
  }
  return desc.invoke(args, ctx.functionContext);
}

/** Which arguments of each criteria function are ranges (the rest are criteria). */
const CRITERIA_RANGE_ARGUMENTS: ReadonlyMap<string, (count: number) => number[]> = new Map([
  ["COUNTBLANK", () => [0]],
  ["COUNTIF", () => [0]],
  ["SUMIF", (n: number) => (n > 2 ? [0, 2] : [0])],
  ["AVERAGEIF", (n: number) => (n > 2 ? [0, 2] : [0])],
  ["COUNTIFS", (n: number) => everyOther(0, n)],
  ["SUMIFS", (n: number) => [0, ...everyOther(1, n)]],
  ["AVERAGEIFS", (n: number) => [0, ...everyOther(1, n)]],
  ["MAXIFS", (n: number) => [0, ...everyOther(1, n)]],
  ["MINIFS", (n: number) => [0, ...everyOther(1, n)]]
]);

/** The functions whose result is a count, to which every empty cell adds the same amount. */
const COUNTING_FUNCTIONS: ReadonlySet<string> = new Set(["COUNTBLANK", "COUNTIF", "COUNTIFS"]);

function everyOther(from: number, count: number): number[] {
  const out: number[] = [];
  for (let i = from; i < count; i += 2) {
    out.push(i);
  }
  return out;
}

/**
 * A criteria function. Its ranges pair up cell by cell, so it reads them as references:
 *
 * - `SUMIF` / `AVERAGEIF` stretch the sum range from its first cell to the criteria range's
 *   size and shape (`@formula/compile/stretched-range`), cut at the sheet's edge. A union there
 *   is #VALUE!; a sum range given as values must already be that size.
 * - The -IFS functions need every range the same size and shape, otherwise #VALUE!.
 * - Only the part of the ranges that holds data on any of their sheets is read — a whole column
 *   is a million cells, nearly all empty. The empty cells left out are the same in every range,
 *   so a count adds what one empty cell would count for each of them: `COUNTIF(A:A, "")` counts
 *   the rows below the data, as Excel does. Sums, averages and extremes ignore empty cells.
 *
 * A range that is not a single-area reference (an array, a union) is read as its values.
 */
function evaluateCriteriaCall(
  name: string,
  exprs: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const raw = exprs.map(e => evaluate(e, ctx, session));
  const rangeIndexes = CRITERIA_RANGE_ARGUMENTS.get(name)!(raw.length);
  const stretched = (name === "SUMIF" || name === "AVERAGEIF") && raw.length > 2 ? 2 : -1;
  if (stretched >= 0) {
    const sum = raw[stretched];
    const range = raw[0];
    if (
      sum.kind === RVKind.Reference &&
      (sum.areas.length !== 1 || (range.kind === RVKind.Reference && range.areas.length !== 1))
    ) {
      return ERRORS.VALUE;
    }
  }
  const areas: RefArea[] = [];
  for (const i of rangeIndexes) {
    const v = raw[i];
    if (v.kind !== RVKind.Reference || v.areas.length !== 1) {
      break;
    }
    areas.push(v.areas[0]);
  }
  if (areas.length !== rangeIndexes.length) {
    // Not every range is a reference: read them all as values, stretching only a reference sum
    // range, to the criteria range's shape.
    const args = raw.map((v, i) => {
      if (i === stretched && v.kind === RVKind.Reference) {
        const range = asShape(dereferenceValue(raw[0], ctx, session));
        const start = v.areas[0];
        return readWindow(
          stretchArea(start.sheet, start.top, start.left, range.height, range.width),
          range.height,
          range.width,
          ctx,
          session
        );
      }
      return dereferenceValue(v, ctx, session);
    });
    return invokeBuiltin(name, args, ctx);
  }
  const height = areas[0].bottom - areas[0].top + 1;
  const width = areas[0].right - areas[0].left + 1;
  if (stretched >= 0) {
    const start = areas[1];
    areas[1] = stretchArea(start.sheet, start.top, start.left, height, width);
  } else if (areas.some(a => a.bottom - a.top + 1 !== height || a.right - a.left + 1 !== width)) {
    return ERRORS.VALUE;
  }
  // The window holding every range's data, from their first cells.
  let rows = 0;
  let cols = 0;
  for (const a of areas) {
    const used = usedExtent(a.sheet, ctx, session);
    rows = Math.max(rows, Math.min(height, used.rows - a.top + 1));
    cols = Math.max(cols, Math.min(width, used.cols - a.left + 1));
  }
  if (rows <= 0 || cols <= 0) {
    rows = 0;
    cols = 0;
  }
  const args = raw.map((v, i) =>
    rangeIndexes.includes(i) ? v : dereferenceValue(v, ctx, session)
  );
  rangeIndexes.forEach((argIndex, k) => {
    args[argIndex] = readWindow(areas[k], rows, cols, ctx, session);
  });
  const result = invokeBuiltin(name, args, ctx);
  const unread = height * width - rows * cols;
  if (unread === 0 || !COUNTING_FUNCTIONS.has(name) || result.kind !== RVKind.Number) {
    return result;
  }
  const blank = rvArray([[BLANK]]);
  for (const argIndex of rangeIndexes) {
    args[argIndex] = blank;
  }
  const perCell = invokeBuiltin(name, args, ctx);
  return perCell.kind === RVKind.Number ? rvNumber(result.value + unread * perCell.value) : result;
}

/**
 * `LOOKUP(lookup_value, lookup_vector, result_vector)` with a reference `result_vector`: read
 * from its first cell for as many cells as the lookup has (`lookupResultShape`), cut at the
 * sheet's edge — Excel's reading of a shorter one. The lookup itself is read as values.
 */
function evaluateLOOKUP(
  exprs: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const value = dereferenceValue(evaluate(exprs[0], ctx, session), ctx, session);
  const lookup = dereferenceValue(evaluate(exprs[1], ctx, session), ctx, session);
  const resultRaw = evaluate(exprs[2], ctx, session);
  let result: RuntimeValue;
  if (resultRaw.kind === RVKind.Reference && resultRaw.areas.length === 1 && !isError(lookup)) {
    const vector = asShape(lookup);
    const length = vector.height === 1 ? vector.width : vector.height;
    const start = resultRaw.areas[0];
    const shape = lookupResultShape(
      start.bottom - start.top + 1,
      start.right - start.left + 1,
      length
    );
    result = shape
      ? readWindow(
          stretchArea(start.sheet, start.top, start.left, shape.height, shape.width),
          shape.height,
          shape.width,
          ctx,
          session
        )
      : ERRORS.NA;
  } else {
    result = dereferenceValue(resultRaw, ctx, session);
  }
  return invokeBuiltin("LOOKUP", [value, lookup, result], ctx);
}

/** A value's shape as an argument array: an array's own, 1×1 for anything else. */
function asShape(v: RuntimeValue): { height: number; width: number } {
  return v.kind === RVKind.Array ? v : { height: 1, width: 1 };
}

/**
 * The first `rows` × `cols` cells from `area`'s top-left cell, as values. Cells `area` does not
 * have — it was cut at the sheet's edge — are blank.
 */
function readWindow(
  area: RefArea,
  rows: number,
  cols: number,
  ctx: EvalContext,
  session: EvalSession
): ArrayValue {
  if (rows <= 0 || cols <= 0) {
    return rvArray([]);
  }
  const bottom = Math.min(area.top + rows - 1, area.bottom);
  const right = Math.min(area.left + cols - 1, area.right);
  const read = buildRangeArray(ctx, session, area.sheet, area.top, area.left, bottom, right);
  if (read.height === rows && read.width === cols) {
    return read;
  }
  // Past the sheet's edge, like past its data, every cell is blank.
  return rvSparseArray(read.rows, rows, cols, BLANK);
}

// ============================================================================
// Special Form Call (Lazy)
// ============================================================================

function evaluateSpecialCall(
  expr: BoundSpecialCall,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  switch (expr.name) {
    case "IF":
      return evaluateIF(expr.args, ctx, session);
    case "IFERROR":
      return evaluateIFERROR(expr.args, ctx, session);
    case "IFNA":
      return evaluateIFNA(expr.args, ctx, session);
    case "IFS":
      return evaluateIFS(expr.args, ctx, session);
    case "SWITCH":
      return evaluateSWITCH(expr.args, ctx, session);
    case "CHOOSE":
      return evaluateCHOOSE(expr.args, ctx, session);
    case "LET":
      return evaluateLET(expr.args, ctx, session);
    case "LAMBDA":
      return evaluateLAMBDA(expr.args, ctx);
    case "INDIRECT":
      return evaluateINDIRECT(expr.args, ctx, session);
    case "OFFSET":
      return evaluateOFFSET(expr.args, ctx, session);
    case "MAP":
    case "REDUCE":
    case "SCAN":
    case "MAKEARRAY":
    case "BYROW":
    case "BYCOL":
      return evaluateHigherOrder(expr.name, expr.args, ctx, session);
    default:
      return ERRORS.VALUE;
  }
}

// ============================================================================
// Special Forms Implementation
// ============================================================================

function evaluateIF(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  const condRaw = evalDeref(args[0], ctx, session);

  // Array condition: element-wise IF. Excel's dynamic-array mode makes
  // `IF({TRUE,FALSE,TRUE}, "Y", "N")` return `{"Y","N","Y"}`. The branches
  // are evaluated eagerly — Excel does this too because array broadcasting
  // requires both shapes to be known — and each cell in the output picks
  // from the corresponding cell of the chosen branch. The result is as large
  // as the largest of the three, as for any function applied element by
  // element: a single row or column repeats along the other dimension
  // (`IF(A1:A3>0, B1:C1, 0)` is three rows by two columns), and past the end
  // of a shorter array the element is `#N/A`.
  if (condRaw.kind === RVKind.Array) {
    const trueVal = evalDeref(args[1], ctx, session);
    const falseVal =
      args.length > 2 ? evalDeref(args[2], ctx, session) : (rvBoolean(false) as RuntimeValue);
    const operands = [condRaw];
    let height = condRaw.height;
    let width = condRaw.width;
    for (const branch of [trueVal, falseVal]) {
      if (branch.kind === RVKind.Array) {
        operands.push(branch);
        height = Math.max(height, branch.height);
        width = Math.max(width, branch.width);
      }
    }
    return combineCells(height, width, operands, (r, c) => {
      const cell = elementAt(condRaw, r, c);
      if (cell.kind === RVKind.Error) {
        return cell;
      }
      const b = toBooleanRV(cell);
      if (b.kind === RVKind.Error) {
        return b;
      }
      const branch = b.value ? trueVal : falseVal;
      return branch.kind === RVKind.Array ? elementAt(branch, r, c) : topLeft(branch);
    });
  }

  const cond = topLeft(condRaw);
  if (isError(cond)) {
    return cond;
  }
  const bool = toBooleanRV(cond);
  if (isError(bool)) {
    return bool;
  }
  if (bool.value) {
    return evaluate(args[1], ctx, session);
  }
  return args.length > 2 ? evaluate(args[2], ctx, session) : rvBoolean(false);
}

/**
 * Shared array-aware error replacement used by IFERROR and IFNA. Scans `val`
 * for cells matching `isMatch`; if any are found, replaces each with the
 * top-left scalar of `replacement` (lazily evaluated). Scalar inputs follow
 * the same match-or-pass-through logic.
 */
function replaceErrorsIn(
  val: RuntimeValue,
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession,
  isMatch: (err: ErrorValue) => boolean
): RuntimeValue {
  if (val.kind === RVKind.Array) {
    const matches = (cell: ScalarValue) => cell.kind === RVKind.Error && isMatch(cell);
    if (!(val.fill && matches(val.fill)) && !val.rows.some(row => row.some(matches))) {
      return val;
    }
    const replaceScalar = topLeft(evalDeref(args[1], ctx, session));
    return mapArray(val, cell => (matches(cell) ? replaceScalar : cell));
  }
  return isError(val) && isMatch(val) ? evalDeref(args[1], ctx, session) : val;
}

function evaluateIFERROR(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  const val = evalDeref(args[0], ctx, session);
  return replaceErrorsIn(val, args, ctx, session, () => true);
}

function evaluateIFNA(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  const val = evalDeref(args[0], ctx, session);
  return replaceErrorsIn(val, args, ctx, session, err => err.code === "#N/A");
}

function evaluateIFS(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  // Excel requires IFS args to come in test/value pairs. Odd-length
  // arg lists imply a trailing test with no value and are #N/A.
  if (args.length % 2 !== 0) {
    return ERRORS.NA;
  }
  for (let i = 0; i < args.length - 1; i += 2) {
    const cond = topLeft(evalDeref(args[i], ctx, session));
    if (isError(cond)) {
      return cond;
    }
    const bool = toBooleanRV(cond);
    if (isError(bool)) {
      return bool;
    }
    if (bool.value) {
      return evaluate(args[i + 1], ctx, session);
    }
  }
  return ERRORS.NA;
}

function evaluateSWITCH(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3) {
    return ERRORS.VALUE;
  }
  const expr = topLeft(evalDeref(args[0], ctx, session));
  if (isError(expr)) {
    return expr;
  }
  for (let i = 1; i < args.length - 1; i += 2) {
    const caseVal = topLeft(evalDeref(args[i], ctx, session));
    if (scalarEquals(expr, caseVal)) {
      return evaluate(args[i + 1], ctx, session);
    }
  }
  if (args.length % 2 === 0) {
    return evaluate(args[args.length - 1], ctx, session);
  }
  return ERRORS.NA;
}

function evaluateCHOOSE(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  const idxVal = topLeft(evalDeref(args[0], ctx, session));
  if (isError(idxVal)) {
    return idxVal;
  }
  const num = toNumberRV(idxVal);
  if (isError(num)) {
    return num;
  }
  const idx = Math.floor(num.value);
  if (idx < 1 || idx >= args.length) {
    return ERRORS.VALUE;
  }
  return evaluate(args[idx], ctx, session);
}

function evaluateLET(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3 || args.length % 2 !== 1) {
    return ERRORS.VALUE;
  }
  const prevBindings = ctx.localBindings;
  const newBindings = new Map<string, RuntimeValue>(prevBindings);

  try {
    const pairCount = (args.length - 1) / 2;
    for (let i = 0; i < pairCount; i++) {
      const nameExpr = args[i * 2];
      const valueExpr = args[i * 2 + 1];
      if (nameExpr.kind !== BoundExprKind.NameExpr) {
        return ERRORS.VALUE;
      }
      ctx.localBindings = newBindings;
      const val = evaluate(valueExpr, ctx, session);
      newBindings.set(nameExprLocalKey(nameExpr), val);
    }

    ctx.localBindings = newBindings;
    return evaluate(args[args.length - 1], ctx, session);
  } finally {
    ctx.localBindings = prevBindings;
  }
}

function evaluateLAMBDA(args: readonly BoundExpr[], ctx: EvalContext): RuntimeValue {
  if (args.length < 1) {
    return ERRORS.VALUE;
  }
  const paramExprs = args.slice(0, -1);
  const bodyExpr = args[args.length - 1];
  const params: string[] = [];
  for (const p of paramExprs) {
    if (p.kind !== BoundExprKind.NameExpr) {
      return ERRORS.VALUE;
    }
    params.push(nameExprLocalKey(p));
  }
  return rvLambda(params, bodyExpr, ctx.localBindings ? new Map(ctx.localBindings) : undefined);
}

function evaluateINDIRECT(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 1) {
    return ERRORS.VALUE;
  }
  const refArg = evalDeref(args[0], ctx, session);
  const refText = toStringRV(topLeft(refArg));
  if (!refText) {
    return ERRORS.REF;
  }

  let a1 = true;
  if (args.length >= 2) {
    const a1Val = topLeft(evalDeref(args[1], ctx, session));
    a1 =
      !(a1Val.kind === RVKind.Boolean && !a1Val.value) &&
      !(a1Val.kind === RVKind.Number && a1Val.value === 0);
  }

  if (!a1) {
    // R1C1 — delegate to runtime R1C1 parser
    return resolveR1C1(refText, ctx, session);
  }

  // A1 style — parse and bind at runtime
  try {
    // Use NUL (U+0000) as the separator so sheet names containing `__`
    // can't collide with distinct INDIRECT call sites. Neither formula
    // text nor an Excel sheet name is allowed to contain `\0`, so the
    // key is unambiguous. (R6-P1-12)
    const cacheKey = `${ctx.currentSheet}\u0000${refText}`;
    let bound = session.indirectAstCache.get(cacheKey);
    if (bound) {
      // LRU touch: delete-then-set moves the hit entry to the Map's
      // insertion-order tail so the oldest entry is always `keys().next()`.
      session.indirectAstCache.delete(cacheKey);
      session.indirectAstCache.set(cacheKey, bound);
    } else {
      const tokens = tokenize(refText);
      const ast = parse(tokens);
      const bindCtx: BindingContext = { snapshot: ctx.snapshot, currentSheet: ctx.currentSheet };
      bound = bind(ast, bindCtx);
      // Bound the cache so an adversarial formula that generates a fresh
      // INDIRECT string every call can't grow session memory unbounded.
      // The cap matches `astCache` in calculate-formulas-impl.ts. (R6
      // architectural note #6)
      if (session.indirectAstCache.size >= 10_000) {
        const oldestKey = session.indirectAstCache.keys().next().value;
        if (oldestKey !== undefined) {
          session.indirectAstCache.delete(oldestKey);
        }
      }
      session.indirectAstCache.set(cacheKey, bound);
    }
    return evaluate(bound, ctx, session);
  } catch {
    return ERRORS.REF;
  }
}

function evaluateOFFSET(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3) {
    return ERRORS.VALUE;
  }
  const refExpr = args[0];
  let baseRow: number;
  let baseCol: number;
  let baseSheet: string;
  // Remember the base reference's shape — Excel's OFFSET uses it as the
  // default height/width when those optional arguments are omitted.
  let baseHeight: number;
  let baseWidth: number;

  if (refExpr.kind === BoundExprKind.CellRef) {
    baseRow = refExpr.row;
    baseCol = refExpr.col;
    baseSheet = refExpr.sheet;
    baseHeight = 1;
    baseWidth = 1;
  } else if (refExpr.kind === BoundExprKind.AreaRef) {
    baseRow = refExpr.top;
    baseCol = refExpr.left;
    baseSheet = refExpr.sheet;
    baseHeight = refExpr.bottom - refExpr.top + 1;
    baseWidth = refExpr.right - refExpr.left + 1;
  } else {
    // Evaluate — the base might be produced at runtime (INDIRECT, a
    // chained OFFSET, a defined name that bound to a reference, etc.).
    // Only accept single-area references; multi-area refs (3D / union)
    // are rejected by Excel too.
    const evaluated = evaluate(refExpr, ctx, session);
    if (isError(evaluated)) {
      return evaluated;
    }
    if (evaluated.kind !== RVKind.Reference || evaluated.areas.length !== 1) {
      return ERRORS.VALUE;
    }
    const area = evaluated.areas[0];
    baseRow = area.top;
    baseCol = area.left;
    baseSheet = area.sheet;
    baseHeight = area.bottom - area.top + 1;
    baseWidth = area.right - area.left + 1;
  }

  const rowsVal = topLeft(evalDeref(args[1], ctx, session));
  const rowsNum = toNumberRV(rowsVal);
  if (isError(rowsNum)) {
    return rowsNum;
  }
  const colsVal = topLeft(evalDeref(args[2], ctx, session));
  const colsNum = toNumberRV(colsVal);
  if (isError(colsNum)) {
    return colsNum;
  }

  // Excel truncates fractional rows/cols toward zero (not floor). Without
  // the `Math.trunc`, `OFFSET(A5, -0.7, 0)` would resolve to row 4.3 and
  // then fail the Map lookup silently, returning BLANK instead of A5.
  const newRow = baseRow + Math.trunc(rowsNum.value);
  const newCol = baseCol + Math.trunc(colsNum.value);
  if (newRow < 1 || newCol < 1 || newRow > 1048576 || newCol > 16384) {
    return ERRORS.REF;
  }

  // Default height / width come from the base reference itself. OFFSET
  // only shrinks/expands when the caller passes an explicit non-missing
  // fourth/fifth argument. A `MissingNode` (compile-time "omitted
  // argument") binds to a `null`-valued literal; we treat that the same
  // as "no argument provided" so `OFFSET(A1:C3, 0, 0, , )` keeps the
  // 3-row × 3-col span instead of collapsing to #REF! with `height = 0`.
  const isOmitted = (a: BoundExpr): boolean =>
    a.kind === BoundExprKind.Literal && a.value === null && a.errorCode === undefined;

  let height = baseHeight;
  let width = baseWidth;
  if (args.length > 3 && !isOmitted(args[3])) {
    const h = toNumberRV(topLeft(evalDeref(args[3], ctx, session)));
    if (isError(h)) {
      return h;
    }
    height = Math.trunc(h.value);
    if (height === 0) {
      return ERRORS.REF;
    }
  }
  if (args.length > 4 && !isOmitted(args[4])) {
    const w = toNumberRV(topLeft(evalDeref(args[4], ctx, session)));
    if (isError(w)) {
      return w;
    }
    width = Math.trunc(w.value);
    if (width === 0) {
      return ERRORS.REF;
    }
  }

  // Resolve range coordinates — negative height/width extend upward/leftward
  let top = newRow;
  let bottom = newRow + height - 1;
  if (height < 0) {
    top = newRow + height + 1;
    bottom = newRow;
  }
  let left = newCol;
  let right = newCol + width - 1;
  if (width < 0) {
    left = newCol + width + 1;
    right = newCol;
  }

  if (top < 1 || left < 1 || bottom > 1048576 || right > 16384) {
    return ERRORS.REF;
  }

  // OFFSET returns a reference, as in Excel, so reference-aware callers (ROW, ISREF, CELL,
  // AREAS, a chained OFFSET, a SUMIF sum range) see where it points; everything else
  // dereferences it like any other reference.
  if (top === bottom && left === right) {
    return rvCellRef(baseSheet, top, left);
  }

  return rvRef(baseSheet, top, left, bottom, right);
}

// ============================================================================
// Higher-Order Functions
// ============================================================================

function evaluateHigherOrder(
  name: string,
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  switch (name) {
    case "MAP":
      return evaluateMAP(args, ctx, session);
    case "REDUCE":
      return evaluateREDUCE(args, ctx, session);
    case "SCAN":
      return evaluateSCAN(args, ctx, session);
    case "MAKEARRAY":
      return evaluateMAKEARRAY(args, ctx, session);
    case "BYROW":
      return evaluateByLine(args, true, ctx, session);
    case "BYCOL":
      return evaluateByLine(args, false, ctx, session);
    default:
      return ERRORS.VALUE;
  }
}

/**
 * `LAMBDA(n,n*2)(3)`: call whatever the callee evaluates to. Arguments are dereferenced exactly as for a call through a
 * `LET`-bound name, so the two spellings of one call agree.
 */
function evaluateInvoke(
  calleeExpr: BoundExpr,
  argExprs: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const callee = evaluate(calleeExpr, ctx, session);
  if (isError(callee)) {
    return callee;
  }
  if (!isLambda(callee)) {
    return ERRORS.VALUE;
  }
  const args = argExprs.map(arg => dereferenceValue(evaluate(arg, ctx, session), ctx, session));
  return invokeLambda(callee, args, ctx, session);
}

function invokeLambda(
  lambda: LambdaValue,
  lambdaArgs: RuntimeValue[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (lambdaArgs.length !== lambda.params.length) {
    return ERRORS.VALUE;
  }
  if (session.lambdaDepth >= 256) {
    return ERRORS.NUM;
  }
  session.lambdaDepth++;
  try {
    const prevBindings = ctx.localBindings;
    const newBindings = new Map<string, RuntimeValue>(lambda.closureBindings);
    for (let i = 0; i < lambda.params.length; i++) {
      newBindings.set(lambda.params[i], lambdaArgs[i]);
    }
    ctx.localBindings = newBindings;
    try {
      return dereferenceValue(evaluate(lambda.body, ctx, session), ctx, session);
    } finally {
      ctx.localBindings = prevBindings;
    }
  } finally {
    session.lambdaDepth--;
  }
}

/**
 * `invokeLambda`, and whether the call answers the same when made again with the same arguments:
 * whether it reached no function that may answer differently (`EvalSession.unrepeatableCalls`).
 * Which functions a lambda reaches can depend on its arguments, so the answer is for these.
 */
function invokeLambdaRepeatably(
  lambda: LambdaValue,
  lambdaArgs: RuntimeValue[],
  ctx: EvalContext,
  session: EvalSession
): { readonly value: RuntimeValue; readonly repeatable: boolean } {
  const before = session.unrepeatableCalls;
  const value = invokeLambda(lambda, lambdaArgs, ctx, session);
  return { value, repeatable: session.unrepeatableCalls === before };
}

/**
 * The element a LAMBDA helper makes of what its lambda returned: that value, or `undefined` for
 * an array of more than one — Excel has no arrays of arrays, so the helper's whole result is then
 * `#CALC!` ("Nested arrays aren't supported").
 */
function lambdaElement(value: RuntimeValue): ScalarValue | undefined {
  if (value.kind === RVKind.Array) {
    return value.height * value.width === 1 ? arrayCell(value, 0, 0) : undefined;
  }
  return topLeft(value);
}

/** `lambda` called with `lambdaArgs`, as an element of a LAMBDA helper's result (`lambdaElement`). */
function callForElement(
  lambda: LambdaValue,
  lambdaArgs: RuntimeValue[],
  ctx: EvalContext,
  session: EvalSession
): ScalarValue | undefined {
  return lambdaElement(invokeLambda(lambda, lambdaArgs, ctx, session));
}

/**
 * What a BYROW / BYCOL lambda answers for each of `count` rows (columns), in Excel's order: the
 * first `stored` are `itemAt(i)`, the rest all `fillItem()`. If the first call over the fill
 * answers the same when made again, that answer is the rest's (`rest`, and `values` stops before
 * them); otherwise each is called. `undefined` when an answer is more than one value.
 */
function callPerItem(
  lambda: LambdaValue,
  count: number,
  stored: number,
  itemAt: (i: number) => RuntimeValue,
  fillItem: () => RuntimeValue,
  ctx: EvalContext,
  session: EvalSession
): { readonly values: ScalarValue[]; readonly rest?: ScalarValue } | undefined {
  const values: ScalarValue[] = [];
  for (let i = 0; i < stored; i++) {
    const value = callForElement(lambda, [itemAt(i)], ctx, session);
    if (value === undefined) {
      return undefined;
    }
    values.push(value);
  }
  if (stored < count) {
    const item = fillItem();
    const first = invokeLambdaRepeatably(lambda, [item], ctx, session);
    const value = lambdaElement(first.value);
    if (value === undefined) {
      return undefined;
    }
    if (first.repeatable) {
      return { values, rest: value };
    }
    values.push(value);
    for (let i = stored + 1; i < count; i++) {
      const next = callForElement(lambda, [item], ctx, session);
      if (next === undefined) {
        return undefined;
      }
      values.push(next);
    }
  }
  return { values };
}

/**
 * REDUCE's and SCAN's steps: `acc` folded with each cell of `arr` in reading order, `onStep`
 * given each accumulator and how many steps it stands for. In a run of one value, a step that
 * leaves a single value as it was, without calling anything that may answer differently, would
 * do so again: it stands for the rest of the run (`REDUCE(0, A:A, LAMBDA(a, v, a + v))` stops at
 * the first empty row past the data). `undefined` when `onStep` returns `false`, or past
 * `MAX_COMPUTED_CELLS` calls.
 */
function foldCells(
  lambda: LambdaValue,
  acc: RuntimeValue,
  arr: ArrayValue,
  ctx: EvalContext,
  session: EvalSession,
  onStep: (acc: RuntimeValue, steps: number) => boolean
): RuntimeValue | undefined {
  let calls = 0;
  let failed = false;
  forEachCellRun([arr], (cells, count) => {
    const cell = cells[0];
    for (let i = 0; i < count; i++) {
      if (++calls > MAX_COMPUTED_CELLS) {
        failed = true;
        return false;
      }
      const before = session.unrepeatableCalls;
      const next = invokeLambda(lambda, [acc, cell], ctx, session);
      const settled =
        i < count - 1 &&
        session.unrepeatableCalls === before &&
        isScalar(acc) &&
        isScalar(next) &&
        sameScalar(acc, next);
      acc = next;
      if (!onStep(acc, settled ? count - i : 1)) {
        failed = true;
        return false;
      }
      if (settled) {
        break;
      }
    }
    return true;
  });
  return failed ? undefined : acc;
}

function evaluateMAP(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  // Excel's MAP accepts N source arrays + 1 lambda; the lambda must take
  // exactly N parameters. Previously this implementation only read the
  // first array and ignored args[1..N-1], so `MAP(A1:A3, B1:B3,
  // LAMBDA(a,b, a+b))` silently behaved as `MAP(A1:A3, LAMBDA(a, a))`.
  const lambdaVal = evalDeref(args[args.length - 1], ctx, session);
  if (!isLambda(lambdaVal)) {
    return ERRORS.VALUE;
  }
  const arrayArgs: RuntimeValue[] = [];
  for (let i = 0; i < args.length - 1; i++) {
    arrayArgs.push(evalDeref(args[i], ctx, session));
  }
  if (lambdaVal.params.length !== arrayArgs.length) {
    return ERRORS.VALUE;
  }
  // Determine shape — all arrays must agree. Scalar args broadcast to
  // the majority shape. If every arg is a scalar, invoke the lambda
  // once with them all.
  let height = 1;
  let width = 1;
  for (const a of arrayArgs) {
    if (a.kind === RVKind.Array) {
      height = Math.max(height, a.height);
      width = Math.max(width, a.width);
    }
  }
  const allScalar = arrayArgs.every(a => a.kind !== RVKind.Array);
  if (allScalar) {
    // A single value is a one-by-one array, as `A1` is `A1:A1`: its element is one value too.
    return callForElement(lambdaVal, arrayArgs, ctx, session) ?? ERRORS.CALC;
  }
  // Shape-mismatch rejection for arrays that neither broadcast nor
  // agree: each non-scalar array must match the target shape exactly
  // (Excel does not broadcast beyond scalar).
  for (const a of arrayArgs) {
    if (a.kind === RVKind.Array && (a.height !== height || a.width !== width)) {
      return ERRORS.VALUE;
    }
  }
  if (height * width > MAX_ARRAY_CELLS) {
    return ERRORS.CALC;
  }
  const argsAt = (r: number, c: number): RuntimeValue[] =>
    arrayArgs.map(a => (a.kind === RVKind.Array ? arrayCell(a, r, c) : a));
  const arrays = arrayArgs.filter((a): a is ArrayValue => a.kind === RVKind.Array);
  // Past the arrays' stored blocks every position reads each array's fill. The first call with
  // those arguments, made where Excel's order reaches one, tells whether they answer the same when
  // called again: if so, that answer is every such position's, and the result leaves the rows past
  // the blocks out — `MAP(A:A, f)` calls `f` once for the rows past the data. If not
  // (`LAMBDA(x, x + RAND())`), every position is called, as Excel calls it.
  const sparse = arrays.every(a => a.fill !== undefined);
  if (!sparse && height * width > MAX_COMPUTED_CELLS) {
    return ERRORS.CALC;
  }
  const blockRows = sparse ? Math.max(...arrays.map(a => a.rows.length)) : height;
  const blockCols = sparse ? Math.max(...arrays.map(storedWidth)) : width;
  const fillArgs = sparse ? arrayArgs.map(a => (a.kind === RVKind.Array ? a.fill! : a)) : [];
  // The first fill call's answer, and whether it stands for the others.
  let fill: ScalarValue | undefined;
  let reuse = false;
  const rows: ScalarValue[][] = [];
  for (let r = 0; r < height && !(r >= blockRows && reuse); r++) {
    const row: ScalarValue[] = [];
    for (let c = 0; c < width; c++) {
      if (c >= blockCols && reuse) {
        // The rest of the row is the fill's answer, which the result leaves out.
        row.length = blockCols;
        break;
      }
      const callArgs = argsAt(r, c);
      const fillCall = sparse && callArgs.every((a, i) => a === fillArgs[i]);
      let value: ScalarValue | undefined;
      if (fillCall && reuse) {
        value = fill;
      } else if (fillCall && fill === undefined) {
        const first = invokeLambdaRepeatably(lambdaVal, callArgs, ctx, session);
        value = fill = lambdaElement(first.value);
        reuse = first.repeatable;
        if (!reuse && height * width > MAX_COMPUTED_CELLS) {
          return ERRORS.CALC;
        }
      } else {
        value = callForElement(lambdaVal, callArgs, ctx, session);
      }
      if (value === undefined) {
        return ERRORS.CALC;
      }
      row.push(value);
    }
    rows.push(row);
  }
  if (!reuse) {
    return rvArray(rows);
  }
  // Rows written before the fill's answer was known to stand for others run to the full width.
  for (const row of rows) {
    row.length = Math.min(row.length, blockCols);
  }
  return rvSparseArray(rows, height, width, fill!);
}

function evaluateREDUCE(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3) {
    return ERRORS.VALUE;
  }
  const acc = evalDeref(args[0], ctx, session);
  const arrVal = evalDeref(args[1], ctx, session);
  const lambdaVal = evalDeref(args[2], ctx, session);
  if (!isLambda(lambdaVal)) {
    return ERRORS.VALUE;
  }
  // REDUCE's reducer takes exactly 2 parameters: the accumulator and
  // the current value. A mismatched arity silently bound `acc` but
  // left `value` undefined (or silently dropped extra params).
  if (lambdaVal.params.length !== 2) {
    return ERRORS.VALUE;
  }
  if (arrVal.kind === RVKind.Array) {
    // `acc` may be an array (VSTACK inside the reducer): each step sees the previous one whole.
    return foldCells(lambdaVal, acc, arrVal, ctx, session, () => true) ?? ERRORS.CALC;
  }
  // A single value is a one-by-one array: the reducer is called once.
  return invokeLambda(lambdaVal, [acc, topLeft(arrVal)], ctx, session);
}

function evaluateSCAN(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3) {
    return ERRORS.VALUE;
  }
  const acc = evalDeref(args[0], ctx, session);
  const arrVal = evalDeref(args[1], ctx, session);
  const lambdaVal = evalDeref(args[2], ctx, session);
  if (!isLambda(lambdaVal)) {
    return ERRORS.VALUE;
  }
  // SCAN's reducer takes (acc, value) — same arity rule as REDUCE.
  if (lambdaVal.params.length !== 2) {
    return ERRORS.VALUE;
  }
  if (arrVal.kind === RVKind.Array) {
    const { height, width } = arrVal;
    if (height === 0 || width === 0) {
      return ERRORS.CALC;
    }
    if (height * width > MAX_ARRAY_CELLS) {
      return ERRORS.CALC;
    }
    // Each output cell is `acc`, which the lambda sees whole (as in REDUCE), and must be one value.
    const rows: ScalarValue[][] = [];
    let row: ScalarValue[] = [];
    let written = 0;
    let last: ScalarValue = BLANK;
    const write = (value: ScalarValue) => {
      row.push(value);
      if (row.length === width) {
        rows.push(row);
        row = [];
      }
    };
    const folded = foldCells(lambdaVal, acc, arrVal, ctx, session, (next, steps) => {
      const value = lambdaElement(next);
      if (value === undefined) {
        return false;
      }
      last = value;
      // The steps a settled one stands for are written out — unless they end the array: the
      // result then leaves out the rows they fill, writing only the rest of the row under way.
      const ends = written + steps === height * width;
      const count = ends ? (width - row.length) % width : steps;
      for (let i = 0; i < count; i++) {
        write(value);
      }
      written += steps;
      return true;
    });
    if (folded === undefined) {
      return ERRORS.CALC;
    }
    return rvSparseArray(rows, height, width, last);
  }
  // Scalar input: emit a single-cell array containing the one accumulated
  // value. Previously we returned #CALC! here, which was an artefact of the
  // array-only implementation path.
  const result = callForElement(lambdaVal, [acc, topLeft(arrVal)], ctx, session);
  return result === undefined ? ERRORS.CALC : rvArray([[result]]);
}

function evaluateMAKEARRAY(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 3) {
    return ERRORS.VALUE;
  }
  const rowsNum = toNumberRV(topLeft(evalDeref(args[0], ctx, session)));
  if (isError(rowsNum)) {
    return rowsNum;
  }
  const colsNum = toNumberRV(topLeft(evalDeref(args[1], ctx, session)));
  if (isError(colsNum)) {
    return colsNum;
  }
  const lambdaVal = evalDeref(args[2], ctx, session);
  if (!isLambda(lambdaVal)) {
    return ERRORS.VALUE;
  }
  // Excel's MAKEARRAY requires a 2-parameter lambda (row, col).
  // A 0 / 1 / 3+ param lambda is rejected at call time — previously we
  // invoked with 2 args regardless, which silently extended the lambda's
  // bindings past its declared parameter list (or left declared params
  // undefined).
  if (lambdaVal.params.length !== 2) {
    return ERRORS.VALUE;
  }
  // Truncate toward zero and reject non-positive / overflow sizes.
  // Without the cell-count cap the engine can silently allocate billions
  // of scalars before blowing the heap; matching the broadcast limit
  // keeps MAKEARRAY in line with the rest of the array pipeline.
  const rCount = Math.trunc(rowsNum.value);
  const cCount = Math.trunc(colsNum.value);
  if (rCount < 1 || cCount < 1) {
    return ERRORS.VALUE;
  }
  if (rCount * cCount > 10_000_000) {
    return ERRORS.NUM;
  }
  const rows: ScalarValue[][] = [];
  for (let r = 1; r <= rCount; r++) {
    const outRow: ScalarValue[] = [];
    for (let c = 1; c <= cCount; c++) {
      const value = callForElement(lambdaVal, [rvNumber(r), rvNumber(c)], ctx, session);
      if (value === undefined) {
        return ERRORS.CALC;
      }
      outRow.push(value);
    }
    rows.push(outRow);
  }
  return rvArray(rows);
}

/** BYROW (`byRow`) or BYCOL: the lambda applied to each row (column) of the array. */
function evaluateByLine(
  args: readonly BoundExpr[],
  byRow: boolean,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2) {
    return ERRORS.VALUE;
  }
  const arrVal = evalDeref(args[0], ctx, session);
  const lambdaVal = evalDeref(args[1], ctx, session);
  // The lambda takes one parameter, the row (column).
  if (!isLambda(lambdaVal) || lambdaVal.params.length !== 1) {
    return ERRORS.VALUE;
  }
  if (arrVal.kind !== RVKind.Array) {
    return callForElement(lambdaVal, [rvArray([[topLeft(arrVal)]])], ctx, session) ?? ERRORS.CALC;
  }
  // Nothing to apply it to.
  if (arrVal.height === 0 || arrVal.width === 0) {
    return ERRORS.CALC;
  }
  const { height, width } = arrVal;
  // A row (column) keeps the cells left out of the array's stored block left out.
  const result = byRow
    ? callPerItem(
        lambdaVal,
        height,
        arrVal.rows.length,
        r => subArray(arrVal, r, r + 1, 0, width),
        () => rvSparseArray([], 1, width, arrVal.fill!),
        ctx,
        session
      )
    : callPerItem(
        lambdaVal,
        width,
        storedWidth(arrVal),
        c => subArray(arrVal, 0, height, c, c + 1),
        () => rvSparseArray([], height, 1, arrVal.fill!),
        ctx,
        session
      );
  if (result === undefined) {
    return ERRORS.CALC;
  }
  if (byRow) {
    const rows = result.values.map(value => [value]);
    return result.rest === undefined ? rvArray(rows) : rvSparseArray(rows, height, 1, result.rest);
  }
  return result.rest === undefined
    ? rvArray([result.values])
    : rvSparseArray([result.values], 1, width, result.rest);
}

// ============================================================================
// Reference Functions (ROW, COLUMN, ROWS, COLUMNS)
// ============================================================================

/** Whether `name` is one of the four "inspect a reference's geometry" builtins. */
function isSimpleRefFunction(name: string): boolean {
  return name === "ROW" || name === "COLUMN" || name === "ROWS" || name === "COLUMNS";
}

function tryEvaluateRefFunction(
  name: string,
  args: readonly BoundExpr[],
  ctx: EvalContext
): RuntimeValue | undefined {
  switch (name) {
    case "ROW":
      if (args.length === 0) {
        return ctx.currentAddress ? rvNumber(ctx.currentAddress.row) : ERRORS.VALUE;
      }
      if (args[0].kind === BoundExprKind.CellRef) {
        return rvNumber(args[0].row);
      }
      if (args[0].kind === BoundExprKind.AreaRef) {
        return rvNumber(args[0].top);
      }
      return undefined;
    case "COLUMN":
      if (args.length === 0) {
        return ctx.currentAddress ? rvNumber(ctx.currentAddress.col) : ERRORS.VALUE;
      }
      if (args[0].kind === BoundExprKind.CellRef) {
        return rvNumber(args[0].col);
      }
      if (args[0].kind === BoundExprKind.AreaRef) {
        return rvNumber(args[0].left);
      }
      return undefined;
    case "ROWS":
      if (args.length > 0 && args[0].kind === BoundExprKind.AreaRef) {
        return rvNumber(args[0].bottom - args[0].top + 1);
      }
      if (args.length > 0 && args[0].kind === BoundExprKind.CellRef) {
        return rvNumber(1);
      }
      return undefined;
    case "COLUMNS":
      if (args.length > 0 && args[0].kind === BoundExprKind.AreaRef) {
        return rvNumber(args[0].right - args[0].left + 1);
      }
      if (args.length > 0 && args[0].kind === BoundExprKind.CellRef) {
        return rvNumber(1);
      }
      return undefined;
    default:
      return undefined;
  }
}

// ============================================================================
// Reference-aware: ISREF
// ============================================================================

/**
 * Resolve the top-left cell targeted by an ISFORMULA / FORMULATEXT argument.
 *
 * Unlike `resolveCellRefArg` (used by CELL), these two functions must return
 * `#N/A` for non-reference arguments (arithmetic, literals, ...) rather than
 * `#VALUE!`. We support:
 *   - purely syntactic reference nodes (CellRef / AreaRef / ColRangeRef /
 *     RowRangeRef / Ref3D) — cheapest path, no evaluation needed
 *   - runtime-produced references (INDIRECT, OFFSET) — we evaluate without
 *     dereferencing and inspect the resulting ReferenceValue
 *
 * Anything else — including errors from INDIRECT("xx") — collapses to
 * `#N/A`, matching Excel's tolerant behaviour for these two functions.
 */
function resolveFormulaRefArg(
  arg: BoundExpr | undefined,
  ctx: EvalContext,
  session: EvalSession
): { sheet: string; row: number; col: number } | null {
  if (!arg) {
    return null;
  }
  // Syntactic reference forms — extract top-left directly, no evaluation.
  if (arg.kind === BoundExprKind.CellRef) {
    return { sheet: arg.sheet, row: arg.row, col: arg.col };
  }
  if (arg.kind === BoundExprKind.AreaRef) {
    return { sheet: arg.sheet, row: arg.top, col: arg.left };
  }
  if (arg.kind === BoundExprKind.ColRangeRef) {
    return { sheet: arg.sheet, row: 1, col: arg.leftCol };
  }
  if (arg.kind === BoundExprKind.RowRangeRef) {
    return { sheet: arg.sheet, row: arg.topRow, col: 1 };
  }
  if (arg.kind === BoundExprKind.Ref3D) {
    const first = arg.sheets[0];
    if (first === undefined) {
      return null;
    }
    if (arg.inner.kind === BoundExprKind.CellRef) {
      return { sheet: first, row: arg.inner.row, col: arg.inner.col };
    }
    return { sheet: first, row: arg.inner.top, col: arg.inner.left };
  }
  // Evaluate without dereferencing — INDIRECT/OFFSET may yield a
  // ReferenceValue. Errors or non-references collapse to null (→ #N/A).
  const raw = evaluate(arg, ctx, session);
  if (raw.kind === RVKind.Reference && raw.areas.length > 0) {
    const area = raw.areas[0];
    return { sheet: area.sheet, row: area.top, col: area.left };
  }
  return null;
}

function evaluateISFORMULA(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length !== 1) {
    return ERRORS.NA;
  }
  const target = resolveFormulaRefArg(args[0], ctx, session);
  if (!target) {
    return ERRORS.NA;
  }
  const ws = ctx.snapshot.worksheetsByName.get(sheetNameKey(target.sheet));
  if (!ws) {
    return ERRORS.REF;
  }
  const cell = ws.cells.get(snapshotCellKey(target.row, target.col));
  return rvBoolean(cell !== undefined && cell.formulaKind !== "none");
}

function evaluateFORMULATEXT(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length !== 1) {
    return ERRORS.NA;
  }
  const target = resolveFormulaRefArg(args[0], ctx, session);
  if (!target) {
    return ERRORS.NA;
  }
  const ws = ctx.snapshot.worksheetsByName.get(sheetNameKey(target.sheet));
  if (!ws) {
    return ERRORS.REF;
  }
  const cell = ws.cells.get(snapshotCellKey(target.row, target.col));
  if (cell && cell.formulaKind !== "none" && cell.formula !== undefined) {
    return rvString(`=${cell.formula}`);
  }
  return ERRORS.NA;
}

/**
 * INDEX. With a reference as its first argument it is Excel's reference form and returns a
 * reference to the cells it selects — so `ROW(INDEX(A1:C3,2,2))` is 2, `A1:INDEX(A:A,5)` is a
 * range and `SUMIF(…, INDEX(B:B,1))` stretches B1 — with `area_num` choosing a member of a union
 * (`INDEX((A1:B2, D4:E5), 1, 1, 2)` is D4). Any other first argument is the array form, whose
 * result is values. Both select with `selectIndexArea`. The reference form used to return the
 * cells' values, which every reference-aware caller then rejected.
 */
function evaluateINDEX(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 2 || args.length > 4) {
    return ERRORS.VALUE;
  }
  const first = evaluate(args[0], ctx, session);
  if (isError(first)) {
    return first;
  }
  const indexes = args
    .slice(1, 3)
    .map(arg => dereferenceValue(evaluate(arg, ctx, session), ctx, session));
  if (first.kind !== RVKind.Reference || first.areas.length === 0) {
    // With an explicit area_num on a non-reference, Excel returns #REF!.
    if (args.length === 4) {
      return ERRORS.REF;
    }
    const indexFn = lookupFunction("INDEX");
    return indexFn
      ? indexFn.invoke([dereferenceValue(first, ctx, session), ...indexes], ctx.functionContext)
      : ERRORS.NAME;
  }
  const areas = first.areas;

  // Resolve `area_num` (1-based). Omitted / Blank → area 1. Truncate
  // toward zero and bounds-check against the union's cardinality.
  let areaNum = 1;
  if (args.length === 4) {
    const rawArea = dereferenceValue(evaluate(args[3], ctx, session), ctx, session);
    if (isError(rawArea)) {
      return rawArea;
    }
    const s = topLeft(rawArea);
    // Treat a blank / missing 4th argument as the default (area 1) —
    // matches Excel's tolerance for `INDEX(ref, r, c, )` and avoids the
    // surprise where a trailing comma would silently produce #REF!
    // (blank → toNumberRV = 0 → out-of-range).
    if (s.kind !== RVKind.Blank) {
      const aRV = toNumberRV(s);
      if (isError(aRV)) {
        return aRV;
      }
      areaNum = Math.trunc(aRV.value);
      if (areaNum < 1 || areaNum > areas.length) {
        return ERRORS.REF;
      }
    }
  }
  const area = areas[areaNum - 1];
  const sel = selectIndexArea(
    area.bottom - area.top + 1,
    area.right - area.left + 1,
    indexes[0],
    indexes[1]
  );
  if ("kind" in sel) {
    return sel;
  }
  const top = area.top + sel.top;
  const left = area.left + sel.left;
  if (sel.top === sel.bottom && sel.left === sel.right) {
    return rvCellRef(area.sheet, top, left);
  }
  return rvRef(area.sheet, top, left, area.top + sel.bottom, area.left + sel.right);
}

/**
 * ISREF(value) → TRUE if `value` is a reference; FALSE otherwise.
 *
 * Excel's rule is syntactic + runtime: any `CellRef` / `AreaRef` / 3-D ref /
 * `ColRangeRef` / `RowRangeRef` is a reference, and any call that *produces*
 * a `ReferenceValue` (INDIRECT, OFFSET) is also a reference. Errors in the
 * sub-expression are suppressed (Excel returns FALSE for `ISREF(INDIRECT("xx"))`
 * where INDIRECT returns `#REF!`).
 */
function evaluateISREF(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length !== 1) {
    return ERRORS.VALUE;
  }
  const arg = args[0];
  // Purely syntactic reference forms — always TRUE without evaluating.
  if (
    arg.kind === BoundExprKind.CellRef ||
    arg.kind === BoundExprKind.AreaRef ||
    arg.kind === BoundExprKind.ColRangeRef ||
    arg.kind === BoundExprKind.RowRangeRef ||
    arg.kind === BoundExprKind.Ref3D
  ) {
    return rvBoolean(true);
  }
  // Otherwise evaluate without dereferencing. INDIRECT/OFFSET yield a
  // ReferenceValue when successful; anything else (error, scalar, array)
  // is not a reference. Per Excel, ISREF suppresses errors to FALSE.
  const raw = evaluate(arg, ctx, session);
  return rvBoolean(raw.kind === RVKind.Reference);
}

// ============================================================================
// Reference-aware: CELL
// ============================================================================

/**
 * Resolve a CELL(..., ref) argument to a concrete {sheet,row,col} triple.
 * CELL always inspects the *top-left* cell of the referenced area.
 * Returns an error value if the argument cannot be resolved to a reference.
 */
function resolveCellRefArg(
  arg: BoundExpr,
  ctx: EvalContext,
  session: EvalSession
): { sheet: string; row: number; col: number } | ErrorValue {
  // Syntactic reference forms — extract top-left directly.
  if (arg.kind === BoundExprKind.CellRef) {
    return { sheet: arg.sheet, row: arg.row, col: arg.col };
  }
  if (arg.kind === BoundExprKind.AreaRef) {
    return { sheet: arg.sheet, row: arg.top, col: arg.left };
  }
  if (arg.kind === BoundExprKind.ColRangeRef) {
    return { sheet: arg.sheet, row: 1, col: arg.leftCol };
  }
  if (arg.kind === BoundExprKind.RowRangeRef) {
    return { sheet: arg.sheet, row: arg.topRow, col: 1 };
  }
  if (arg.kind === BoundExprKind.Ref3D) {
    const first = arg.sheets[0];
    if (first === undefined) {
      return ERRORS.VALUE;
    }
    if (arg.inner.kind === BoundExprKind.CellRef) {
      return { sheet: first, row: arg.inner.row, col: arg.inner.col };
    }
    return { sheet: first, row: arg.inner.top, col: arg.inner.left };
  }
  // Fall back to evaluating — INDIRECT/OFFSET etc. may produce a ReferenceValue.
  const raw = evaluate(arg, ctx, session);
  if (raw.kind === RVKind.Error) {
    return raw;
  }
  if (raw.kind === RVKind.Reference && raw.areas.length > 0) {
    const area = raw.areas[0];
    return { sheet: area.sheet, row: area.top, col: area.left };
  }
  // Non-reference argument — Excel returns #VALUE! for CELL.
  return ERRORS.VALUE;
}

/** Convert a 1-based column number to its letter form (1 → "A", 27 → "AA"). */
function colNumberToLetter(colNum: number): string {
  let col = "";
  let cv = colNum;
  while (cv > 0) {
    cv--;
    col = String.fromCharCode(65 + (cv % 26)) + col;
    cv = Math.floor(cv / 26);
  }
  return col;
}

/**
 * CELL(info_type, [reference]) — limited, workbook-internal subset.
 *
 * Supported info types:
 * - `"address"`   → "$A$1"-style absolute reference (no sheet name)
 * - `"row"`       → 1-based row number of the top-left cell
 * - `"col"`       → 1-based column number of the top-left cell
 * - `"contents"`  → value of the top-left cell
 * - `"type"`      → "b" (blank), "l" (label/text), "v" (value/other)
 * - `"width"`     → 8 (column width is not tracked in the snapshot)
 * - `"filename"`  → "" (no file path available)
 *
 * Any other info type yields `#N/A`, matching Excel's treatment of
 * workbook-state-dependent info in contexts where the data is unavailable.
 *
 * When `reference` is omitted, the current formula's own cell is used —
 * if that cannot be determined, `#VALUE!` is returned.
 */
function evaluateCELL(
  args: readonly BoundExpr[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  if (args.length < 1 || args.length > 2) {
    return ERRORS.VALUE;
  }

  // Resolve info_type — this is a plain string expression, evaluate normally.
  const infoRV = dereferenceValue(evaluate(args[0], ctx, session), ctx, session);
  if (infoRV.kind === RVKind.Error) {
    return infoRV;
  }
  const infoScalar = topLeft(infoRV);
  if (infoScalar.kind === RVKind.Error) {
    return infoScalar;
  }
  if (infoScalar.kind !== RVKind.String) {
    return ERRORS.VALUE;
  }
  const info = infoScalar.value.toLowerCase();

  // Resolve reference: explicit arg, or the current formula cell.
  let target: { sheet: string; row: number; col: number };
  if (args.length === 2) {
    const resolved = resolveCellRefArg(args[1], ctx, session);
    if ("kind" in resolved) {
      return resolved;
    }
    target = resolved;
  } else {
    if (!ctx.currentAddress) {
      return ERRORS.VALUE;
    }
    target = {
      sheet: ctx.currentSheet,
      row: ctx.currentAddress.row,
      col: ctx.currentAddress.col
    };
  }

  switch (info) {
    case "address": {
      // Excel qualifies the address with the sheet name when the target
      // sheet differs from the formula-cell's own sheet (e.g.
      // `CELL("address", Sheet2!A1)` → `"Sheet2!$A$1"`). Same-sheet
      // refs stay unqualified. Without the qualifier, callers that
      // parse the result (INDIRECT(CELL("address", ref))) lose the
      // sheet context and misread remote cells.
      const addr = `$${colNumberToLetter(target.col)}$${target.row}`;
      const sameSheet = sheetNameKey(ctx.currentSheet) === sheetNameKey(target.sheet);
      if (sameSheet) {
        return rvString(addr);
      }
      // Quote sheet names that need it (spaces, special chars, starts
      // with digit). The same rule the tokenizer uses when parsing
      // quoted sheet refs on the way in.
      const needsQuote = !/^[A-Za-z_][A-Za-z0-9_]*$/.test(target.sheet);
      const sheetPrefix = needsQuote ? `'${target.sheet.replace(/'/g, "''")}'` : target.sheet;
      return rvString(`${sheetPrefix}!${addr}`);
    }
    case "row":
      return rvNumber(target.row);
    case "col":
    case "column":
      return rvNumber(target.col);
    case "contents": {
      return getCellValue(target.sheet, target.row, target.col, ctx, session);
    }
    case "type": {
      const val = getCellValue(target.sheet, target.row, target.col, ctx, session);
      if (val.kind === RVKind.Blank) {
        return rvString("b");
      }
      if (val.kind === RVKind.String) {
        return rvString("l");
      }
      // Numbers, booleans, errors — all classified as "value".
      return rvString("v");
    }
    case "width":
      // Column width is not captured in the snapshot — return Excel's default.
      return rvNumber(8);
    case "filename":
      // No file path is available to the calculation engine.
      return rvString("");
    default:
      return ERRORS.NA;
  }
}

// ============================================================================
// Name Expression
// ============================================================================

function evaluateNameExpr(
  expr: BoundNameExpr,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  // Check local bindings first (LET variables)
  if (ctx.localBindings?.has(nameExprLocalKey(expr))) {
    return ctx.localBindings.get(nameExprLocalKey(expr))!;
  }

  // Try snapshot defined name resolution (for formula-based names).
  // Respects scope precedence: sheet-local > workbook-global.
  const dn = resolveDefinedNameFromSnapshot(ctx.snapshot.definedNames, expr.name, ctx.currentSheet);
  if (dn && dn.ranges.length > 0) {
    if (dn.ranges.length > 1) {
      return ERRORS.VALUE;
    }
    const rangeStr = dn.ranges[0];
    const parsed = parseDefinedNameRange(rangeStr);
    if (parsed) {
      // Validate against Excel's sheet coordinate limits before we pass
      // the values to `getCellValue` / `buildRangeArray`. An invalid
      // defined-name string (e.g. a range exceeding column XFD) should
      // surface as #REF! rather than silently reading BLANK cells.
      if (
        parsed.startRow < 1 ||
        parsed.endRow > 1_048_576 ||
        parsed.startCol < 1 ||
        parsed.endCol > 16_384
      ) {
        return ERRORS.REF;
      }
      if (parsed.startRow === parsed.endRow && parsed.startCol === parsed.endCol) {
        return getCellValue(parsed.sheet, parsed.startRow, parsed.startCol, ctx, session);
      }
      return buildRangeArray(
        ctx,
        session,
        parsed.sheet,
        Math.min(parsed.startRow, parsed.endRow),
        Math.min(parsed.startCol, parsed.endCol),
        Math.max(parsed.startRow, parsed.endRow),
        Math.max(parsed.startCol, parsed.endCol)
      );
    }
    // Formula expression — parse and evaluate via shared helper
    const nameResult = evaluateFormulaName(nameExprKey(expr), rangeStr, ctx, session);
    return nameResult ?? ERRORS.NAME;
  }

  return ERRORS.NAME;
}

// ============================================================================
// Formula-based Defined Name Evaluation (shared helper)
// ============================================================================

/**
 * Evaluate a formula-based defined name expression, with caching.
 * Cache key includes name + sheet + cell address to handle position-dependent
 * formulas like ROW()/COLUMN().
 *
 * Returns the evaluated result, or undefined if parsing/evaluation fails.
 */
function evaluateFormulaName(
  nameKey: string,
  formulaExpr: string,
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue | undefined {
  const addr = ctx.currentAddress;
  const cacheKey = addr
    ? `__NAME__${nameKey}__${ctx.currentSheet}__${addr.row}:${addr.col}`
    : `__NAME__${nameKey}__${ctx.currentSheet}`;
  const cached = session.nameCache.get(cacheKey);
  if (cached !== undefined) {
    return cached;
  }
  // Guard against recursion through a defined name that references itself.
  // Uses a dedicated prefix so it cannot collide with formula-cell guard keys.
  const guardKey = `__NAMEEVAL__${nameKey}`;
  if (session.evaluating.has(guardKey)) {
    return ERRORS.CALC;
  }
  session.evaluating.add(guardKey);
  try {
    const tokens = tokenize(formulaExpr);
    const ast = parse(tokens);
    const bindCtx: BindingContext = { snapshot: ctx.snapshot, currentSheet: ctx.currentSheet };
    const bound = bind(ast, bindCtx);
    const result = evaluate(bound, ctx, session);
    session.nameCache.set(cacheKey, result);
    return result;
  } catch {
    return undefined;
  } finally {
    session.evaluating.delete(guardKey);
  }
}

// ============================================================================
// Lambda Expression
// ============================================================================

function evaluateLambdaExpr(expr: BoundLambda, ctx: EvalContext): RuntimeValue {
  return rvLambda(
    [...expr.params],
    expr.body,
    ctx.localBindings ? new Map(ctx.localBindings) : undefined
  );
}

// ============================================================================
// Union Reference `(A1:B2, D4:E5)` — yields a multi-area ReferenceValue
// ============================================================================

/**
 * Evaluate a reference union syntactically formed by `(area1, area2, …)`.
 *
 * Each member must resolve to a reference-producing value. The resulting
 * `ReferenceValue` carries every area in order so that `INDEX(union, r,
 * c, area_num)` can pick the right one. Any non-reference member
 * (scalar / array literal / error) short-circuits to `#VALUE!`.
 */
function evaluateUnionRef(
  expr: { areas: readonly BoundExpr[] },
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const areas: RefArea[] = [];
  for (const member of expr.areas) {
    const val = evaluate(member, ctx, session);
    if (isError(val)) {
      return val;
    }
    if (val.kind !== RVKind.Reference || val.areas.length === 0) {
      // Excel rejects non-reference members of a union outright —
      // `(A1, "text")` is `#VALUE!`, not a silent coerce to 1-cell.
      return ERRORS.VALUE;
    }
    for (const a of val.areas) {
      areas.push(a);
    }
  }
  if (areas.length === 0) {
    return ERRORS.VALUE;
  }
  return { kind: RVKind.Reference, areas };
}

// ============================================================================
// Structured Reference (runtime resolution)
// ============================================================================

function evaluateStructuredRef(
  expr: { tableName: string; columns: readonly string[]; specials: readonly string[] },
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const snapshot = ctx.snapshot;
  const addr = ctx.currentAddress;

  // Find the table
  const tableName = expr.tableName;
  let tableSheet: string | null = null;
  let tableInfo: {
    name: string;
    columns: readonly { name: string }[];
    topLeft: { row: number; col: number };
    dataRowCount: number;
    hasHeaderRow: boolean;
    hasTotalsRow: boolean;
  } | null = null;

  if (tableName === "") {
    // Implicit table — find the table containing the current cell
    if (!addr) {
      return ERRORS.REF;
    }
    // Sheet names are case-insensitive in Excel. Comparing the literal
    // `ws.name !== addr.sheet` would miss tables when the formula-cell's
    // address records its sheet in a different case than the workbook's
    // canonical name (possible after rename / import flows).
    const addrSheetKey = sheetNameKey(addr.sheet);
    for (const ws of snapshot.worksheets) {
      if (sheetNameKey(ws.name) !== addrSheetKey) {
        continue;
      }
      for (const t of ws.tables) {
        const g = buildTableGeometry(t);
        const width = t.columns.length;
        if (
          addr.row >= g.dataRowStart &&
          addr.row <= g.dataRowEnd &&
          addr.col >= t.topLeft.col &&
          addr.col < t.topLeft.col + width
        ) {
          tableInfo = t;
          tableSheet = ws.name;
          break;
        }
      }
      if (tableInfo) {
        break;
      }
    }
  } else {
    // Named table — use the pre-built index for O(1) lookup
    const resolved = snapshot.tablesByName.get(excelNameKey(tableName));
    if (resolved) {
      tableInfo = resolved.table;
      tableSheet = resolved.sheetName;
    }
  }

  if (!tableInfo || !tableSheet) {
    return ERRORS.REF;
  }

  const geo = buildTableGeometry(tableInfo);

  // Strict column resolution — unknown column names surface as #REF!
  const colRange = resolveStructuredRefColumns(expr.columns, tableInfo, "strict");
  if (colRange === "error") {
    return ERRORS.REF;
  }

  const rowRange = resolveStructuredRefRows(expr.specials, geo);

  let rowTop: number;
  let rowBottom: number;
  if (rowRange === "error") {
    return ERRORS.REF;
  } else if (rowRange === "thisRow") {
    if (addr) {
      rowTop = addr.row;
      rowBottom = addr.row;
    } else {
      return ERRORS.VALUE;
    }
  } else {
    rowTop = rowRange.rowTop;
    rowBottom = rowRange.rowBottom;
  }

  // Single cell — return as single-cell ReferenceValue
  if (rowTop === rowBottom && colRange.colLeft === colRange.colRight) {
    return rvCellRef(tableSheet, rowTop, colRange.colLeft);
  }

  // Range — return as area ReferenceValue
  return rvRef(tableSheet, rowTop, colRange.colLeft, rowBottom, colRange.colRight);
}

// ============================================================================
// Array Literal
// ============================================================================

function evaluateArrayLiteral(
  expr: { rows: readonly (readonly BoundExpr[])[] },
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue {
  const rows: ScalarValue[][] = [];
  for (const row of expr.rows) {
    const evalRow: ScalarValue[] = [];
    for (const elem of row) {
      evalRow.push(topLeft(evalDeref(elem, ctx, session)));
    }
    rows.push(evalRow);
  }
  return rvArray(rows);
}

// ============================================================================
// Implicit Intersection
// ============================================================================

export function implicitIntersect(val: RuntimeValue, ctx: EvalContext): RuntimeValue {
  if (isScalar(val)) {
    return val;
  }
  if (val.kind === RVKind.Lambda) {
    return val;
  }
  if (val.kind === RVKind.Reference) {
    // Implicit intersection on a reference: resolve using formula cell's row/col
    if (val.areas.length === 0) {
      return BLANK;
    }
    // Excel cannot intersect a union with one cell's row or column.
    if (val.areas.length > 1) {
      return ERRORS.VALUE;
    }
    const area = val.areas[0];
    const isSingleCell = area.top === area.bottom && area.left === area.right;
    if (isSingleCell) {
      return val; // Single cell ref — keep as-is, will be dereferenced at use site
    }
    // Multi-cell reference — apply implicit intersection
    const addr = ctx.currentAddress;
    if (!addr) {
      return val;
    }
    // Single column — pick row
    if (area.left === area.right && addr.row >= area.top && addr.row <= area.bottom) {
      return rvCellRef(area.sheet, addr.row, area.left);
    }
    // Single row — pick column
    if (area.top === area.bottom && addr.col >= area.left && addr.col <= area.right) {
      return rvCellRef(area.sheet, area.top, addr.col);
    }
    // Both row and col
    if (
      addr.row >= area.top &&
      addr.row <= area.bottom &&
      addr.col >= area.left &&
      addr.col <= area.right
    ) {
      return rvCellRef(area.sheet, addr.row, addr.col);
    }
    // The formula's cell is beside none of the range's rows or columns: Excel's answer is #VALUE!.
    return ERRORS.VALUE;
  }
  if (val.kind !== RVKind.Array) {
    return val;
  }

  const arr = val;
  if (arr.height === 0 || arr.width === 0) {
    return BLANK;
  }
  if (arr.height === 1 && arr.width === 1) {
    return arrayCell(arr, 0, 0);
  }

  const addr = ctx.currentAddress;
  if (!addr) {
    return arrayCell(arr, 0, 0);
  }

  // An array with an origin was read from a range, element for element, and is intersected as that range would be —
  // `#VALUE!` where the cell is beside none of its rows or columns. Any other array gives its first element.
  // Single row — pick column by offset
  if (arr.height === 1) {
    if (arr.originCol !== undefined) {
      const colIdx = addr.col - arr.originCol;
      return colIdx >= 0 && colIdx < arr.width ? arrayCell(arr, 0, colIdx) : ERRORS.VALUE;
    }
    return arrayCell(arr, 0, 0);
  }

  // Single column — pick row by offset
  if (arr.width === 1) {
    if (arr.originRow !== undefined) {
      const rowIdx = addr.row - arr.originRow;
      return rowIdx >= 0 && rowIdx < arr.height ? arrayCell(arr, rowIdx, 0) : ERRORS.VALUE;
    }
    return arrayCell(arr, 0, 0);
  }

  // Multi-row, multi-column
  if (arr.originRow !== undefined && arr.originCol !== undefined) {
    const rowIdx = addr.row - arr.originRow;
    const colIdx = addr.col - arr.originCol;
    return rowIdx >= 0 && rowIdx < arr.height && colIdx >= 0 && colIdx < arr.width
      ? arrayCell(arr, rowIdx, colIdx)
      : ERRORS.VALUE;
  }

  return arrayCell(arr, 0, 0);
}

// ============================================================================
// R1C1 Reference Resolution
// ============================================================================

function resolveR1C1(refText: string, ctx: EvalContext, session: EvalSession): RuntimeValue {
  const upper = refText.toUpperCase().trim();
  // Check for range separator
  let depth = 0;
  let sepIdx = -1;
  for (let i = 0; i < upper.length; i++) {
    if (upper[i] === "[") {
      depth++;
    } else if (upper[i] === "]") {
      depth--;
    } else if (upper[i] === ":" && depth === 0) {
      sepIdx = i;
      break;
    }
  }

  if (sepIdx !== -1) {
    const s = parseR1C1Single(upper.slice(0, sepIdx), ctx);
    const e = parseR1C1Single(upper.slice(sepIdx + 1), ctx);
    if (!s || !e) {
      return ERRORS.REF;
    }
    const top = Math.min(s.row, e.row);
    const bottom = Math.max(s.row, e.row);
    const left = Math.min(s.col, e.col);
    const right = Math.max(s.col, e.col);
    return rvRef(ctx.currentSheet, top, left, bottom, right);
  }

  const ref = parseR1C1Single(upper, ctx);
  if (!ref || ref.row < 1 || ref.col < 1) {
    return ERRORS.REF;
  }
  return rvCellRef(ctx.currentSheet, ref.row, ref.col);
}

function parseR1C1Single(text: string, ctx: EvalContext): { row: number; col: number } | null {
  const re = /^R(\[(-?\d+)\]|(\d+))C(\[(-?\d+)\]|(\d+))$/;
  const m = re.exec(text);
  if (!m) {
    return null;
  }
  const addr = ctx.currentAddress;
  const row = m[2] !== undefined ? (addr?.row ?? 1) + parseInt(m[2], 10) : parseInt(m[3], 10);
  const col = m[5] !== undefined ? (addr?.col ?? 1) + parseInt(m[5], 10) : parseInt(m[6], 10);
  return { row, col };
}

// ============================================================================
// Helpers
// ============================================================================

/**
 * Evaluate a BoundExpr and dereference any resulting ReferenceValue.
 * Use this whenever a concrete (non-reference) value is needed.
 */
function evalDeref(expr: BoundExpr, ctx: EvalContext, session: EvalSession): RuntimeValue {
  return dereferenceValue(evaluate(expr, ctx, session), ctx, session);
}

function resolveLambdaName(
  name: string,
  args: RuntimeValue[],
  ctx: EvalContext,
  session: EvalSession
): RuntimeValue | undefined {
  // Check local bindings
  const localKey = sheetNameKey(name);
  if (ctx.localBindings?.has(localKey)) {
    const val = ctx.localBindings.get(localKey)!;
    if (isLambda(val)) {
      return invokeLambda(val, args, ctx, session);
    }
  }

  // Check defined names that resolve to lambdas (via snapshot, scope-aware)
  const dn = resolveDefinedNameFromSnapshot(ctx.snapshot.definedNames, name, ctx.currentSheet);
  if (dn && dn.ranges.length === 1) {
    const rangeStr = dn.ranges[0];
    const parsed = parseDefinedNameRange(rangeStr);
    if (parsed && parsed.startRow === parsed.endRow && parsed.startCol === parsed.endCol) {
      const cellVal = getCellValue(parsed.sheet, parsed.startRow, parsed.startCol, ctx, session);
      if (isLambda(cellVal)) {
        return invokeLambda(cellVal, args, ctx, session);
      }
    }
    // Formula-based name — evaluate via shared helper
    if (!parsed) {
      const nameVal = evaluateFormulaName(excelNameKey(name), rangeStr, ctx, session);
      if (nameVal !== undefined && isLambda(nameVal)) {
        return invokeLambda(nameVal, args, ctx, session);
      }
    }
  }

  return undefined;
}
