import type { AnchorData } from "@excel/core/anchor";
/**
 * worksheet-core — the low-level Worksheet container layer.
 *
 * Holds the plain-data `WorksheetData` record interface and the *container*
 * accessors that create / look up rows, columns and cells inside a worksheet.
 *
 * This module exists to break what would otherwise be an import cycle: the
 * cell / row / column modules need a few "by-coordinate" container operations
 * (e.g. resolving the `ColumnData` for a cell being created, or writing a value
 * by address), and the worksheet container needs to create row/column/cell
 * records. Keeping all of those operations here — strictly *above* cell/row/
 * column and *below* the heavy `worksheet.ts` feature module — yields a clean
 * one-directional dependency graph:
 *
 *     worksheet.ts  (image / table / pivot / chart / model / IO …)
 *        ↓ imports
 *     worksheet-core.ts  (WorksheetData + container accessors)
 *        ↓ imports
 *     cell.ts / row.ts / column.ts   (pure handle data + own-field ops)
 *        ↓ imports
 *     col-cache / range / enums / types / utils
 *
 * No file below this one imports the heavy `worksheet.ts`.
 */
import type { CellAfterCall, CellData, SharedFill, SharedFollowerIndex } from "@excel/core/cell";
import {
  CellTypes,
  cellComment,
  cellCreate,
  cellDetachSharedFollowers,
  cellFindSharedFill,
  checkSharedFormulaWrites,
  detachSharedFill,
  cellMerge,
  cellShowMerged,
  cellUnshareFormula,
  cellReadValue,
  cellSetComment,
  cellSetModel,
  cellSetNumFmt,
  cellReplaceValue,
  cellSetValue,
  cellStoredValue,
  cellType,
  ownerSetStyle,
  setFacet,
  setFacetShared,
  styleHasFormat
} from "@excel/core/cell";
import type { ColumnData, ColumnDefn, ColumnHeaderValue, ColumnModel } from "@excel/core/column";
import { columnHeaders } from "@excel/core/column";
import type { DataValidationsData } from "@excel/core/data-validations";
import { Enums } from "@excel/core/enums";
import type { FormCheckboxData, LegacyControlModel } from "@excel/core/form-control";
import type { SheetHyperlink } from "@excel/core/hyperlink";
import type { WorksheetImage } from "@excel/core/image";
// Type-only imports for the WorksheetData record shape. These are erased at
// compile time and never create a runtime dependency.
import { KEPT_ATTRIBUTES_KEY, type KeptAttributesByTag } from "@excel/core/kept-attributes";
import {
  coveredRowsOf,
  findMergeAt,
  isMasterSlot,
  mergeExtent,
  mergesOnRow,
  sheetMerges
} from "@excel/core/merge-index";
import type { OpaqueRelationship } from "@excel/core/opaque-part";
import type { PivotTable } from "@excel/core/pivot-table";
import type { RangeData } from "@excel/core/range";
import { rangeCreate, rangeRange } from "@excel/core/range";
import type { RowData, RowModel } from "@excel/core/row";
import {
  rowCreate,
  rowFindCell,
  rowHasValues,
  rowSetSettings,
  rowSetStyle,
  rowValues,
  resolveColumnKeyValue
} from "@excel/core/row";
import type { SparklineGroup } from "@excel/core/sparkline";
import { invalidateSharedCellStyle, sharedCellFacet } from "@excel/core/style-sharing";
import type { StyledBlankRangeModel, StyledBlankRun } from "@excel/core/styled-blanks";
import { StyledBlankGrid } from "@excel/core/styled-blanks";
import type { TableData } from "@excel/core/table";
import { sanitizeTableName } from "@excel/core/table-name";
import type { Workbook } from "@excel/core/workbook";
import {
  ExcelColumnOutOfBoundsError,
  ExcelArgumentError,
  ExcelError,
  ExcelInvalidAddressError,
  ExcelRowOutOfBoundsError
} from "@excel/errors";
import type {
  Alignment,
  AutoFilter,
  Borders,
  CellValue,
  CellValueInput,
  ColBreak,
  ConditionalFormattingOptions,
  DecodedAddress,
  Fill,
  Font,
  HeaderFooter,
  IgnoredError,
  NumFmt,
  PageSetup,
  Protection,
  RowBreak,
  RowValues,
  ShapeModel,
  Style,
  ThreadedComment,
  WatermarkOptions,
  WorksheetProperties,
  WorksheetState,
  WorksheetView
} from "@excel/types";
import { colCache } from "@excel/utils/col-cache";
import { resolveColumnRanges } from "@excel/utils/column-ranges";
import { copyStyle } from "@excel/utils/copy-style";
import { applyMergeBorders, collectMergeBorders } from "@excel/utils/merge-borders";
import { listOffset } from "@excel/utils/numbered-values";
import { excelNameKey, sheetNameKey } from "@utils/name-key";
import { isRecordArgument } from "@utils/object";

/** Opaque worksheet auto-filter criteria preserved for XLSX round trips. */
export interface AutoFilterCriteria {
  ref: string;
  xml: string;
  namespaceAttributes?: Record<string, string>;
}

export interface SheetProtection {
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
  /**
   * The legacy 16-bit password verifier, four hex digits (`"CCB4"`): the XLSX `password` attribute, the BIFF12
   * `protpwd` field and the BIFF8 `Password` record. `protect` computes it beside the SHA-512 hash (see
   * `legacyPasswordHash` for the passwords it cannot be computed for), and it is the only form a `.xls` carries — a
   * sheet whose protection holds only the SHA-512 hash is written to `.xls` without its password, and reported. An
   * XLSX or XLSB write carries it only when there is no SHA-512 hash, as Excel does: beside the hash, a 15-bit
   * verifier would let anyone recover a working password by brute force in milliseconds.
   */
  legacyPasswordHash?: string;
}

/**
 * The range a chart occupies on a worksheet (resolved anchor form).
 */
export interface ChartAnchorRange {
  /** Top-left anchor (always present) */
  tl: AnchorData;
  /** Bottom-right anchor (only for twoCellAnchor) */
  br?: AnchorData;
  /** Absolute position in EMU (only for absoluteAnchor) */
  pos?: { x: number; y: number };
  /** Extent in EMU (for oneCellAnchor and absoluteAnchor) */
  ext?: { cx: number; cy: number };
  /** Anchor behaviour: oneCell, twoCell, or absolute */
  editAs?: string;
}

/**
 * Plain-data chart handle. Carries the owning worksheet, the 1-based classic
 * `chartNumber` (0 for chartEx) / `chartExNumber` (0 for classic), and the
 * resolved anchor range. Stored in `WorksheetData._charts`; all chart
 * operations are free `chart*` functions in the chart module taking this
 * record as the first argument.
 */
export interface ChartHandle {
  readonly worksheet: WorksheetData;
  chartNumber: number;
  chartExNumber: number;
  range: ChartAnchorRange;
}

/**
 * Plain-data worksheet record. The full state of a worksheet — no class. All
 * operations are free functions (container ops here, feature ops in
 * `worksheet.ts`).
 */
export interface WorksheetData {
  /** @internal Set once the sheet is removed from its workbook; edits are refused from then on. */
  _removed?: boolean;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _workbook: Workbook;
  id: number;
  orderNo: number;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _name: string;
  state: WorksheetState;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _rows: RowData[];
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _columns: ColumnData[];
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _keys: { [key: string]: ColumnData };
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _merges: { [key: string]: RangeData };
  rowBreaks: RowBreak[];
  colBreaks: ColBreak[];
  properties: Partial<WorksheetProperties>;
  pageSetup: PageSetup;
  headerFooter: HeaderFooter;
  dataValidations: DataValidationsData;
  views: Partial<WorksheetView>[];
  /** @deprecated Use `Worksheet.getAutoFilter` / `Worksheet.setAutoFilter`. Removed from the published type in 1.0. */
  autoFilter: AutoFilter | null;
  /**
   * Filter criteria captured from a loaded `<autoFilter>`. The public
   * `autoFilter` property is only a range, so criteria are carried verbatim to
   * survive a save; they are dropped automatically once the range changes.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _autoFilterCriteria?: AutoFilterCriteria;
  /**
   * The worksheet's `<sortState>` block, preserved verbatim from a loaded file.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _sortStateXml?: string;
  /**
   * Relationships from this sheet to preserved parts this library does not model
   * — printer settings and query tables are the common cases.
   *
   * They live on the sheet rather than on the workbook because that is where
   * Excel looks for them, and they travel with the sheet's own model so that
   * reordering or renaming sheets cannot detach a part from the one that owns it.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _opaqueRels?: OpaqueRelationship[];
  /**
   * Legacy form controls other than checkboxes — buttons, list boxes, spinners, … — kept as read so a
   * rewrite carries them. Not modelled; see {@link LegacyControlModel}.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _legacyControls?: LegacyControlModel[];
  /**
   * Set when this sheet stands in for a *chartsheet* the reader could not model.
   *
   * A chartsheet holds a chart rather than a cell grid, so reading its records as rows would invent cells that do not
   * exist; the reader keeps the name and position as an empty worksheet instead, and reports the substitution. That
   * repair is fine for a caller reading the workbook and wrong for one writing it back: the chartsheet's own part is
   * preserved and still reachable, so emitting a worksheet part for the placeholder as well produced *two* parts for
   * one declared sheet — thirteen relationship targets against twelve `BrtBundleSh` records, with the sheet's
   * relationship pointing at a 319-byte empty grid instead of at the chart.
   *
   * So it holds the *path* of the part it stands for, not a boolean: the writer needs to point the sheet's
   * relationship at the real chartsheet, and a flag would only tell it not to write the wrong thing.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _chartsheetPlaceholder?: string;
  /**
   * Notes a *streaming* worksheet kept, because it releases `_rows` at `commit()`.
   *
   * `readonly unknown[]` because the element is the XLSB writer's `SheetComment` and this layer must not depend on that
   * writer. Declared here rather than reached through a cast at both ends: a rename then fails to compile instead of
   * silently producing `undefined`.
   *
   * Absent on a random-access worksheet, whose rows are still there when the package is written.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _retainedComments?: readonly unknown[];
  /**
   * Hyperlinks a streamed sheet kept, as `_retainedComments` keeps its notes.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _retainedHyperlinks?: readonly unknown[];
  /**
   * Every link of the sheet, the one place one is kept — a text or formula cell's `{ text, hyperlink }` value is built
   * from it when the cell is read (see `core/hyperlink.ts`). Absent when there are none. Read and changed through
   * `core/sheet-hyperlinks.ts` and `setCellLink`.
   * @internal
   */
  _hyperlinks?: readonly SheetHyperlink[];
  /**
   * The styled blanks a `blankCells: "collapse"` read left as rectangles instead of cells — see `core/styled-blanks`.
   *
   * Read and replaced only through {@link getStyledBlankRanges} and {@link setStyledBlankRanges}: the blanks never
   * cover a cell the sheet holds, and every edit that would put one there settles the row first
   * ({@link settleStyledBlankRow}). Absent when there are none.
   * @internal
   */
  _styledBlanks?: StyledBlankGrid;
  /**
   * The sheet's shared-formula dependents by the address of the master they name, so a write over a master finds them
   * without searching the sheet — kept by `core/cell.ts` (`noteSharedFollower`, `sharedFollowers`), which checks an
   * entry against the cell before trusting it. Absent until a cell names a master.
   * @internal
   */
  _sharedFollowers?: SharedFollowerIndex;
  /**
   * Relationship id of the drawing this sheet already pointed at, from an XLSB read.
   *
   * XLSB stores the *reference* as a binary record while the drawing itself is XML this library keeps
   * as an opaque part, so the reference is the one piece a rewrite must reproduce. Nothing else uses
   * it: the XLSX writer rebuilds the reference from the modelled drawing, and a workbook that never
   * came from XLSB does not have one.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _xlsbDrawingRelationshipId?: string;
  /**
   * Additional root namespace declarations needed by preserved worksheet XML.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _worksheetNamespaceAttributes?: Record<string, string>;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _worksheetMcIgnorable?: string;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _sortStateAutoFilterRef?: string;
  /**
   * See `WorksheetModel.keptAttributes`.
   * @internal
   */
  _keptAttributes?: KeptAttributesByTag;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _media: WorksheetImage[];
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _shapes: ShapeModel[];
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _charts: ChartHandle[];
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _sparklineGroups: SparklineGroup[];
  sheetProtection: SheetProtection | null;
  /** @deprecated Use `Table.list` or `Table.get`. Removed from the published type in 1.0. */
  tables: { [key: string]: TableData };
  /** @deprecated Use `Pivot.list`. Removed from the published type in 1.0. */
  pivotTables: PivotTable[];
  /** @deprecated Use `ConditionalFormatting.list`. Removed from the published type in 1.0. */
  conditionalFormattings: ConditionalFormattingOptions[];
  /** @deprecated Use `Form.list`. Removed from the published type in 1.0. */
  formControls: FormCheckboxData[];
  ignoredErrors: IgnoredError[];
  threadedComments: Array<{ ref: string; comment: ThreadedComment }>;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _headerRowCount?: number;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _drawing: unknown;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _watermark: WatermarkOptions | null;
  /**
   * The exact media entry created by the watermark API in overlay mode, for precise removal.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _watermarkMedia: WorksheetImage | null;

  /**
   * Optional streaming-writer hook. Present on streaming worksheet writers,
   * absent on plain record worksheets; `_commitRow` dispatches to it when set.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _commitRow?: (row: RowData) => void;
}

/**
 * Refuse something that is not a worksheet handle where one is required — `42`, `null`, `{}`, a sheet's name —
 * with an `ExcelArgumentError` naming `field`, rather than a `TypeError` from inside or a silent `undefined`.
 *
 * Called by the chokepoints every public worksheet function goes through (row and cell lookup, the attached check),
 * so it costs one property read per call: a handle carries its column-key registry, and nothing else that reaches
 * here does.
 */
export function checkWorksheet(ws: unknown, field = "ws"): asserts ws is WorksheetData {
  // `_keys`, the column-key registry, rather than the row store: the streaming reader's and writer's worksheets reach
  // the same row and column helpers, and carry one too.
  if ((ws as { _keys?: unknown } | null | undefined)?._keys === undefined) {
    throw new ExcelArgumentError(field, `${field} must be a worksheet, got ${describeHandle(ws)}.`);
  }
}

/** How a wrong handle is named in an error message. */
export function describeHandle(value: unknown): string {
  if (typeof value === "string") {
    return JSON.stringify(value);
  }
  if (value === null || (typeof value !== "object" && typeof value !== "function")) {
    return String(value);
  }
  return Array.isArray(value) ? "an array" : "an object that is not one";
}

// =============================================================================
// Sheet identity accessors
// =============================================================================

/** The sheet's name. */
export function getSheetName(ws: WorksheetData): string {
  return ws._name;
}

export function getSheetWorkbook(ws: WorksheetData): Workbook {
  return ws._workbook;
}

// =============================================================================
// Column-key registry
// =============================================================================

export function getColumnKey(ws: WorksheetData, key: string): ColumnData | undefined {
  // Own-property only: a key such as `"toString"` must not resolve against `Object.prototype`.
  return Object.hasOwn(ws._keys, key) ? ws._keys[key] : undefined;
}

export function setColumnKey(ws: WorksheetData, key: string, value: ColumnData): void {
  ws._keys[key] = value;
}

export function deleteColumnKey(ws: WorksheetData, key: string): void {
  delete ws._keys[key];
}

export function eachColumnKey(
  ws: WorksheetData,
  f: (column: ColumnData, key: string) => void
): void {
  Object.keys(ws._keys).forEach(key => f(ws._keys[key], key));
}

// =============================================================================
// Columns
// =============================================================================

/**
 * The 1-based column number for a key, a letter or a number — **without**
 * creating the column record, unlike {@link getColumn}.
 *
 * A read addressed by column reference needs the number and nothing else (the
 * cells live in the rows, not in the column record), so it resolves the
 * reference through this instead of walking through a handle: `getColumn` pads
 * `ws._columns` up to the column asked for, which moves `Column.getDefinitions`
 * and is a mutation on a read path — see `core/__tests__/read-side-effects.test.ts`.
 *
 * Unlike `getColumn` it also *validates*, so a reference that names no column
 * fails the same way whichever form it took. Without that a numeric reference is
 * the worst case of all: `0`, `-1`, `1.5` and `NaN` all index the cell array with
 * something no row can hold, so the read reports an empty column rather than a
 * bad argument.
 */
export function findColumnNumber(ws: WorksheetData, c: string | number): number {
  checkWorksheet(ws);
  if (typeof c === "string") {
    // Own-property only. `ws._keys` is a plain object, so a bare `ws._keys[c]`
    // resolves `"toString"` / `"constructor"` against `Object.prototype` and
    // yields a function, whose `.number` is `undefined` — an unreadable column
    // instead of an unknown key.
    const keyed = Object.prototype.hasOwnProperty.call(ws._keys, c) ? ws._keys[c] : undefined;
    return keyed ? keyed.number : colCache.l2n(c);
  }
  return checkColumnNumber(c);
}

/**
 * `c` when it is a column number Excel has — a whole number from 1 to 16 384 — or `ExcelColumnOutOfBoundsError`. Every
 * numeric column position goes through it before anything is read or created: a getter and a setter refuse the same
 * numbers, and a setter refuses before it has materialised a column.
 */
export function checkColumnNumber(c: unknown): number {
  if (typeof c !== "number" || !Number.isInteger(c)) {
    throw new ExcelColumnOutOfBoundsError(c as number);
  }
  // `n2l` owns the 1..16384 bound and throws `ExcelColumnOutOfBoundsError` past it,
  // so the numeric form is rejected exactly as `l2n` rejects `"XFE"`
  // rather than duplicating the limit here.
  colCache.n2l(c);
  return c;
}

/** The column record for a key, letter or number, or `undefined` when none exists. Creates nothing. */
export function findColumn(ws: WorksheetData, c: string | number): ColumnData | undefined {
  const n = findColumnNumber(ws, c);
  return ws._columns[n - 1];
}

export function getColumn(ws: WorksheetData, c: string | number): ColumnData {
  checkWorksheet(ws);
  checkWorksheetAttached(ws);
  let colNum: number;
  if (typeof c === "string") {
    // Resolved as `findColumnNumber` resolves it. A bare `ws._keys[c]` found `Object.prototype.toString` for
    // `"toString"`, so `Column.setWidth(ws, "toString", 5)` wrote a width onto a built-in function.
    const col = getColumnKey(ws, c);
    if (col) {
      return col;
    }
    colNum = colCache.l2n(c);
  } else {
    colNum = checkColumnNumber(c);
  }
  if (colNum > ws._columns.length) {
    let n = ws._columns.length + 1;
    while (n <= colNum) {
      ws._columns.push(columnCreate(ws, n++));
    }
  }
  return ws._columns[colNum - 1];
}

// =============================================================================
// Rows
// =============================================================================

export function _commitRow(ws: WorksheetData, row: RowData): void {
  // Streaming writers track committed rows via an internal offset; dispatch to the writer's own commit logic so the flat
  // `rowCommit` works on writer rows too.
  //
  // **For a plain worksheet this is deliberately a no-op, and the reason matters — it was tried as a throw.** The
  // justification here used to name the streaming *reader*, which does not call this at all, so the branch looked like a
  // silence covering a caller mistake. Refusing broke ten tests across four files, all through one shared fixture
  // builder: `__tests__/shared/test-values-sheet.ts` populates a worksheet with `cellSetValue` and `rowCommit`, and the
  // same function runs against a random-access `Worksheet` and a `Stream.WorksheetWriter`.
  //
  // That is what the no-op buys: `rowCommit` is the one call in the row-building vocabulary that only means something to
  // a streaming writer, so making it harmless elsewhere is what lets one piece of code fill either kind of sheet. A
  // caller who reaches for it on a random-access worksheet is not making a mistake — the rows are written when the
  // workbook is serialised, and committing is simply not a step there.
  if (typeof ws._commitRow === "function") {
    ws._commitRow(row);
  }
}

/**
 * The row-access a streaming worksheet writer provides, when `ws` is one.
 *
 * A writer stands in for a worksheet (it hands itself to the core factories), but it keeps only its uncommitted rows,
 * behind an offset that moves as rows are written out and that resets whenever it compacts its buffer. Indexing its
 * row array as `r - 1` therefore lands on the wrong row once anything has been committed — `Row.setHeight` on row
 * 2002 of a writer that had flushed 2000 rows set the height of a new, detached row. Every by-number row lookup goes
 * through {@link rowAt} or {@link getRow}, which ask the writer itself.
 */
function streamingRows(ws: WorksheetData):
  | {
      findRow(rowNumber: number): RowData | undefined;
      getRow(rowNumber: number): RowData;
      eachRow(
        options: { includeEmpty?: boolean } | undefined,
        callback: (row: RowData, rowNumber: number) => void
      ): void;
      _mergeMaster(range: RangeData): CellData | undefined;
      _heldRowEnd(): number;
    }
  | undefined {
  const writer = ws as unknown as { _commitRow?: unknown };
  return typeof writer._commitRow === "function" ? (writer as never) : undefined;
}

/**
 * The master cell of `merge`, which a covered slot answers with. A streaming writer keeps it after writing its row: the
 * merge's other rows may still be to come, and their slots read as it.
 */
function mergeMasterCell(ws: WorksheetData, merge: RangeData): CellData | undefined {
  return streamingRows(ws)?._mergeMaster(merge) ?? findCell(ws, merge.top, merge.left);
}

/** Row `r` of the sheet if it exists, without creating it — read correctly from a streaming writer too. */
function rowAt(ws: WorksheetData, r: number): RowData | undefined {
  const writer = streamingRows(ws);
  return writer ? writer.findRow(r) : ws._rows[r - 1];
}

export function findRow(ws: WorksheetData, r: number): RowData | undefined {
  checkWorksheet(ws);
  const row = rowAt(ws, r);
  if (row === undefined) {
    checkRowNumber(r);
  }
  return row;
}

export function findRows(
  ws: WorksheetData,
  start: number,
  length: number
): (RowData | undefined)[] {
  checkWorksheet(ws);
  if (streamingRows(ws)) {
    return Array.from({ length: Math.max(0, length) }, (_, i) => rowAt(ws, start + i));
  }
  return ws._rows.slice(start - 1, start - 1 + length);
}

/**
 * Refuse an edit to a worksheet its workbook no longer has. Writes to a removed sheet used to succeed and vanish:
 * nothing writes the sheet out any more. Reads still answer, so a caller can copy what the sheet held.
 */
export function checkWorksheetAttached(ws: WorksheetData): void {
  // Something that is not an object at all is refused as a handle; an object is left to the callers that need a full
  // worksheet (a chart on a chartsheet carries a placeholder sheet, which this must accept).
  if (typeof ws !== "object" || ws === null) {
    checkWorksheet(ws);
  }
  if (ws._removed === true) {
    throw new ExcelArgumentError(
      "worksheet",
      `Worksheet "${ws._name}" was removed from its workbook; it can no longer be edited.`
    );
  }
}

export function getRow(ws: WorksheetData, r: number): RowData {
  if ((ws as { _keys?: unknown } | null | undefined)?._keys === undefined) {
    checkWorksheet(ws);
  }
  checkWorksheetAttached(ws);
  const writer = streamingRows(ws);
  if (writer) {
    return writer.getRow(r);
  }
  let row = ws._rows[r - 1];
  if (!row) {
    checkRowNumber(r);
    row = ws._rows[r - 1] = rowCreate(ws, r);
  }
  return row;
}

/** Rows are whole numbers from 1 to 1,048,576; anything else names no row. */
export function checkRowNumber(r: number): void {
  if (!Number.isInteger(r) || r < 1 || r > 1048576) {
    throw new ExcelRowOutOfBoundsError(r, "Excel rows are whole numbers from 1 to 1048576");
  }
}

export function getRows(ws: WorksheetData, start: number, length: number): RowData[] | undefined {
  if (length < 1) {
    return undefined;
  }
  const rows: RowData[] = [];
  for (let i = start; i < start + length; i++) {
    rows.push(getRow(ws, i));
  }
  return rows;
}

export function eachRow(
  ws: WorksheetData,
  callback: (row: RowData, rowNumber: number) => void
): void;
export function eachRow(
  ws: WorksheetData,
  opt: { includeEmpty?: boolean },
  callback: (row: RowData, rowNumber: number) => void
): void;
export function eachRow(
  ws: WorksheetData,
  optOrCallback: { includeEmpty?: boolean } | ((row: RowData, rowNumber: number) => void),
  maybeCallback?: (row: RowData, rowNumber: number) => void
): void {
  checkWorksheet(ws);
  let options: { includeEmpty?: boolean } | undefined;
  let callback: (row: RowData, rowNumber: number) => void;
  if (typeof optOrCallback === "function") {
    callback = optOrCallback;
  } else {
    options = optOrCallback;
    callback = maybeCallback!;
  }
  const writer = streamingRows(ws);
  if (writer && options?.includeEmpty) {
    writer.eachRow(options, callback);
    return;
  }
  if (options && options.includeEmpty) {
    // Every row is made, as this form always made them, and handed over itself — a caller may edit it.
    const n = Math.max(ws._rows.length, sheetMergeExtent(ws)?.bottom ?? 0);
    for (let i = 1; i <= n; i++) {
      callback(getRow(ws, i), i);
    }
  } else if (sheetMergeExtent(ws) === undefined) {
    ws._rows.forEach(row => {
      if (row && rowHasValues(row)) {
        callback(row, row.number);
      }
    });
  } else {
    // A row a merge covers holds its merged cells, whether or not the sheet holds a cell for them.
    eachRowHoldingValues(ws, r => callback(rowView(ws, r)!, r));
  }
}

/**
 * The sheet's values as a **1-based**, sparse array of rows: index `r` is row `r` and, within it, index `c` is column
 * `c` — the shape the `Cell` namespace's `(row, col)` form takes. Index `0` is unused. For a 0-based dense array use
 * `Worksheet.toAoa`.
 */
export function getSheetValues(ws: WorksheetData): CellValue[][] {
  checkWorksheet(ws);
  const rows: CellValue[][] = [];
  // Through `rowView`, which answers for the slots a merge covers whether or not the sheet holds cells there.
  eachRowOrCoveredRow(ws, r => {
    rows[r] = rowValues(rowView(ws, r)!);
  });
  return rows;
}

// =============================================================================
// Cells (by coordinate)
// =============================================================================

export function findCell(ws: WorksheetData, r: number | string, c?: number): CellData | undefined {
  const address = colCache.getAddress(r, c);
  const row = rowAt(ws, address.row);
  return row ? rowFindCell(row, address.col) : undefined;
}

/**
 * The existing cell at a reference, or `undefined` — resolved the way {@link getCell} resolves it, with
 * the same errors for a malformed reference, but **without creating** anything.
 *
 * This is what a public reader resolves through. `getCell` materialises the row and the cell, so a read
 * through it widened `rowCount`, `<dimension>` and, in a styled row or column, wrote a styled empty cell
 * into the saved file (see `core/__tests__/read-side-effects.test.ts`).
 *
 * Validation matches `getCell` exactly, including its leniency: both decode the reference with
 * `colCache.getAddress`, and `getCell` validates the *decoded* address only when it has to create a cell
 * (in `cellCreate`). So this validates only on a miss, and a reference that decodes to an existing cell
 * is accepted by both — strict validation of the raw string would be a separate, wider change. The hit
 * path therefore allocates nothing and checks nothing beyond the decode.
 */
export function locateCell(
  ws: WorksheetData,
  r: number | string,
  c?: number
): CellData | undefined {
  const decoded = colCache.getAddress(r, c);
  const cell = rowAt(ws, decoded.row)?.cells[decoded.col - 1];
  if (cell === undefined || (typeof r === "string" && !isCellReferenceText(r))) {
    checkCellAddress(typeof r === "string" ? r : decoded.address, decoded);
  }
  return cell;
}

/**
 * `B7`, `$B$7`, `B$7`, `$B7`: optional `$`, letters, optional `$`, digits — and nothing after them. Letters of either
 * case: `b7` is `B7`, as Excel's UI reads it and as `colCache` decodes it.
 */
function isCellReferenceText(text: string): boolean {
  let i = text.charCodeAt(0) === 36 ? 1 : 0;
  const lettersStart = i;
  while (i < text.length && isLetter(text.charCodeAt(i))) {
    i++;
  }
  if (i === lettersStart) {
    return false;
  }
  if (text.charCodeAt(i) === 36) {
    i++;
  }
  const digitsStart = i;
  while (i < text.length && text.charCodeAt(i) >= 48 && text.charCodeAt(i) <= 57) {
    i++;
  }
  return i > digitsStart && i === text.length;
}

/**
 * A reference that names one cell of the grid — letters then digits, a row from 1 to 1,048,576 and a column from 1 to
 * 16,384. `colCache.validateAddress` checks only the shape, so `A0` and `A99999999` passed it and a reader answered
 * `null` for a cell that cannot exist.
 */
function isLetter(code: number): boolean {
  return (code >= 65 && code <= 90) || (code >= 97 && code <= 122);
}

function checkCellAddress(
  text: string,
  decoded: { address: string; row: number; col: number }
): void {
  if (!isCellReferenceText(text)) {
    throw new ExcelInvalidAddressError(
      text,
      "a cell reference is column letters then a row number, such as B7 or $B$7"
    );
  }
  colCache.validateAddress(decoded.address);
  if (
    !(decoded.row >= 1 && decoded.row <= 1048576) ||
    !(decoded.col >= 1 && decoded.col <= 16384)
  ) {
    throw new ExcelInvalidAddressError(
      text,
      "a cell reference names a row from 1 to 1048576 and a column from A to XFD"
    );
  }
}

/**
 * The fully-qualified address of a reference, validated like {@link getCell} — for a reader that answers
 * from the address alone (defined names, validation rules, an absent cell's inherited format).
 */
export function resolveAddress(ws: WorksheetData, r: number | string, c?: number): DecodedAddress {
  const decoded = colCache.getAddress(r, c);
  checkCellAddress(typeof r === "string" ? r : decoded.address, decoded);
  return { sheetName: ws._name, address: decoded.address, row: decoded.row, col: decoded.col };
}

/**
 * The number format an empty cell at `(row, col)` would have if it were
 * created — a collapsed styled blank's own, else the row's, else the column's —
 * read without creating the row, the column record or the cell. Mirrors the
 * `numFmt` precedence in `mergeCellStyle`.
 */
export function inheritedNumFmt(
  ws: WorksheetData,
  row: number,
  col: number
): Style["numFmt"] | undefined {
  const blank = findStyledBlankAt(ws, row, col);
  if (blank !== undefined) {
    return blank.style.numFmt;
  }
  const rowStyle = rowAt(ws, row)?.style;
  // A formatted row's format is the cell's whole, its number format included: the column's does not reach past it.
  if (styleHasFormat(rowStyle)) {
    return rowStyle!.numFmt || undefined;
  }
  return ws._columns[col - 1]?.style.numFmt || undefined;
}

/**
 * Give row `row` the format a file states for it. Unlike formatting it through `Row.setStyle`, no cell is made where it
 * meets a formatted column ({@link coverFormattedColumns}): the file holds the cells it has, and one it does not hold
 * shows the row's format, as Excel shows it. The readers of every format set a row's format through this.
 */
export function setRowFormatAsRead(ws: WorksheetData, row: number, style: Partial<Style>): void {
  const r = getRow(ws, row);
  settleStyledBlankRow(r);
  rowSetStyle(r, style);
}

/** {@link setRowFormatAsRead}, for a column. */
export function setColumnFormatAsRead(ws: WorksheetData, col: number, style: Partial<Style>): void {
  columnSetStyle(getColumn(ws, col), style);
}

/**
 * Give row `r` a cell wherever it meets a formatted column and has none, before the row is formatted. A cell the
 * sheet does not hold shows its row's format whole when the row has one (`mergeCellStyle`), so formatting the row
 * would otherwise hide the column's format there; Excel creates the cell, in the column's format, and formats it with
 * the row. Each such cell is a blank in the column's format, as Excel's is.
 */
export function coverFormattedColumns(r: RowData): void {
  const ws = r.worksheet as WorksheetData;
  ws._columns.forEach((column, index) => {
    if (column && r.cells[index] === undefined && styleHasFormat(column.style)) {
      rowGetCell(r, index + 1);
    }
  });
}

/** {@link coverFormattedColumns}, for a column about to be formatted and the formatted rows it meets. */
export function coverFormattedRows(c: ColumnData): void {
  const ws = c.worksheet as WorksheetData;
  ws._rows.forEach(row => {
    if (row && row.cells[c.number - 1] === undefined && styleHasFormat(row.style)) {
      rowGetCell(row, c.number);
    }
  });
}

/**
 * Every cell column `c` holds, whether or not its row has values: {@link columnEachCell} visits only the rows with
 * values, and creates the cell in each, while formatting the column has to reach a blank of its own in an empty row
 * too — one {@link coverFormattedRows} made, among them.
 */
function columnEachFormattedCell(c: ColumnData, visit: (cell: CellData) => void): void {
  const ws = c.worksheet as WorksheetData;
  // A collapsed styled blank in the column is a cell too: its row is given its cells back first, as an edit of the
  // row would.
  const extent = ws._styledBlanks?.extent();
  if (extent !== undefined) {
    for (let row = 0; row <= extent.lastRow; row++) {
      if (ws._styledBlanks?.at(row, c.number - 1) !== undefined) {
        settleStyledBlankRow(getRow(ws, row + 1));
      }
    }
  }
  ws._rows.forEach(row => {
    if (!row) {
      return;
    }
    const held = row.cells[c.number - 1];
    if (held !== undefined) {
      visit(held);
    } else if (rowHasValues(row)) {
      visit(rowGetCell(row, c.number));
    }
  });
}

/**
 * Visit each row the sheet holds from `top` to `bottom` — at the cost of the rows it holds there, not of every row
 * number; a streaming writer's, which holds only the rows it has not written, included.
 */
export function eachHeldRowIn(
  ws: WorksheetData,
  top: number,
  bottom: number,
  visit: (row: RowData) => void
): void {
  const writer = streamingRows(ws);
  const last = Math.min(bottom, writer ? writer._heldRowEnd() - 1 : ws._rows.length);
  for (let r = top; r <= last; r++) {
    const row = rowAt(ws, r);
    if (row !== undefined) {
      visit(row);
    }
  }
}

/**
 * Visit each cell the sheet holds inside `range`, row by row — at the cost of the rows it reaches and the cells they
 * hold, not of the range's area.
 */
export function eachHeldCellIn(
  ws: WorksheetData,
  range: {
    readonly top: number;
    readonly left: number;
    readonly bottom: number;
    readonly right: number;
  },
  visit: (cell: CellData, row: number, col: number) => void
): void {
  eachHeldRowIn(ws, range.top, range.bottom, row => {
    const right = Math.min(range.right, row.cells.length);
    for (let c = range.left; c <= right; c++) {
      const cell = row.cells[c - 1];
      if (cell !== undefined) {
        visit(cell, row.number, c);
      }
    }
  });
}

/**
 * Which slots of a merge of `range` hold a cell, as {@link mergeCellsOf} decides it: every slot (`everySlot`), or the
 * held cells, every slot of a row `givesWholeRow` accepts, and every slot of `formattedColumns`. `master` is the
 * master cell as {@link previewCell} answers for it — the one {@link getCell} would make, made or not.
 */
interface MergeHoldings {
  readonly collected: ReturnType<typeof collectMergeBorders>;
  readonly everySlot: boolean;
  readonly givesWholeRow: (row: RowData) => boolean;
  readonly formattedColumns: readonly number[];
}

function mergeHoldings(
  ws: WorksheetData,
  range: RangeData,
  master: CellData,
  ignoreStyle: boolean,
  wholeHeldRows: boolean,
  /** Whether the perimeter's borders are wanted when a formatted master gives every slot a cell anyway. */
  borders: boolean
): MergeHoldings {
  const { top, left, bottom, right } = range;
  const formatted = !ignoreStyle && styleHasFormat(master.style);
  // Collect perimeter borders BEFORE merge overwrites slave styles
  const collected =
    ignoreStyle || (formatted && !borders)
      ? undefined
      : collectMergeBorders(
          top,
          left,
          bottom,
          right,
          (r, c) => findCell(ws, r, c),
          (edge, visit) => eachHeldCellIn(ws, edge, visit)
        );
  const everySlot = formatted || collected !== undefined;
  // Whether a held row gives every slot of it a cell, and the columns of a format the master's style is copied over.
  const givesWholeRow = (row: RowData) =>
    wholeHeldRows || (!ignoreStyle && styleHasFormat(row.style));
  const formattedColumns: number[] = [];
  for (let c = left, last = ignoreStyle ? 0 : Math.min(right, ws._columns.length); c <= last; c++) {
    if (styleHasFormat(ws._columns[c - 1]?.style)) {
      formattedColumns.push(c);
    }
  }
  return { collected, everySlot, givesWholeRow, formattedColumns };
}

/**
 * How many cells merging `range` as `Worksheet.merge` does ({@link mergeCellsOf}, its style copied over the slots)
 * would make — the slots given a cell, less those that hold one already — without making any. For a reader that
 * refuses merges that would build more than it allows, before it builds one.
 */
export function mergeCellCount(ws: WorksheetData, range: RangeData): number {
  const { top, left, bottom, right } = range;
  const { everySlot, givesWholeRow, formattedColumns } = mergeHoldings(
    ws,
    range,
    previewCell(ws, top, left),
    false,
    false,
    false
  );
  // A whole row's slots, and a formatted column's in the rows not given whole, each counted once.
  const width = right - left + 1;
  const height = bottom - top + 1;
  let wholeRows = 0;
  let held = 0;
  let masterGiven = everySlot || formattedColumns.includes(left);
  eachHeldRowIn(ws, top, bottom, row => {
    if (everySlot || givesWholeRow(row)) {
      wholeRows++;
      masterGiven ||= row.number === top;
      for (let c = left, last = Math.min(right, row.cells.length); c <= last; c++) {
        held += row.cells[c - 1] === undefined ? 0 : 1;
      }
    } else {
      for (const c of formattedColumns) {
        held += row.cells[c - 1] === undefined ? 0 : 1;
      }
    }
  });
  const given = everySlot
    ? width * height
    : wholeRows * width + formattedColumns.length * (height - wholeRows);
  // The merge makes its master whatever else it gives a cell, so a master the slots above leave out is made too.
  const master = !masterGiven && findCell(ws, top, left) === undefined ? 1 : 0;
  return given - held + master;
}

/**
 * Give the merge of `range` the cells it holds, and return its master: the covered slots that have something of their
 * own ({@link findMergeMaster}) become its merged cells — taking the master's style unless `ignoreStyle` — and the
 * merge alone stands for the rest. The caller checks the range and records the merge.
 *
 * A slot has something of its own when the sheet holds a cell there, and — when the master's style is copied over the
 * slots — when its row or column would otherwise give it a format the master's lacks. A formatted master, or borders
 * to rebuild around the perimeter, gives every slot a style, so every one holds a cell. `wholeHeldRows` gives every
 * slot of a row the sheet holds a cell, as a streaming writer's merge always gave the rows it holds.
 * {@link mergeCellCount} says how many cells that is, before any is made.
 *
 * `keepValues` leaves a covered cell that holds a value its value, as a file read back does: a file can store one there
 * (this library writes what `Row.setValues` gave such a slot), and merging it away lost it on every read.
 */
export function mergeCellsOf(
  ws: WorksheetData,
  range: RangeData,
  options: {
    ignoreStyle?: boolean;
    wholeHeldRows?: boolean;
    keepValues?: boolean;
  } = {}
): CellData {
  const { top, left, bottom, right } = range;
  const ignoreStyle = options.ignoreStyle === true;
  // Decided before the master is made, as `mergeCellCount` decides it: making it must not add its borders to the ones
  // the perimeter is rebuilt with.
  const { collected, everySlot, givesWholeRow, formattedColumns } = mergeHoldings(
    ws,
    range,
    previewCell(ws, top, left),
    ignoreStyle,
    options.wholeHeldRows === true,
    true
  );
  const master = getCell(ws, top, left);
  // A merge turns the top-left cell into user-owned content. It must no
  // longer be treated as a derived spill ghost during cleanup/serialization.
  master._formulaGhostOwner = undefined;
  const give = (r: number, c: number) => {
    if (isMasterSlot(range, r, c)) {
      return;
    }
    const cell = getCell(ws, r, c);
    if (options.keepValues !== true || cellType(cell) === CellTypes.Null) {
      cellMerge(cell, master, ignoreStyle);
    }
  };
  if (everySlot) {
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        give(r, c);
      }
    }
  } else {
    // Over the rows the sheet holds, not every row the merge covers: one that is not held has no style or cell.
    eachHeldRowIn(ws, top, bottom, row => {
      if (givesWholeRow(row)) {
        for (let c = left; c <= right; c++) {
          give(row.number, c);
        }
      } else {
        for (let c = left, last = Math.min(right, row.cells.length); c <= last; c++) {
          if (row.cells[c - 1] !== undefined) {
            give(row.number, c);
          }
        }
      }
    });
    for (const c of formattedColumns) {
      for (let r = top; r <= bottom; r++) {
        give(r, c);
      }
    }
  }
  // Reconstruct position-aware borders (like Excel):
  // outer borders survive, inner borders are cleared.
  if (collected) {
    applyMergeBorders(top, left, bottom, right, collected, (r, c) => getCell(ws, r, c));
  }
  return master;
}

/**
 * The master of the merge covering `(r, c)` when that slot is one of the merge's covered cells, not its master — or
 * `undefined`.
 *
 * **A covered slot holds a cell only when it has something of its own** — a record the file wrote for it, a style it
 * was given. Otherwise the merge alone stands for it, so a merge costs one record however much of the sheet it covers
 * (a whole-sheet merge used to make seventeen billion cells). Every reader asks the merge about a slot the sheet holds
 * no cell for and answers as for the merged cell it would have been, and a cell made there is made merged.
 *
 * A streaming writer does the same, and a streaming reader's sheet keeps no merges, so has nothing to answer here
 * ({@link sheetMerges}).
 */
export function findMergeMaster(ws: WorksheetData, r: number, c: number): CellData | undefined {
  const merges = sheetMerges(ws);
  if (merges === undefined) {
    return undefined;
  }
  // Every cell made asks this, on a sheet that has no merges as much as on one that has: answer that from the extent.
  const extent = mergeExtent(merges);
  if (extent === undefined || r > extent.bottom || c > extent.right) {
    return undefined;
  }
  const merge = findMergeAt(merges, r, c);
  if (merge === undefined || isMasterSlot(merge.range, r, c)) {
    return undefined;
  }
  return mergeMasterCell(ws, merge.range);
}

/**
 * The cell {@link getCell} would return, without attaching anything to the sheet: the existing cell, or a
 * new one built from the row's and column's styles exactly as {@link getCell} would build it — or from a
 * collapsed styled blank's, as settling its row would, and merged as a covered slot is ({@link findMergeMaster}) —
 * but held by nothing. For a reader that must answer as for a materialised cell and may not change the sheet.
 */
export function previewCell(ws: WorksheetData, r: number | string, c?: number): CellData {
  const address = colCache.getAddress(r, c);
  const row = rowAt(ws, address.row);
  const existing = row?.cells[address.col - 1];
  if (existing !== undefined) {
    return existing;
  }
  return detachedCell(
    ws,
    row ?? rowCreate(ws, address.row),
    address.col,
    findMergeMaster(ws, address.row, address.col)
  );
}

/** A new cell at column `col` of `row` as {@link previewCell} builds it, merged to `master` when there is one. */
function detachedCell(
  ws: WorksheetData,
  row: RowData,
  col: number,
  master: CellData | undefined
): CellData {
  const address = colCache.encodeAddress(row.number, col);
  const cell = cellCreate(row, ws._columns[col - 1] ?? columnCreate(ws, col), address);
  const blank = findStyledBlankAt(ws, row.number, col);
  if (blank !== undefined) {
    cellSetModel(cell, { address, type: CellTypes.Null, style: blank.style });
  }
  if (master !== undefined) {
    cellShowMerged(cell, master);
  }
  return cell;
}

/**
 * The merges that reach row `r`, ordered by first column — for a reader of the row, which answers for their covered
 * slots ({@link findMergeMaster}).
 */
export function mergesOnRowOf(ws: WorksheetData, r: number): readonly RangeData[] {
  const merges = sheetMerges(ws);
  if (merges === undefined) {
    return [];
  }
  const extent = mergeExtent(merges);
  return extent === undefined || r > extent.bottom ? [] : mergesOnRow(merges, r);
}

/** The last row and column the sheet's merges reach, or `undefined` — see {@link mergesOnRowOf}. */
export function sheetMergeExtent(ws: WorksheetData): { bottom: number; right: number } | undefined {
  const merges = sheetMerges(ws);
  return merges === undefined ? undefined : mergeExtent(merges);
}

/**
 * Row `r` as a reader sees it: the row itself when no merge reaches it, otherwise a copy whose cells are the row's
 * own with every covered slot it holds no cell for answered by a preview of its merged cell — or `undefined` when there
 * is neither row nor merge. The copy is held by nothing; the row is changed through the sheet.
 *
 * It builds a cell for every covered slot of the row, so it is for a reader that visits the row's cells; a reader
 * that asks about a few uses {@link heldCellAt}.
 */
export function rowView(ws: WorksheetData, r: number): RowData | undefined {
  const row = rowAt(ws, r);
  const merges = mergesOnRowOf(ws, r);
  if (merges.length === 0) {
    return row;
  }
  const base = row ?? rowCreate(ws, r);
  const cells = base.cells.slice();
  for (const merge of merges) {
    const master = mergeMasterCell(ws, merge);
    for (let c = merge.left; c <= merge.right; c++) {
      if (cells[c - 1] === undefined && !isMasterSlot(merge, r, c)) {
        cells[c - 1] = detachedCell(ws, base, c, master);
      }
    }
  }
  return { ...base, cells };
}

/**
 * The cell at `(r, c)` a reader answers for — the sheet's own, or a preview of a covered slot's merged cell — given
 * the row and the merges on it ({@link mergesOnRowOf}), so a reader of many cells of a row looks them up once.
 */
export function heldCellAt(
  ws: WorksheetData,
  row: RowData | undefined,
  merges: readonly RangeData[],
  r: number,
  c: number
): CellData | undefined {
  const cell = row?.cells[c - 1];
  if (cell !== undefined || merges.length === 0) {
    return cell;
  }
  const merge = merges.find(m => m.left <= c && m.right >= c);
  if (merge === undefined || isMasterSlot(merge, r, c)) {
    return undefined;
  }
  return detachedCell(ws, row ?? rowCreate(ws, r), c, mergeMasterCell(ws, merge));
}

/** Whether row `r` holds a value — a cell of its own that does, or a slot a merge covers. */
export function rowHoldsValues(ws: WorksheetData, r: number): boolean {
  const row = rowAt(ws, r);
  return (
    (row !== undefined && rowHasValues(row)) ||
    mergesOnRowOf(ws, r).some(m => {
      const rows = coveredRowsOf(m);
      return rows !== undefined && r >= rows[0];
    })
  );
}

/**
 * Visit, in order, the number of each row that holds a value ({@link rowHoldsValues}) — at the cost of the rows the sheet
 * holds and the rows its merges cover, not of every row number up to the last.
 */
export function eachRowHoldingValues(ws: WorksheetData, visit: (rowNumber: number) => void): void {
  eachRowAndCoveredRow(ws, row => rowHasValues(row), visit);
}

/**
 * Visit, in order, the number of each row the sheet holds and each row a merge covers a slot of ({@link rowView} answers
 * for both) — the rows a reader of the whole sheet reads.
 */
export function eachRowOrCoveredRow(ws: WorksheetData, visit: (rowNumber: number) => void): void {
  eachRowAndCoveredRow(ws, () => true, visit);
}

function eachRowAndCoveredRow(
  ws: WorksheetData,
  keep: (row: RowData) => boolean,
  visit: (rowNumber: number) => void
): void {
  const own: number[] = [];
  ws._rows.forEach(row => {
    if (row && keep(row)) {
      own.push(row.number);
    }
  });
  let i = 0;
  for (const [first, last] of coveredRowSpans(ws)) {
    while (i < own.length && own[i] < first) {
      visit(own[i++]);
    }
    for (let r = first; r <= last; r++) {
      visit(r);
    }
    while (i < own.length && own[i] <= last) {
      i++;
    }
  }
  while (i < own.length) {
    visit(own[i++]);
  }
}

/** The rows in which a merge covers a slot besides its master, as sorted, disjoint `[first, last]` spans. */
function coveredRowSpans(ws: WorksheetData): [number, number][] {
  const merges = sheetMerges(ws);
  if (merges === undefined || mergeExtent(merges) === undefined) {
    return [];
  }
  const spans = Object.values(merges)
    .map(merge => coveredRowsOf(merge))
    .filter(span => span !== undefined)
    .sort((a, b) => a[0] - b[0]);
  const joined: [number, number][] = [];
  for (const span of spans) {
    const previous = joined[joined.length - 1];
    if (previous !== undefined && span[0] <= previous[1] + 1) {
      previous[1] = Math.max(previous[1], span[1]);
    } else {
      joined.push(span);
    }
  }
  return joined;
}

/**
 * The cell at a reference a reader answers for: the existing cell, a preview of a covered slot's merged cell
 * ({@link findMergeMaster}), or `undefined`. Resolved and validated as {@link locateCell} resolves it; never creates.
 */
export function readCell(ws: WorksheetData, r: number | string, c?: number): CellData | undefined {
  const cell = locateCell(ws, r, c);
  if (cell !== undefined) {
    return cell;
  }
  const address = colCache.getAddress(r, c);
  const master = findMergeMaster(ws, address.row, address.col);
  return master === undefined
    ? undefined
    : detachedCell(ws, rowAt(ws, address.row) ?? rowCreate(ws, address.row), address.col, master);
}

export function getCell(ws: WorksheetData, r: number | string, c?: number): CellData {
  const address = colCache.getAddress(r, c);
  const existing = rowAt(ws, address.row)?.cells[address.col - 1];
  if (existing !== undefined && (typeof r !== "string" || isCellReferenceText(r))) {
    checkWorksheetAttached(ws);
    return existing;
  }
  // Validated on a miss only, like `locateCell`: a malformed reference ("1A", "A0") decodes to no cell, and
  // creating one used to fail deep inside with "A Cell needs a Row" instead of naming the address.
  checkCellAddress(typeof r === "string" ? r : address.address, address);
  const row = getRow(ws, address.row);
  return rowGetCellEx(row, address);
}

// =============================================================================
// Styled blanks a collapsed read left as rectangles
// =============================================================================

/**
 * The rectangles of styled blanks the sheet holds instead of cells, from a `blankCells: "collapse"` read.
 *
 * **They are part of the sheet, not a note about the file it came from.** A cell inside one is a cell with a format and
 * no value, exactly as `"keep"` would have read it; it just has no object yet. So every reader of a cell's format asks
 * the rectangles about a cell the sheet does not hold, and every edit that would give such a cell an object — or move,
 * restyle or replace the cells of its row — settles the row first, turning its part of each rectangle back into cells.
 * After that the row is an ordinary row and the edit does what it does under `"keep"`, which is the whole contract:
 * editing a collapsed sheet must not tell it apart from one read with `"keep"`.
 */
export function getStyledBlankRanges(
  ws: WorksheetData
): readonly StyledBlankRangeModel[] | undefined {
  const grid = ws._styledBlanks;
  return grid === undefined || grid.isEmpty() ? undefined : grid.ranges();
}

/** Replace the sheet's rectangles. Nothing is checked against the cells: a caller handing these over owns that. */
export function setStyledBlankRanges(
  ws: WorksheetData,
  ranges: readonly StyledBlankRangeModel[] | undefined
): void {
  ws._styledBlanks =
    ranges === undefined || ranges.length === 0 ? undefined : StyledBlankGrid.from(ranges);
}

/** The styled blank run covering a cell the sheet does not hold (1-based), or `undefined`. */
export function findStyledBlankAt(
  ws: WorksheetData,
  row: number,
  col: number
): StyledBlankRun | undefined {
  return ws._styledBlanks?.at(row - 1, col - 1);
}

/** Whether row `r` (1-based) holds a collapsed styled blank — between columns `left` and `right`, if given. */
export function hasStyledBlankInRow(
  ws: WorksheetData,
  r: number,
  left = 1,
  right = Number.MAX_SAFE_INTEGER
): boolean {
  return (
    ws._styledBlanks
      ?.runsAt(r - 1)
      .some(run => run.firstColumn <= right - 1 && run.lastColumn >= left - 1) ?? false
  );
}

/** The last column (1-based) of row `r` that holds a cell, a collapsed styled blank among them, or 0. */
export function lastCellColumn(ws: WorksheetData, r: number): number {
  const cells = rowAt(ws, r)?.cells ?? [];
  let last = cells.length;
  while (last > 0 && cells[last - 1] === undefined) {
    last--;
  }
  const runs = ws._styledBlanks?.runsAt(r - 1) ?? [];
  return runs.length === 0 ? last : Math.max(last, runs[runs.length - 1]!.lastColumn + 1);
}

/** The last row and column (1-based) a collapsed styled blank reaches, or `undefined`. */
export function styledBlankExtent(
  ws: WorksheetData
): { readonly lastRow: number; readonly lastCol: number } | undefined {
  const extent = ws._styledBlanks?.extent();
  return extent === undefined
    ? undefined
    : { lastRow: extent.lastRow + 1, lastCol: extent.lastColumn + 1 };
}

/**
 * Give a row's styled blanks their cells back, taking the row out of the grid — see {@link getStyledBlankRanges}.
 *
 * Each cell is built as the reader builds a styled blank it keeps, sharing the run's style, so the row is the row
 * `"keep"` would have read. Cheap when there is nothing to do, which is the hot path that calls it: creating a cell.
 */
export function settleStyledBlankRow(r: RowData): void {
  const grid = (r.worksheet as WorksheetData)._styledBlanks;
  if (grid === undefined) {
    return;
  }
  const runs = grid.takeRow(r.number - 1);
  for (const run of runs) {
    for (let col = run.firstColumn + 1; col <= run.lastColumn + 1; col++) {
      if (r.cells[col - 1] !== undefined) {
        continue;
      }
      const address = colCache.encodeAddress(r.number, col);
      const cell = cellCreate(r, getColumn(r.worksheet, col), address);
      cellSetModel(cell, { address, type: CellTypes.Null, style: run.style });
      r.cells[col - 1] = cell;
      joinCoveringMerge(r.worksheet, cell, r.number, col);
    }
  }
}

/**
 * Run a row or column splice's cell moves, and move the styled blanks with them.
 *
 * The blanks are taken off the sheet while the cells move — the moves create cells, and settling a row against blanks
 * that have not moved yet would put the wrong row's format into it — and put back moved, as `StyledBlankGrid.splice`
 * moves them, once the cells are in place. `start` is 1-based, as the splice's is.
 */
export function moveStyledBlankLines(
  ws: WorksheetData,
  axis: "row" | "column",
  start: number,
  deleted: number,
  inserted: number,
  move: () => void
): void {
  const grid = ws._styledBlanks;
  if (grid === undefined) {
    move();
    return;
  }
  ws._styledBlanks = undefined;
  try {
    move();
  } finally {
    grid.splice(axis, start - 1, deleted, inserted, axis === "row" ? 1048575 : 16383);
    ws._styledBlanks = grid.isEmpty() ? undefined : grid;
  }
}

/**
 * The normalised bounds of a bounded range on `ws`, refused as {@link getRangeValues} documents. `site` prefixes the
 * public call and names the parameter, for a caller that has one.
 */
export function resolveRangeBounds(
  ws: WorksheetData,
  range: string | RangeData,
  site?: { where: string; field: string }
): { top: number; left: number; bottom: number; right: number } {
  checkWorksheet(ws);
  const r = typeof range === "string" ? rangeCreate(range) : range;

  const bounds = [r.top, r.left, r.bottom, r.right];
  const decoded = bounds.every(n => Number.isInteger(n));
  const set = decoded && bounds.every(n => n >= 1);
  // `rangeTl`/`rangeToString` coerce 0 and NaN bounds to 1, so an unusable range
  // would render as a plausible-looking "A1:A1". Describe the raw bounds instead.
  const label =
    typeof range === "string"
      ? range
      : set
        ? rangeRange(r)
        : `{ top: ${r.top}, left: ${r.left}, bottom: ${r.bottom}, right: ${r.right} }`;

  if (!decoded) {
    // `colCache.decodeAddress` yields `undefined` for a missing row or column,
    // which `rangeCreate` turns into a NaN bound. That covers both unbounded
    // references ("A:A", "1:5") and strings it cannot decode at all.
    throw new ExcelInvalidAddressError(
      label,
      'expected a bounded A1 range like "G7:H19" — whole-column and whole-row references have no bounds to read',
      site
    );
  }
  if (!set) {
    // All-zero is `rangeCreate`'s unset sentinel — e.g. `Range.create()`, or the
    // dimensions of a sheet with no cells. Reading it as "A1" would hide the bug.
    throw new ExcelInvalidAddressError(
      label,
      "range bounds must be 1-based row and column numbers; this range is unset or empty",
      site
    );
  }
  if (r.sheetName) {
    const sheetName = getSheetName(ws);
    if (sheetNameKey(r.sheetName) !== sheetNameKey(sheetName)) {
      throw new ExcelError(
        `${site ? `${site.where}: ` : ""}Range "${label}" refers to worksheet "${r.sheetName}" but was read from worksheet "${sheetName}"`
      );
    }
  }

  // `rangeCreate` normalises reversed corners, but `RangeData` is a plain record
  // a caller can hand-build, so normalise here too rather than deriving a
  // negative height and failing inside `new Array()`.
  const top = Math.min(r.top, r.bottom);
  const bottom = Math.max(r.top, r.bottom);
  const left = Math.min(r.left, r.right);
  const right = Math.max(r.left, r.right);
  return { top, left, bottom, right };
}

/**
 * Read every cell value in a rectangular range as a row-major matrix.
 *
 * The result is always exactly `bottom - top + 1` rows by `right - left + 1`
 * columns — blank rows and columns are never dropped, so `result[r][c]` maps
 * positionally onto the requested range regardless of how sparse the sheet is.
 * Cells that do not exist read as `null`.
 *
 * Unlike {@link getCell}, this never materialises rows or cells, so reading a
 * range leaves the worksheet (and everything derived from it — `rowCount`,
 * `columnCount`, memory footprint) untouched.
 *
 * Values carry the same semantics as a single {@link cellGetValue}: formula
 * cells yield a `FormulaValueData` record rather than the cached result, dates
 * yield `Date`, rich text and hyperlinks yield their object forms. Every cell of
 * a merged region yields the master cell's value.
 *
 * @param ws - Worksheet to read from.
 * @param range - An A1 range (`"G7:H19"`), a single address (`"G7"`), or a
 *   {@link RangeData} handle. Reversed corners are normalised, including on a
 *   hand-built handle. An optional sheet qualifier must name `ws` (compared
 *   case-insensitively, as Excel does).
 * @throws {ExcelInvalidAddressError} If the range cannot be decoded, is unbounded
 *   (`"A:A"`, `"1:5"`), or is unset — including the dimensions of a sheet that
 *   has no cells.
 * @throws {ExcelError} If the range is qualified with a different worksheet.
 */
export function getRangeValues(ws: WorksheetData, range: string | RangeData): CellValue[][] {
  const { top, left, bottom, right } = resolveRangeBounds(ws, range);

  const width = right - left + 1;
  const result: CellValue[][] = new Array(bottom - top + 1);

  for (let row = top; row <= bottom; row++) {
    const rowData: CellValue[] = new Array(width);
    const rowHandle = findRow(ws, row);
    const merges = mergesOnRowOf(ws, row);
    for (let col = left; col <= right; col++) {
      const cell = heldCellAt(ws, rowHandle, merges, row, col);
      rowData[col - left] = cell ? cellReadValue(cell) : null;
    }
    result[row - top] = rowData;
  }

  return result;
}

// =============================================================================
// Row cell access (need the worksheet container to resolve columns)
// =============================================================================

export function rowGetCellEx(r: RowData, address: DecodedAddress, joinMerge = true): CellData {
  let cell = r.cells[address.col - 1];
  if (!cell) {
    // A cell inside a collapsed styled blank is not new: it is given back with its row — see `settleStyledBlankRow`.
    if ((r.worksheet as WorksheetData)._styledBlanks !== undefined) {
      settleStyledBlankRow(r);
      cell = r.cells[address.col - 1];
      if (cell) {
        return cell;
      }
    }
    const column = getColumn(r.worksheet, address.col);
    cell = cellCreate(r, column, address.address);
    r.cells[address.col - 1] = cell;
    if (joinMerge) {
      joinCoveringMerge(r.worksheet, cell, address.row, address.col);
    }
  }
  return cell;
}

/** A cell just made at `(row, col)` joins the merge covering that slot, as the cell held there would have been. */
function joinCoveringMerge(ws: WorksheetData, cell: CellData, row: number, col: number): void {
  const master = findMergeMaster(ws, row, col);
  if (master !== undefined) {
    cellMerge(cell, master, true);
  }
}

export function rowGetCell(r: RowData, col: string | number): CellData {
  let colNum: number;
  if (typeof col === "string") {
    const column = getColumnKey(r.worksheet, col);
    colNum = column ? column.number : colCache.l2n(col);
  } else {
    colNum = col;
  }
  return (
    r.cells[colNum - 1] ||
    rowGetCellEx(r, {
      address: colCache.encodeAddress(r.number, colNum),
      row: r.number,
      col: colNum
    })
  );
}

export function rowSetValues(r: RowData, value: RowValues): void {
  // Every cell of the row is replaced, so a shared formula whose master it held leaves its dependents their own
  // formulas, as `cellSetValue` does — unless the value now there declares the same fill again, which is only known once
  // the new values are laid out. The dependents are found first, while the old masters still hold their formulas.
  const fills: Array<{ col: number; fill: SharedFill }> = [];
  for (const cell of r.cells) {
    const fill = cell === undefined ? undefined : cellFindSharedFill(cell);
    if (fill !== undefined) {
      fills.push({ col: cell!.column.number, fill });
    }
  }
  rowReplaceValues(r, value);
  for (const { col, fill } of fills) {
    const next = r.cells[col - 1];
    detachSharedFill(fill, next === undefined ? undefined : cellStoredValue(next));
  }
}

/**
 * Give row `r` the values `value` holds and nothing else. {@link rowSetValues} and the structural edits write rows by
 * it; the one detaches the fills of the cells it replaces itself, the other has already planned every shared formula
 * the rows it moves hold. Each value goes into a cell the row has just dropped, which names no dependent — a slot a
 * merge covers included, where a value is the slot's own rather than a write over the merge's first cell.
 */
export function rowReplaceValues(r: RowData, value: RowValues): void {
  const ws = r.worksheet as WorksheetData;
  r.cells = [];
  // The first cell of each merge the row starts is made anew with the others, and the merge's cells are pointed at it:
  // they named the cell just dropped, so they went on reading its old value while the row showed the new one.
  const masters = mergesOnRowOf(ws, r.number).filter(merge => merge.top === r.number);
  for (const merge of masters) {
    rowGetCellEx(
      r,
      { address: colCache.encodeAddress(r.number, merge.left), row: r.number, col: merge.left },
      false
    );
  }
  eachRowValue(ws, value, (col, item) => {
    const address = { address: colCache.encodeAddress(r.number, col), row: r.number, col };
    // A value given to a slot a merge covers is that slot's own, as a replaced row's values always were — not a write
    // over the merge's first cell. An empty one leaves the slot to the merge: it reads as the merged cell it is.
    if (item === null && findMergeMaster(ws, r.number, col) !== undefined) {
      rowGetCellEx(r, address);
      return;
    }
    cellSetValue(rowGetCellEx(r, address, false), item as CellValue);
  });
  for (const merge of masters) {
    const master = r.cells[merge.left - 1]!;
    eachHeldCellIn(ws, merge, (cell, row, col) => {
      if (!isMasterSlot(merge, row, col) && cellType(cell) === CellTypes.Merge) {
        cellMerge(cell, master, true);
      }
    });
  }
}

/**
 * Where each value of one row's `value` goes in a row of `ws`: its column, and the index or column key it was found
 * under. A list is by column ({@link listOffset}) and an object by column key; `undefined` is skipped.
 * {@link rowReplaceValues} writes by it, and {@link checkSharedFormulaRows} reads it, so the two cannot place a value
 * differently.
 */
export function eachRowValue(
  ws: WorksheetData,
  value: RowValues,
  visit: (col: number, item: unknown, key: number | string) => void
): void {
  if (!value) {
    // empty row
  } else if (value instanceof Array) {
    const offset = listOffset(value);
    value.forEach((item, index) => {
      if (item !== undefined) {
        visit(index + offset, item, index);
      }
    });
  } else {
    // `RowObject` is `object` so that plain interfaces are accepted without a
    // cast at every call site; key lookup is read-only, hence the local widening.
    const keyed = value as Record<string, unknown>;
    eachColumnKey(ws, (column: ColumnData, key: string) => {
      const resolved = resolveColumnKeyValue(keyed, key);
      if (resolved !== undefined) {
        visit(column.number, resolved, key);
      }
    });
  }
}

/**
 * `checkSharedFormulaWrites` for `rows`, written into consecutive rows from `first` — `argumentOf(i)` naming the
 * argument that holds row `i`, and each value named as `argument[index]` or `argument.key`. `fieldIndex` maps a list's
 * index back to the caller's, for a list re-numbered before it is laid out (`{ base }`).
 */
export function checkSharedFormulaRows(
  ws: WorksheetData,
  where: string,
  first: number,
  rows: readonly RowValues[],
  argumentOf: (index: number) => string,
  options: { after?: CellAfterCall; fieldIndex?: (index: number) => number } = {}
): void {
  const { after, fieldIndex = (index: number) => index } = options;
  checkSharedFormulaWrites(ws, { where, values: rows, depth: 2, after }, write =>
    rows.forEach((value, i) => {
      const argument = argumentOf(i);
      eachRowValue(ws, value, (col, item, key) =>
        write(
          first + i,
          col,
          item,
          typeof key === "number" ? `${argument}[${fieldIndex(key)}]` : `${argument}.${key}`
        )
      );
    })
  );
}

// =============================================================================
// Column cell access (need the worksheet container)
// =============================================================================

export function columnSetKey(c: ColumnData, value: string | undefined): void {
  const existing = c.key && getColumnKey(c.worksheet, c.key);
  if (existing === c) {
    deleteColumnKey(c.worksheet, c.key!);
  }
  c.key = value;
  if (value) {
    setColumnKey(c.worksheet, value, c);
  }
}

export function columnEachCell(
  c: ColumnData,
  optOrCallback: { includeEmpty?: boolean } | ((cell: CellData, rowNumber: number) => void),
  maybeCallback?: (cell: CellData, rowNumber: number) => void
): void {
  let options: { includeEmpty?: boolean } | undefined;
  let callback: (cell: CellData, rowNumber: number) => void;
  if (typeof optOrCallback === "function") {
    callback = optOrCallback;
  } else {
    options = optOrCallback;
    callback = maybeCallback!;
  }
  const colNumber = c.number;
  // The row itself, not a reader's view of it (`rowView`): this form hands out the cells, made where they are absent.
  eachRow(c.worksheet, options ?? {}, (_row: RowData, rowNumber: number) => {
    callback(rowGetCell(getRow(c.worksheet, rowNumber), colNumber), rowNumber);
  });
}

export function columnValues(c: ColumnData): CellValue[] {
  return columnValuesAt(c.worksheet, c.number);
}

/**
 * The values down a column, addressed by column number rather than by a handle —
 * so a caller holding only a reference does not have to materialise the column
 * record to read through it.
 *
 * `base` is the index row 1 lands on: `1` keys the array by row number and
 * leaves an empty leading slot (what `Column.getValues(ws, c, { base: 1 })` returns), `0` makes it a
 * plain array (`Column.getValues`). Either way an empty cell is a hole.
 */
export function columnValuesAt(ws: WorksheetData, colNumber: number, base: 0 | 1 = 1): CellValue[] {
  checkWorksheet(ws);
  const v: CellValue[] = [];
  // Deliberately not via `columnEachCell`: its callback signature demands a
  // `CellData`, so it materialises a cell on every row of the column. This is a
  // getter, so walk the rows non-destructively instead.
  const rows = ws._rows;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row) {
      continue;
    }
    const cell = rowFindCell(row, colNumber);
    if (cell && cellType(cell) !== Enums.ValueType.Null) {
      v[row.number - 1 + base] = cellReadValue(cell);
    }
  }
  // The covered slots in the column that hold no cell answer as their merged cells do.
  for (const { merge, rows } of coveredRowsInColumn(ws, colNumber)) {
    const master = mergeMasterCell(ws, merge);
    const value = master === undefined ? null : cellReadValue(master);
    for (let r = rows[0]; r <= rows[1]; r++) {
      if (rowAt(ws, r)?.cells[colNumber - 1] === undefined) {
        v[r - 1 + base] = value;
      }
    }
  }
  return v;
}

/** Visit each column in which a merge covers a slot besides its master, once for each merge that does. */
export function eachMergeCoveredColumn(ws: WorksheetData, visit: (col: number) => void): void {
  for (const merge of Object.values(sheetMerges(ws) ?? {})) {
    for (let c = merge.left; c <= merge.right; c++) {
      if (coveredRowsOf(merge, c) !== undefined) {
        visit(c);
      }
    }
  }
}

/**
 * The merges reaching column `col` that cover a slot of it besides their masters, each with the rows, as
 * `[first, last]`, it covers there: a covered slot holds its merged cell whether or not the sheet holds one there
 * ({@link findMergeMaster}).
 */
export function coveredRowsInColumn(
  ws: WorksheetData,
  col: number
): { merge: RangeData; rows: [number, number] }[] {
  const merges = sheetMerges(ws);
  const found: { merge: RangeData; rows: [number, number] }[] = [];
  if (merges === undefined || col > (mergeExtent(merges)?.right ?? 0)) {
    return found;
  }
  for (const merge of Object.values(merges)) {
    const rows = merge.left <= col && merge.right >= col ? coveredRowsOf(merge, col) : undefined;
    if (rows !== undefined) {
      found.push({ merge, rows });
    }
  }
  return found;
}

/**
 * Write values down a column, addressed by column number.
 *
 * The array is read as **1-based by row number** when index 0 is a hole — the
 * shape {@link columnValuesAt} hands back, so a read round-trips — and as
 * 0-based when index 0 is present, so a plain array starts at row 1. The two
 * cannot be told apart when a 0-based array's first slot is *also* a hole; that
 * ambiguity is inherent to the protocol, and `rowSetValues` shares it.
 *
 * Only the indices the array actually carries are written: unlike
 * `rowSetValues`, which resets the row, this leaves every other cell in the
 * column alone.
 */
export function columnSetValuesAt(
  ws: WorksheetData,
  colNumber: number,
  v: readonly CellValueInput[]
): void {
  if (!v) {
    return;
  }
  const offset = listOffset(v);
  v.forEach((value, index) => {
    cellSetValue(getCell(ws, index + offset, colNumber), value);
  });
}

// =============================================================================
// Column creation / defn application (needs container ops via columnSetKey /
// columnSetHeader, so it lives in the core layer above column.ts)
// =============================================================================

const DEFAULT_COLUMN_WIDTH = 9;

function applyDefn(c: ColumnData, value: ColumnDefn | undefined): void {
  if (value) {
    columnSetKey(c, value.key);
    c.width = value.width !== undefined ? value.width : DEFAULT_COLUMN_WIDTH;
    c.outlineLevel = value.outlineLevel;
    c.style = value.style ? ((copyStyle(value.style) as Partial<Style>) ?? {}) : {};
    // headers must be set after style
    columnSetHeader(c, value.header);
    c.hidden = !!value.hidden;
    c.bestFit = value.bestFit;
  } else {
    c.header = undefined;
    c.key = undefined;
    c.width = undefined;
    c.style = {};
    c.outlineLevel = 0;
    c.bestFit = undefined;
  }
}

export function columnCreate(
  worksheet: WorksheetData,
  number: number,
  defn?: ColumnDefn | false
): ColumnData {
  const c: ColumnData = { worksheet, number, style: {} };
  if (defn !== false) {
    applyDefn(c, defn ?? undefined);
  }
  return c;
}

export function columnSetDefn(c: ColumnData, value: ColumnDefn | undefined): void {
  applyDefn(c, value);
}

export function columnSetHeader(c: ColumnData, value: ColumnHeaderValue | undefined): void {
  if (value !== undefined) {
    c.header = value;
    const ws = c.worksheet;
    const headers = columnHeaders(c);
    headers.forEach((cellValue, index) => {
      cellSetValue(getCell(ws, index + 1, c.number), cellValue as never);
    });
  } else {
    c.header = undefined;
  }
}

export function columnFromModel(worksheet: WorksheetData, cols: ColumnModel[]): ColumnData[] {
  const columns: ColumnData[] = [];
  let count = 1;
  let index = 0;
  // **The last range to cover a column describes it**, as Excel applies them. Sorting by `min` and skipping each
  // column already filled let the first one win instead, so `A:D` followed by a hidden `B:C` read B and C as visible.
  cols = resolveColumnRanges(cols ?? []);
  while (index < cols.length) {
    const col = cols[index++];
    while (count < col.min) {
      columns.push(columnCreate(worksheet, count++));
    }
    while (count <= col.max) {
      const column = columnCreate(worksheet, count++, col);
      // As read: a definition's default width is for columns a caller declares, and a column the file gave no width
      // keeps none — written back, the default became a width the author had chosen.
      column.width = col.width;
      if (col.customWidth !== undefined) {
        column.customWidth = col.customWidth;
      }
      column._collapsed = col.collapsed;
      column._keptAttributes = (col as { [KEPT_ATTRIBUTES_KEY]?: KeptAttributesByTag })[
        KEPT_ATTRIBUTES_KEY
      ];
      columns.push(column);
    }
  }
  return columns;
}

// =============================================================================
// Column style setters (propagate to every cell in the column -> need
// container iteration, so they live in the core layer)
// =============================================================================

export function columnSetNumFmt(c: ColumnData, value: string | NumFmt | undefined): void {
  setFacet(c.style, "numFmt", value);
  columnEachFormattedCell(c, cell => {
    cellSetNumFmt(cell, value);
  });
}

export function columnSetFont(c: ColumnData, value: Partial<Font> | undefined): void {
  c.style.font = value;
  invalidateSharedCellStyle(c.style);
  // One snapshot for the whole column, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(c.style, "font");
  columnEachFormattedCell(c, cell => {
    setFacetShared(cell, "font", shared);
  });
}

export function columnSetAlignment(c: ColumnData, value: Partial<Alignment> | undefined): void {
  c.style.alignment = value;
  invalidateSharedCellStyle(c.style);
  // One snapshot for the whole column, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(c.style, "alignment");
  columnEachFormattedCell(c, cell => {
    setFacetShared(cell, "alignment", shared);
  });
}

export function columnSetProtection(c: ColumnData, value: Partial<Protection> | undefined): void {
  c.style.protection = value;
  invalidateSharedCellStyle(c.style);
  // One snapshot for the whole column, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(c.style, "protection");
  columnEachFormattedCell(c, cell => {
    setFacetShared(cell, "protection", shared);
  });
}

export function columnSetBorder(c: ColumnData, value: Partial<Borders> | undefined): void {
  c.style.border = value;
  invalidateSharedCellStyle(c.style);
  // One snapshot for the whole column, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(c.style, "border");
  columnEachFormattedCell(c, cell => {
    setFacetShared(cell, "border", shared);
  });
}

export function columnSetFill(c: ColumnData, value: Fill | undefined): void {
  c.style.fill = value;
  invalidateSharedCellStyle(c.style);
  // One snapshot for the whole column, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(c.style, "fill");
  columnEachFormattedCell(c, cell => {
    setFacetShared(cell, "fill", shared);
  });
}

/**
 * Merge a partial style into the column, propagating it to every existing cell in the column — see
 * {@link ownerSetStyle}. Only what `style` states is applied; omitted facets are left untouched.
 */
export function columnSetStyle(c: ColumnData, style: Partial<Style>): void {
  ownerSetStyle(c.style, style, visit => columnEachFormattedCell(c, visit));
}

// =============================================================================
// Row operations that need the worksheet container (cell creation / iteration)
// =============================================================================

export function rowSetModel(r: RowData, value: RowModel): void {
  if (value.number !== r.number) {
    throw new ExcelError("Invalid row number in model");
  }
  r.cells = [];
  let previousAddress: DecodedAddress | undefined;
  value.cells.forEach(cellModel => {
    switch (cellModel.type) {
      case CellTypes.Merge:
        break;
      default: {
        let address: DecodedAddress | undefined;
        if (cellModel.address) {
          // A canonical reference is used as written: `decodeAddress` would return the same string, column and row,
          // but allocates an object and two strings per cell to say so. Anything else — `$A$1`, `A01`, out of range —
          // still goes through it, so it is interpreted exactly as before.
          const row = colCache.decodePlainRow(cellModel.address);
          address =
            row > 0
              ? { address: cellModel.address, col: colCache.decodeCol(cellModel.address), row }
              : colCache.decodeAddress(cellModel.address);
        } else if (previousAddress) {
          const { row } = previousAddress;
          const col = previousAddress.col + 1;
          address = {
            row,
            col,
            address: colCache.encodeAddress(row, col),
            $col$row: `$${colCache.n2l(col)}$${row}`
          };
        }
        previousAddress = address;
        if (!address) {
          break;
        }
        const cell = rowGetCellEx(r, address);
        cellSetModel(cell, cellModel);
        break;
      }
    }
  });

  rowSetSettings(r, value);
}

export function rowEachCell(
  r: RowData,
  optOrCallback: { includeEmpty?: boolean } | ((cell: CellData, colNumber: number) => void),
  maybeCallback?: (cell: CellData, colNumber: number) => void
): void {
  let options: { includeEmpty?: boolean } | null = null;
  let callback: (cell: CellData, colNumber: number) => void;
  if (typeof optOrCallback === "function") {
    callback = optOrCallback;
  } else {
    options = optOrCallback;
    callback = maybeCallback!;
  }
  if (options && options.includeEmpty) {
    const n = r.cells.length;
    for (let i = 1; i <= n; i++) {
      callback(rowGetCell(r, i), i);
    }
  } else {
    r.cells.forEach((cell, index) => {
      if (cell && cellType(cell) !== Enums.ValueType.Null) {
        callback(cell, index + 1);
      }
    });
  }
}

/**
 * Before {@link rowSplice} moves a row's cells without rewriting what refers to them (`Row.spliceCells`): a shared
 * formula's master that is removed or moved leaves its dependents their own formulas, and a dependent that moves takes
 * its own, so every formula keeps the text it had — read from its master's old place, it would change.
 */
export function rowUnshareSplicedFormulas(
  r: RowData,
  start: number,
  count: number,
  inserted: number
): void {
  const moves = inserted !== count;
  const last = moves ? r.cells.length : Math.min(r.cells.length, start + count - 1);
  for (let col = start; col <= last; col++) {
    const cell = r.cells[col - 1];
    if (cell !== undefined) {
      cellDetachSharedFollowers(cell);
      if (col >= start + count) {
        cellUnshareFormula(cell);
      }
    }
  }
}

/**
 * Splice the cells of a row. The cells move with their stored values; the sheet's links are moved by the caller
 * (`spliceRowHyperlinks`, `rewriteSheetHyperlinks`) before this runs, so an inserted value bringing a link of its own
 * lands at the cell's final place. Shared formulas are the caller's too: the structural edit has already pointed each
 * dependent at its master's new place, so a value is replaced without detaching anything.
 */
export function rowSplice(r: RowData, start: number, count: number, ...inserts: CellValue[]): void {
  const nKeep = start + count;
  const nExpand = inserts.length - count;
  const nEnd = r.cells.length;
  let i: number;
  let cSrc: CellData | undefined;
  let cDst: CellData | undefined;

  if (nExpand < 0) {
    for (i = start + inserts.length; i <= nEnd; i++) {
      cDst = r.cells[i - 1];
      cSrc = r.cells[i - nExpand - 1];
      if (cSrc) {
        cDst = rowGetCell(r, i);
        cellReplaceValue(
          cDst,
          cSrc._formulaGhostOwner === undefined ? cellStoredValue(cSrc) : null
        );
        cDst.style = copyStyle(cSrc.style) ?? {};
        cellSetComment(cDst, cellComment(cSrc));
      } else if (cDst) {
        // Nothing moves in, so the slot holds nothing, as the one it takes from did: an empty, unformatted cell left
        // here hid the row's and the column's format from it.
        cellReplaceValue(cDst, null);
        cellSetComment(cDst, undefined);
        r.cells[i - 1] = undefined!;
      }
    }
    // The cells past the new end had nothing to take from, and were only emptied: drop them, as a row splice drops
    // the rows past its new end. Left in place they counted towards `Column.getCount` and `Cell.has` until the
    // workbook was written and read back.
    const kept = Math.max(nEnd + nExpand, Math.min(nEnd, start - 1));
    if (r.cells.length > kept) {
      r.cells.length = kept;
    }
  } else if (nExpand > 0) {
    for (i = nEnd; i >= nKeep; i--) {
      cSrc = r.cells[i - 1];
      if (cSrc) {
        cDst = rowGetCell(r, i + nExpand);
        cellReplaceValue(
          cDst,
          cSrc._formulaGhostOwner === undefined ? cellStoredValue(cSrc) : null
        );
        cDst.style = copyStyle(cSrc.style) ?? {};
        cellSetComment(cDst, cellComment(cSrc));
      } else {
        r.cells[i + nExpand - 1] = undefined!;
      }
    }
  }

  for (i = 0; i < inserts.length; i++) {
    cDst = rowGetCell(r, start + i);
    // The style is cleared before the value is set, which may give the cell a format of its own: a Temporal value
    // carries `hh:mm:ss` or `yyyy-mm-dd`, and clearing after it wrote a time as a date.
    cDst.style = {};
    cellReplaceValue(cDst, inserts[i]);
    cellSetComment(cDst, undefined);
  }
}

/**
 * Hand a row to the stream it belongs to — `Stream.commitRow` on the public surface.
 *
 * **A no-op when the row's worksheet is not a streaming writer, and that is part of the contract rather than an
 * oversight.** `rowCommit` is the only call in the row-building vocabulary that means something exclusively to a
 * streaming writer; making it harmless elsewhere is what lets one piece of code populate either kind of sheet, which is
 * how this library's own shared fixture builder works. On a random-access worksheet the rows are written when the
 * workbook is serialised, so there is no commit step to perform.
 *
 * Stated here because it cannot be inferred from the signature: a caller cannot otherwise tell whether nothing happened
 * because nothing needed to. See `_commitRow` for what refusing it cost.
 */
export function rowCommit(r: RowData): void {
  _commitRow(r.worksheet, r);
}
// =============================================================================
// Row addition / style propagation (worksheet container mutations)
// =============================================================================

export function get_lastRowNumber(ws: WorksheetData): number {
  checkWorksheet(ws);
  // need to cope with results of splice
  const rows = ws._rows;
  let n = rows.length;
  while (n > 0 && rows[n - 1] === undefined) {
    n--;
  }
  // A merge holds a cell in every slot it covers, whether or not the sheet holds one there.
  return Math.max(n, sheetMergeExtent(ws)?.bottom ?? 0);
}

export function get_nextRow(ws: WorksheetData): number {
  return get_lastRowNumber(ws) + 1;
}

export function _copyStyle(
  ws: WorksheetData,
  src: number,
  dest: number,
  styleEmpty: boolean = false
): void {
  const rSrc = getRow(ws, src);
  // The source's styled blanks are among the cells whose style is copied, as they are under `"keep"`.
  settleStyledBlankRow(rSrc);
  const rDst = getRow(ws, dest);
  rDst.style = (copyStyle(rSrc.style) as Partial<Style>) ?? {};
  rowEachCell(rSrc, { includeEmpty: styleEmpty }, (cell: CellData, colNumber: number) => {
    rowGetCell(rDst, colNumber).style = (copyStyle(cell.style) as Partial<Style>) ?? {};
  });
  rDst.height = rSrc.height;
}

export function _setStyleOption(ws: WorksheetData, pos: number, style: string = "n"): void {
  if (style[0] === "o" && hasRowContent(ws, pos + 1)) {
    _copyStyle(ws, pos + 1, pos, style[1] === "+");
  } else if (style[0] === "i" && hasRowContent(ws, pos - 1)) {
    _copyStyle(ws, pos - 1, pos, style[1] === "+");
  }
}

/**
 * Whether row `r` is there to copy a style from: a row the sheet holds, or one whose only cells are collapsed styled
 * blanks — which `"keep"` would have given a row, and an XLSB read with `"collapse"` does not.
 */
export function hasRowContent(ws: WorksheetData, r: number): boolean {
  return findRow(ws, r) !== undefined || hasStyledBlankInRow(ws, r);
}

export function addRow(ws: WorksheetData, value: RowValues, style: string = "n"): RowData {
  const rowNo = get_nextRow(ws);
  const row = getRow(ws, rowNo);
  rowSetValues(row, value);
  _setStyleOption(ws, rowNo, style[0] === "i" ? style : "n");
  return row;
}

export function addRows(ws: WorksheetData, value: RowValues[], style: string = "n"): RowData[] {
  checkWorksheet(ws);
  const rows: RowData[] = [];
  value.forEach(row => {
    rows.push(addRow(ws, row, style));
  });
  return rows;
}

/**
 * Look up a table on the worksheet by name. Pure data accessor over the
 * `tables` record — kept in the core layer (not `worksheet.ts`) so the chart
 * module can read table ranges without forming a `worksheet → chart →
 * worksheet` import cycle.
 *
 * `name` may be the table's stored name or the name a file gave it: a file's name Excel cannot hold is
 * stored corrected (`"T1"` as `"_T1"`, `"My Table"` as `"My_Table"` — `Table.add` refuses such a name
 * instead), and the correction is deterministic, so the file's name still finds it. No stored name is ever one that
 * needs correcting, so the fallback cannot reach a different table. Names are compared as Excel compares them
 * (`excelNameKey`), so a different case finds the table too.
 */
export function getTable(ws: WorksheetData, name: string): TableData | undefined {
  const own = (key: string) =>
    Object.prototype.hasOwnProperty.call(ws.tables, key) ? ws.tables[key] : undefined;
  const exact = own(name) ?? own(sanitizeTableName(name));
  if (exact !== undefined) {
    return exact;
  }
  // Table names are case-insensitive in Excel, compared by `excelNameKey`: `t2` is the table `T2`.
  const keys = new Set([excelNameKey(name), excelNameKey(sanitizeTableName(name))]);
  return Object.values(ws.tables).find(table => keys.has(excelNameKey(table.table.name)));
}

/** All tables defined on the worksheet. See {@link getTable} for the layering rationale. */
export function getTables(ws: WorksheetData): TableData[] {
  return Object.values(ws.tables);
}

// ============================================================================
// Panes and the auto-filter
// ============================================================================

/** What {@link freeze} holds in view. */
export interface FreezePanesOptions {
  /**
   * `"frozen"`, as {@link panes} reports frozen panes — so its result can be given back to `freeze`. Optional; any
   * other value is refused.
   */
  state?: "frozen";
  /** How many leading columns stay in view. Default `0`. */
  columns?: number;
  /** How many leading rows stay in view. Default `0`. */
  rows?: number;
}

/** Where {@link split} divides the sheet, in twentieths of a point. */
export interface SplitPanesOptions {
  /**
   * `"split"`, as {@link panes} reports split panes — so its result can be given back to `split`. Optional; any
   * other value is refused.
   */
  state?: "split";
  /** Horizontal offset of the vertical split bar. Default `0` (no vertical split). */
  x?: number;
  /** Vertical offset of the horizontal split bar. Default `0` (no horizontal split). */
  y?: number;
}

/** Frozen panes as `Worksheet.getPanes` reports them: what `freeze` takes. */
export interface FrozenPanes extends FreezePanesOptions {
  state: "frozen";
  columns: number;
  rows: number;
}

/** Split panes as `Worksheet.getPanes` reports them: what `split` takes. */
export interface SplitPanes extends SplitPanesOptions {
  state: "split";
  x: number;
  y: number;
}

/** A sheet's panes as `Worksheet.getPanes` reports them — in the words `freeze` and `split` take. */
export type WorksheetPanes = FrozenPanes | SplitPanes;

/**
 * Freeze rows and columns so they stay in view while the rest scrolls.
 *
 * `columns` and `rows` are how many to hold — `freeze(ws, { columns: 1, rows: 1 })` pins the first column and
 * the header row. Zero (or omitting) either means that axis does not freeze, and `freeze(ws, {})` is the same
 * as {@link unfreeze}.
 *
 * ## Why this exists
 *
 * A frozen pane is a `views` entry, and `views` had no public setter — so the only way to freeze anything was
 * `Worksheet.setModel(sheet, { ...Worksheet.getModel(sheet), views: [{ state: "frozen", … }] })`. That is not a
 * workaround a caller should have to find: it requires knowing the OOXML field names, that `xSplit` counts
 * *columns* despite the name, and that `topLeftCell` has to be derived from the two splits or the sheet scrolls
 * to the wrong place. Two of the examples here did exactly that and said so in a comment.
 *
 * `topLeftCell` is computed rather than accepted, because it is not an independent choice: it is the first cell
 * *outside* the frozen region, and any other value is a file that scrolls somewhere the author did not ask for.
 */
export function freeze(ws: WorksheetData, options?: FreezePanesOptions): void;
/**
 * @deprecated Pass the counts in the options object: `freeze(ws, { columns, rows })`. Removed in 1.0.
 */
export function freeze(ws: WorksheetData, columns?: number, rows?: number): void;
export function freeze(
  ws: WorksheetData,
  columnsOrOptions?: number | FreezePanesOptions,
  legacyRows?: number
): void {
  checkWorksheet(ws);
  checkWorksheetAttached(ws);
  if (isRecordArgument(columnsOrOptions)) {
    freezeCounts(ws, columnsOrOptions.columns, columnsOrOptions.rows);
  } else {
    freezeCounts(ws, columnsOrOptions, legacyRows);
  }
}

// The positional form's own defaults: only `undefined` defaults, so a `null` placeholder reaches
// `Math.trunc` and counts as zero, exactly as it did when this was the public signature.
function freezeCounts(ws: WorksheetData, columns = 0, rows = 0): void {
  const heldColumns = Math.max(0, Math.trunc(columns));
  const heldRows = Math.max(0, Math.trunc(rows));
  if (heldColumns === 0 && heldRows === 0) {
    unfreeze(ws);
    return;
  }
  const topLeft = `${colCache.n2l(heldColumns + 1)}${heldRows + 1}`;
  setPane(ws, {
    state: "frozen",
    // `xSplit` is a column count and `ySplit` a row count, despite reading like coordinates.
    ...(heldColumns === 0 ? {} : { xSplit: heldColumns }),
    ...(heldRows === 0 ? {} : { ySplit: heldRows }),
    topLeftCell: topLeft,
    activeCell: selectionOutside(ws.views[0]?.activeCell, heldColumns, heldRows) ?? topLeft
  });
}

/**
 * The selected cell when it lies in the part of a frozen sheet that scrolls, which is the pane the file puts the
 * selection in (`<selection pane="bottomRight">`). Excel keeps the selection when it freezes panes (measured: `D5`
 * stays selected under a pane frozen at `B2`); a cell inside the frozen rows or columns is in another pane, so the
 * first scrolling cell is selected instead.
 */
function selectionOutside(
  activeCell: string | undefined,
  columns: number,
  rows: number
): string | undefined {
  if (activeCell === undefined) {
    return undefined;
  }
  const cell = colCache.decodeAddress(activeCell);
  return cell.col > columns && cell.row > rows ? activeCell : undefined;
}

/**
 * Split the sheet into resizable panes at a point measured in **twentieths of a point**.
 *
 * Distinct from {@link freeze} in the file and in behaviour: a split pane can be dragged and scrolls
 * independently, a frozen one cannot. The units are the format's — `xSplit`/`ySplit` mean columns and rows for a
 * frozen view and twips for a split one, which is the kind of overloading a public member should absorb rather
 * than pass on, so this function's name says which it is.
 */
export function split(ws: WorksheetData, options?: SplitPanesOptions): void;
/**
 * @deprecated Pass the offsets in the options object: `split(ws, { x, y })`. Removed in 1.0.
 */
export function split(ws: WorksheetData, x?: number, y?: number): void;
export function split(
  ws: WorksheetData,
  xOrOptions?: number | SplitPanesOptions,
  legacyY?: number
): void {
  checkWorksheet(ws);
  checkWorksheetAttached(ws);
  if (isRecordArgument(xOrOptions)) {
    splitAt(ws, xOrOptions.x, xOrOptions.y);
  } else {
    splitAt(ws, xOrOptions, legacyY);
  }
}

// As `freezeCounts`: the positional form's defaults, so `null` still counts as zero.
function splitAt(ws: WorksheetData, x = 0, y = 0): void {
  const horizontal = Math.max(0, Math.trunc(x));
  const vertical = Math.max(0, Math.trunc(y));
  if (horizontal === 0 && vertical === 0) {
    unfreeze(ws);
    return;
  }
  setPane(ws, {
    state: "split",
    ...(horizontal === 0 ? {} : { xSplit: horizontal }),
    ...(vertical === 0 ? {} : { ySplit: vertical }),
    // The pane the cursor starts in. Bottom-right whenever both axes split, which is what Excel does.
    activePane:
      horizontal > 0 && vertical > 0 ? "bottomRight" : horizontal > 0 ? "topRight" : "bottomLeft"
  });
}

/** Remove any frozen or split panes, leaving a normally scrolling sheet. Its other view settings stay. */
export function unfreeze(ws: WorksheetData): void {
  checkWorksheet(ws);
  checkWorksheetAttached(ws);
  setPane(ws, undefined);
}

/**
 * The fields of a view that describe its panes. `topLeftCell` is among them because the setters derive it from the
 * splits. The selection (`activeCell`) is not: it outlives the panes, as it does in Excel, and `freeze` moves it only
 * when it would sit in a frozen pane.
 */
const PANE_FIELDS = ["state", "xSplit", "ySplit", "topLeftCell", "activePane"] as const;

/**
 * Put `pane` in the sheet's first view — the one the panes live in — or take the panes out of it with `undefined`.
 *
 * **Only the pane's fields change.** A view also holds the zoom, the grid lines, right-to-left, the tab selection and
 * the rest, and these setters used to replace the whole `views` list: `ws.views[0].showGridLines = false` followed by
 * `freeze` produced a sheet with grid lines, and `unfreeze` reset the zoom — with nothing to say so, since the setter
 * was asked about panes and did what it was asked. The other views, for the workbook's other windows, stay too.
 *
 * A first view that is left with nothing to say is dropped, so a sheet that never had anything but panes goes back to
 * having no view at all.
 */
function setPane(ws: WorksheetData, pane: Partial<WorksheetView> | undefined): void {
  const [first, ...others] = ws.views;
  const kept: Record<string, unknown> = { ...first };
  for (const field of PANE_FIELDS) {
    delete kept[field];
  }
  const view = { ...kept, ...pane } as Partial<WorksheetView>;
  ws.views = Object.keys(view).length === 0 && others.length === 0 ? [] : [view, ...others];
}

/**
 * The frozen or split panes currently set, or `undefined` for a normally scrolling sheet.
 *
 * Returns the model's own view entry rather than a reduced shape, because a caller reading this wants whatever
 * is there — including the fields {@link freeze} does not set, such as `zoomScale`, which a file read from Excel
 * may carry.
 */
export function panes(ws: WorksheetData): Partial<WorksheetView> | undefined {
  checkWorksheet(ws);
  const view = ws.views?.[0];
  // A view without a pane state scrolls normally whatever else it sets, as one stating `normal` does: a sheet whose
  // zoom or grid lines are set has a view and no panes. `frozenSplit` is a file's word the published union lacks.
  const state = (view as { state?: string } | undefined)?.state;
  return state === "frozen" || state === "split" || state === "frozenSplit" ? view : undefined;
}

/**
 * Put an auto-filter over a range, or remove it with `null`.
 *
 * The range may be an `A1:C4` string or the `{ from, to }` pair the model also accepts; both are passed through
 * unchanged, because the writers already normalise them and a second normalisation here would be a second set
 * of rules for the same string.
 *
 * `autoFilter` was a model field with no setter, so an example that wanted one had to go through
 * `getModel`/`setModel` — see {@link freeze} for why that is not an acceptable answer for a documented feature.
 */
export function setAutoFilter(ws: WorksheetData, range: AutoFilter | null): void {
  checkWorksheet(ws);
  checkWorksheetAttached(ws);
  ws.autoFilter = range;
}

/** The auto-filter range, or `null` when the sheet has none. */
export function autoFilter(ws: WorksheetData): AutoFilter | null {
  checkWorksheet(ws);
  return ws.autoFilter ?? null;
}
