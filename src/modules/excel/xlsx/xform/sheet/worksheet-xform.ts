import { Enums } from "@excel/core/enums";
import type { LegacyControlModel } from "@excel/core/form-control";
import { formCheckboxPlacement } from "@excel/core/form-control-placement";
import type { SheetHyperlink } from "@excel/core/hyperlink";
import {
  carriesLinkOnValue,
  linkDestination,
  linkFromDestination,
  normalizeLinkRef
} from "@excel/core/hyperlink";
import type { ImageModel } from "@excel/core/image";
import {
  hasKeptAttributes,
  keepAttributes,
  KEPT_ATTRIBUTES_KEY,
  mergeKeptAttributes,
  type KeptAttributes
} from "@excel/core/kept-attributes";
import { rangeCreate, rangeExpand } from "@excel/core/range";
import {
  finishSheetHoldings,
  holdCells,
  type RowTally,
  type SheetHoldingLimits,
  startRowTally,
  startSheetHoldings,
  tallyRow
} from "@excel/core/read-holdings";
import { StyledBlankRuns, takeStyledBlanks } from "@excel/core/styled-blanks";
import { decodeCol, encodeCol } from "@excel/utils/address";
import { colCache } from "@excel/utils/col-cache";
import {
  buildDrawingAnchorsAndRels,
  buildWatermarkOverlayAnchors,
  buildFormControlAnchors,
  buildShapeAnchors,
  defaultCheckboxName,
  mediaFromDrawingAnchors,
  preservedDrawingObjects,
  resolveMediaTarget
} from "@excel/utils/drawing-utils";
import {
  headerImagePages,
  headerImageShapeName,
  parseHeaderImageShapeName
} from "@excel/utils/header-image-section";
import {
  modelSheetPixels,
  noteBoxSize,
  notePosition,
  noteVmlAnchor,
  OOXML_SHEET_LIMITS
} from "@excel/utils/note-geometry";
import {
  chartRelTargetFromDrawing,
  chartExRelTargetFromDrawing,
  commentsRelTargetFromWorksheet,
  ctrlPropRelTargetFromWorksheet,
  drawingRelTargetFromWorksheet,
  pivotTableRelTargetFromWorksheet,
  resolveRelTarget,
  tableRelTargetFromWorksheet,
  vmlDrawingRelTargetFromWorksheet,
  vmlDrawingHFRelTargetFromWorksheet
} from "@excel/utils/ooxml-paths";
import { createMaxRelIds } from "@excel/utils/rel-ids";
import { slideFormula } from "@excel/utils/shared-formula";
import {
  checkSheetSettings,
  setAsideInvalidSheetSettings,
  withKeptSheetSettings
} from "@excel/utils/sheet-settings-checks";
import { tableNameAt } from "@excel/utils/table-at";
import { allocateVmlShapeIds, createVmlShapeIdSpace } from "@excel/utils/vml-shape-ids";
import type { VmlShapeIdSpace } from "@excel/utils/vml-shape-ids";
import { mergeConditionalFormattings } from "@excel/utils/x14-conditional-formats";
import { RelType } from "@excel/xlsx/rel-type";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { type VmlNoteShape, withVmlNote } from "@excel/xlsx/xform/comment/vml-note";
import type { RelationshipModel } from "@excel/xlsx/xform/core/relationship-xform";
import { joinFormControls, joinLegacyControls } from "@excel/xlsx/xform/drawing/form-control-join";
import { GenericEchoXform } from "@excel/xlsx/xform/drawing/generic-echo-xform";
import type { WriterNamespaces } from "@excel/xlsx/xform/fragment-namespaces";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { ListXform } from "@excel/xlsx/xform/list-xform";
import { PreservedSubtreeXform } from "@excel/xlsx/xform/preserved-xml-xform";
import { AutoFilterXform, resolveAutoFilterRef } from "@excel/xlsx/xform/sheet/auto-filter-xform";
import { attachHyperlink, formulaResultAsValue } from "@excel/xlsx/xform/sheet/cell-xform";
import { ConditionalFormattingsXform } from "@excel/xlsx/xform/sheet/cf/conditional-formattings-xform";
import { ColBreaksXform } from "@excel/xlsx/xform/sheet/col-breaks-xform";
import { ColXform } from "@excel/xlsx/xform/sheet/col-xform";
import { SheetControlsXform } from "@excel/xlsx/xform/sheet/controls-xform";
import { DataValidationsXform } from "@excel/xlsx/xform/sheet/data-validations-xform";
import { DimensionXform } from "@excel/xlsx/xform/sheet/dimension-xform";
import { DrawingXform } from "@excel/xlsx/xform/sheet/drawing-xform";
import { ExtLstXform } from "@excel/xlsx/xform/sheet/ext-lst-xform";
import { HeaderFooterXform } from "@excel/xlsx/xform/sheet/header-footer-xform";
import { isInternalLink, HyperlinkXform } from "@excel/xlsx/xform/sheet/hyperlink-xform";
import { IgnoredErrorsXform } from "@excel/xlsx/xform/sheet/ignored-errors-xform";
import { MergeCellXform } from "@excel/xlsx/xform/sheet/merge-cell-xform";
import { PageMarginsXform } from "@excel/xlsx/xform/sheet/page-margins-xform";
import { PageSetupXform } from "@excel/xlsx/xform/sheet/page-setup-xform";
import { PictureXform } from "@excel/xlsx/xform/sheet/picture-xform";
import { PrintOptionsXform } from "@excel/xlsx/xform/sheet/print-options-xform";
import { RowBreaksXform } from "@excel/xlsx/xform/sheet/row-breaks-xform";
import { type RowModel, RowXform, rowModelIsHeld } from "@excel/xlsx/xform/sheet/row-xform";
import { SheetFormatPropertiesXform } from "@excel/xlsx/xform/sheet/sheet-format-properties-xform";
import { SheetPropertiesXform } from "@excel/xlsx/xform/sheet/sheet-properties-xform";
import { SheetProtectionXform } from "@excel/xlsx/xform/sheet/sheet-protection-xform";
import { SheetViewXform } from "@excel/xlsx/xform/sheet/sheet-view-xform";
import { TablePartXform } from "@excel/xlsx/xform/sheet/table-part-xform";
import { emuToPx } from "@utils/units";
import { StdDocAttributes } from "@xml/writer";

/**
 * Recursively collect every attribute value shaped like a relationship id
 * (`rId1`, `rId42`, …) out of a captured `EchoNode`-style tree. A preserved
 * `<xdr:grpSp>` group can reference relationships via several attribute names
 * depending on the child element (`r:embed` on a blip, `r:id` on an
 * `hlinkClick`, etc.), so this matches by value shape rather than trying to
 * enumerate every attribute name DrawingML might use.
 */
/**
 * The write's workbook-wide VML shape-id space, kept on the prepare options every sheet shares. The
 * package writer creates it and reserves the blocks preserved ids live in; a caller preparing one sheet
 * on its own gets a fresh one.
 */
/** A preserved control as one write places it: the part number and relationship it was given. */
interface PreparedLegacyControl extends LegacyControlModel {
  ctrlPropId?: number;
  ctrlPropRelId?: string;
}

/** Whether the sheet has any legacy form control — a checkbox, or one kept as read. */
function hasVmlControls(model: {
  formControls?: readonly unknown[];
  legacyControls?: readonly unknown[];
}): boolean {
  return (model.formControls?.length ?? 0) > 0 || (model.legacyControls?.length ?? 0) > 0;
}

function vmlShapeIdSpace(options: { vmlShapeIds?: VmlShapeIdSpace }): VmlShapeIdSpace {
  return (options.vmlShapeIds ??= createVmlShapeIdSpace());
}

/** A one-based column's style id from the prepared `<col>` models, for the row xform. */
function columnStyleLookup(
  cols: readonly { min: number; max: number; styleId?: number }[] | undefined
): ((column: number) => number | undefined) | undefined {
  const styled = (cols ?? []).filter(col => col.styleId);
  if (styled.length === 0) {
    return undefined;
  }
  return column => styled.find(col => col.min <= column && column <= col.max)?.styleId;
}

interface PreparedRow {
  number: number;
  min?: number;
  max?: number;
  cells: { type?: number; styleId?: number; address?: string }[];
  height?: number;
  styleId?: number;
  hidden?: boolean;
  outlineLevel?: number;
}

/**
 * Take out of the prepared rows what the writer will not write, and state the dimension from what remains.
 *
 * A blank cell whose style is the default one, under an unstyled row and column, renders as nothing — but it is in the
 * model, so its row's `spans` and the sheet's `<dimension>` counted it. The next read then had no such cell, and the
 * second write reported a smaller dimension than the first: one write was not a fixed point. A row left with no cells
 * and nothing else to say (`rowCarriesSettings`, by its written form) is dropped for the same reason.
 */
function dropUnwrittenBlanks(model: {
  rows?: PreparedRow[];
  mergeCells?: readonly string[];
  dimensions?: { top: number; left: number; bottom: number; right: number };
}): void {
  const rows = model.rows;
  if (rows === undefined) {
    return;
  }
  let changed = false;
  const kept: PreparedRow[] = [];
  for (const row of rows) {
    const cells = row.cells.filter(
      cell => !(cell.type === Enums.ValueType.Null && cell.styleId === undefined)
    );
    if (cells.length !== row.cells.length) {
      changed = true;
      row.cells = cells;
      const columns = cells.map(cell => colCache.decodeCol(cell.address ?? "A"));
      row.min = columns.length > 0 ? Math.min(...columns) : 0;
      row.max = columns.length > 0 ? Math.max(...columns) : 0;
      if (
        cells.length === 0 &&
        row.height == null &&
        !row.styleId &&
        !row.hidden &&
        !(row.outlineLevel ?? 0)
      ) {
        continue;
      }
    }
    kept.push(row);
  }
  if (!changed) {
    return;
  }
  model.rows = kept;
  // The same arithmetic `getModel` uses, over the rows that are written.
  const dimensions = rangeCreate();
  for (const row of kept) {
    rangeExpand(dimensions, row.number, row.min ?? 0, row.number, row.max ?? 0);
  }
  for (const merge of model.mergeCells ?? []) {
    const { top, left, bottom, right } = rangeCreate(merge);
    rangeExpand(dimensions, top, left, bottom, right);
  }
  model.dimensions = dimensions as never;
}

/** The VML shape a preserved `<xdr:sp>` bridges to — its `a14:compatExt spid="_x0000_sN"` — or `undefined`. */
function bridgedShapeId(
  node: { tag?: string; attrs?: Record<string, unknown>; children?: unknown[] } | undefined
): number | undefined {
  if (!node) {
    return undefined;
  }
  if (node.tag?.endsWith(":compatExt") === true) {
    const match = /^_x0000_s(\d+)$/.exec(String(node.attrs?.spid ?? ""));
    return match ? Number(match[1]) : undefined;
  }
  for (const child of node.children ?? []) {
    const found = bridgedShapeId(child as typeof node);
    if (found !== undefined) {
      return found;
    }
  }
  return undefined;
}

/**
 * A sheet's validations from `<dataValidations>` and from the `x14` extension, as one model.
 *
 * Excel puts a rule in `x14` when the classic element could not hold it in Excel 2007 — a formula referring to another
 * sheet — and the two never cover the same cells, so the `x14` rules are added beside the classic ones. A key both
 * state keeps the classic rule, which is the one every reader of the file sees.
 */
function mergeDataValidations<T extends object>(
  model: Record<string, T | undefined> | undefined,
  extModel: Record<string, T | undefined> | undefined
): Record<string, T | undefined> | undefined {
  if (extModel === undefined || Object.keys(extModel).length === 0) {
    return model;
  }
  const merged = { ...model };
  for (const [key, rule] of Object.entries(extModel)) {
    if (merged[key] === undefined) {
      merged[key] = rule;
    }
  }
  return merged;
}

interface ReconcileCellModel {
  address?: string;
  type?: number;
  comment?: unknown;
}

interface ReconcileRowModel {
  number: number;
  cells?: (ReconcileCellModel | undefined)[];
}

/** What a sheet's `<hyperlinks>` and comments part say about one cell. */
interface CellAnnotation {
  hyperlink?: SheetHyperlink;
  comment?: unknown;
}

/**
 * Whether a reconciled cell model's value carries a link — text or an ordinary formula, the rule `core/hyperlink.ts`
 * states for every reader. Anything else keeps its value and the sheet keeps the link.
 */
function carriesLink(cell: ReconcileCellModel): boolean {
  const model = cell as ReconcileCellModel & {
    type?: number;
    value?: unknown;
    shareType?: string;
    sharedFormula?: string;
  };
  switch (model.type) {
    case Enums.ValueType.String:
      return typeof model.value === "string" && model.value !== "";
    case Enums.ValueType.RichText:
      return true;
    case Enums.ValueType.Formula:
      return model.shareType === undefined && model.sharedFormula === undefined;
    default:
      return false;
  }
}

/**
 * Finish the shared-formula dependents whose master came later in the sheet, or never.
 *
 * A master is the top-left cell of its range, so a conforming sheet always reaches it first and nothing is pending.
 * A dependent written before its master is given the master's formula slid to its own address, as a plain formula —
 * `sharedFormula` cannot name a master below or right of it, which the writer rejects. A dependent with no master at
 * all has no formula text anywhere in the file, so it is kept as the cached result it does have.
 */
function settleSharedFormulas(options: {
  formulae: Record<string, string>;
  sharedFormulaText: Record<string, string | undefined>;
  pendingSharedFormulas: { model: Record<string, any>; si: string }[];
}): void {
  for (const { model, si } of options.pendingSharedFormulas) {
    const masterAddress = options.formulae[si];
    const text = options.sharedFormulaText[si];
    if (masterAddress !== undefined && text) {
      model.formula = slideFormula(text, masterAddress, model.address);
      model.sharedFormula = undefined;
    } else {
      formulaResultAsValue(model);
    }
  }
  options.pendingSharedFormulas = [];
}

/** The row number an address names (`"AB12"` → 12), or 0 when it names none. */
function addressRowNumber(address: string): number {
  return colCache.decodePlainRow(address) || Number(/\d+$/.exec(address)?.[0] ?? "0");
}

/**
 * Put each hyperlink and comment on the cell it names.
 *
 * Annotations are grouped by row first, so each annotated row is walked once and every other row not at all: the cost
 * is the size of the annotated rows, however the annotations are spread. Matching is by the address string exactly as
 * written. A comment whose cell has no `<c>` gets an empty cell to live on —
 * `comments1.xml` keys comments by address, and Excel shows one on an empty cell perfectly well.
 */
function attachAnnotations(
  rows: ReconcileRowModel[],
  hyperlinks: ReadonlyMap<string, SheetHyperlink>,
  comments: ReadonlyMap<string, unknown>,
  sheetLinks: SheetHyperlink[]
): void {
  const byRow = new Map<number, Map<string, CellAnnotation>>();
  function annotation(address: string): CellAnnotation | undefined {
    const rowNumber = addressRowNumber(address);
    if (rowNumber === 0) {
      return undefined;
    }
    let inRow = byRow.get(rowNumber);
    if (inRow === undefined) {
      inRow = new Map();
      byRow.set(rowNumber, inRow);
    }
    let entry = inRow.get(address);
    if (entry === undefined) {
      entry = {};
      inRow.set(address, entry);
    }
    return entry;
  }
  for (const [address, hyperlink] of hyperlinks) {
    const entry = annotation(address);
    if (entry) {
      entry.hyperlink = hyperlink;
    }
  }
  for (const [address, comment] of comments) {
    const entry = annotation(address);
    if (entry) {
      entry.comment = comment;
    }
  }

  let rowsAdded = false;
  for (const row of rows) {
    const inRow = row && byRow.get(row.number);
    if (inRow === undefined) {
      continue;
    }
    // Only the first row model carrying a number receives its annotations, as before.
    byRow.delete(row.number);
    for (const cell of row.cells ?? []) {
      const entry = cell?.address === undefined ? undefined : inRow.get(cell.address);
      if (entry === undefined) {
        continue;
      }
      // First cell with the address wins, as before.
      inRow.delete(cell!.address!);
      if (entry.hyperlink !== undefined) {
        if (carriesLink(cell!)) {
          attachHyperlink(cell, linkDestination(entry.hyperlink), entry.hyperlink.tooltip);
        } else {
          sheetLinks.push(entry.hyperlink);
        }
      }
      if (entry.comment !== undefined) {
        cell!.comment = entry.comment;
      }
    }
    appendCommentCells(row, inRow);
    keepUnmatchedLinks(inRow, sheetLinks);
  }
  // Rows that hold no `<c>` at all, only comments.
  for (const [number, inRow] of byRow) {
    keepUnmatchedLinks(inRow, sheetLinks);
    const row: ReconcileRowModel = { number, cells: [] };
    appendCommentCells(row, inRow);
    if (row.cells!.length > 0) {
      rows.push(row);
      rowsAdded = true;
    }
  }
  if (rowsAdded) {
    rows.sort((left, right) => left.number - right.number);
  }
}

/** A link whose cell has no `<c>` is the sheet's: an empty cell does not need to be created to hold one. */
function keepUnmatchedLinks(
  inRow: ReadonlyMap<string, CellAnnotation>,
  sheetLinks: SheetHyperlink[]
): void {
  for (const entry of inRow.values()) {
    if (entry.hyperlink !== undefined) {
      sheetLinks.push(entry.hyperlink);
    }
  }
}

/** Give each still-unmatched comment in `inRow` an empty cell of its own, appended in one pass. */
function appendCommentCells(
  row: ReconcileRowModel,
  inRow: ReadonlyMap<string, CellAnnotation>
): void {
  for (const [address, entry] of inRow) {
    if (entry.comment !== undefined) {
      // `ValueType.Null` — a real cell holding nothing, which is what a comment-only cell is. Omitting the type
      // reaches `rowSetModel` as a cell of unknown kind and throws.
      (row.cells ??= []).push({ address, type: 0, comment: entry.comment });
    }
  }
}

/**
 * Hold the sheet `reconcile` leaves — its rows, and the slots its merges will fill when it is loaded — to the read's
 * `maxRows` / `maxEmptyRows` / `maxCols`, before anything is materialised. See `core/read-holdings`: counting `<row>`
 * and `<c>` as they were parsed missed every cell that arrives another way, a merge's above all.
 */
function checkHoldings(
  model: { rows: ReconcileRowModel[]; mergeCells?: readonly string[] },
  limits: SheetHoldingLimits
): void {
  if (
    limits.maxRows === undefined &&
    limits.maxEmptyRows === undefined &&
    limits.maxCols === undefined
  ) {
    return;
  }
  const byNumber = new Map(model.rows.map(row => [row.number, row]));
  /** The columns of each row a merge reaches, worked out only for those rows. */
  const columns = new Map<number, Set<number>>();
  const holdings = startSheetHoldings(
    limits,
    (row, column) => {
      let held = columns.get(row);
      if (held === undefined) {
        held = new Set();
        for (const cell of byNumber.get(row)?.cells ?? []) {
          if (cell?.address !== undefined) {
            held.add(colCache.decodeCol(cell.address));
          }
        }
        columns.set(row, held);
      }
      return held.has(column);
    },
    [...byNumber.values()].map(row => [row.number, row.cells?.length ?? 0] as const)
  );
  for (const merge of model.mergeCells ?? []) {
    const range = colCache.decode(merge);
    if ("top" in range) {
      holdCells(holdings, range.top, range.left, range.bottom, range.right);
    } else {
      holdCells(holdings, range.row, range.col, range.row, range.col);
    }
  }
  finishSheetHoldings(holdings);
}

/** A single cell's address as a `<c r>` spells it, which is the only form `attachAnnotations` matches. */
const CELL_ADDRESS = /^([A-Z]{1,3})([1-9][0-9]*)$/;

/**
 * Give each collapsed styled blank that a hyperlink or a comment names its cell back, before either is attached.
 *
 * Collapsing is decided while the row is parsed, and the annotations are not known then — `<hyperlinks>` follows
 * `<sheetData>`, and comments are a part of their own — so such a cell went into a rectangle. The hyperlink then found
 * no cell and was dropped, and the comment got a new cell without the format, which the writer kept in place of the
 * rectangle's. The cell restored here is the one the parser would have produced, so the rest of `reconcile` treats it
 * exactly as it treats the cell under `"keep"`.
 */
function restoreAnnotatedBlanks(
  model: { rows: ReconcileRowModel[]; styledBlankRanges?: readonly StyledBlankRangeModel[] },
  addresses: Iterable<string>
): void {
  const ranges = model.styledBlankRanges;
  if (ranges === undefined || ranges.length === 0) {
    return;
  }
  const cells: { row: number; column: number; address: string }[] = [];
  for (const address of addresses) {
    const match = CELL_ADDRESS.exec(address);
    if (match !== null) {
      cells.push({ row: Number(match[2]) - 1, column: colCache.decodeCol(match[1]) - 1, address });
    }
  }
  const { ranges: remaining, taken } = takeStyledBlanks(ranges, cells);
  if (taken.length === 0) {
    return;
  }
  model.styledBlankRanges = remaining;
  const byNumber = new Map(model.rows.map(row => [row.number, row]));
  let rowsAdded = false;
  for (const { cell, range } of taken) {
    let row = byNumber.get(cell.row + 1);
    if (row === undefined) {
      row = { number: cell.row + 1, cells: [] };
      model.rows.push(row);
      byNumber.set(row.number, row);
      rowsAdded = true;
    }
    const rowCells = (row.cells ??= []);
    const at = rowCells.findIndex(
      other => other?.address !== undefined && colCache.decodeCol(other.address) > cell.column + 1
    );
    // The fields `CellXform` gives a parsed `<c r="…" s="…"/>`, in its order — see its `parseOpen`.
    const restored = {
      address: cell.address,
      type: Enums.ValueType.Null,
      value: undefined,
      styleId: range.styleIndex,
      style: undefined
    };
    rowCells.splice(at === -1 ? rowCells.length : at, 0, restored);
  }
  if (rowsAdded) {
    model.rows.sort((left, right) => left.number - right.number);
  }
}

/**
 * Turn a collapsed read's rectangles back into one `<c s="N"/>` per cell.
 *
 * A cell the model already has wins: the rectangles cover cells that held nothing when they were read, but a caller may
 * have written into one since, and a blank must not overwrite a value.
 *
 * The rows are re-sorted after insertion because a rectangle may reach columns left of ones the model already had, and
 * the row xform derives its `spans` from the order it is handed.
 */
/** A collapsed rectangle as the model carries it: the source index, and the style it resolved to. */
interface StyledBlankRangeModel {
  readonly firstRow: number;
  readonly lastRow: number;
  readonly firstColumn: number;
  readonly lastColumn: number;
  readonly styleIndex: number;
  /** Filled in by `reconcile`, where the style table is reachable. */
  readonly style?: unknown;
}

function expandStyledBlanks(model: {
  rows?: { number: number; cells?: unknown[] }[];
  styledBlankRanges?: readonly unknown[];
}): void {
  const ranges = model.styledBlankRanges as readonly StyledBlankRangeModel[] | undefined;
  if (ranges === undefined || ranges.length === 0) {
    return;
  }
  const rows = (model.rows ??= []);
  const byNumber = new Map(rows.map(row => [row.number, row]));
  for (const range of ranges) {
    for (let row = range.firstRow; row <= range.lastRow; row++) {
      let target = byNumber.get(row + 1);
      if (target === undefined) {
        target = { number: row + 1, cells: [] };
        rows.push(target);
        byNumber.set(row + 1, target);
      }
      const cells = (target.cells ??= []) as { address?: string; style?: unknown }[];
      const before = cells.length;
      for (let column = range.firstColumn; column <= range.lastColumn; column++) {
        const address = `${encodeCol(column)}${row + 1}`;
        if (cells.some(cell => cell?.address === address)) {
          continue;
        }
        // The resolved style, not the source index — see the note in `reconcile`. An unresolved range still produces a
        // cell, because losing the cell would shrink the sheet; it just carries no formatting.
        cells.push({ address, style: range.style ?? {} } as never);
      }
      cells.sort((left, right) =>
        (left.address ?? "").length === (right.address ?? "").length
          ? (left.address ?? "").localeCompare(right.address ?? "")
          : (left.address ?? "").length - (right.address ?? "").length
      );
      // **`spans` has to be restated, and this is the last thing that made the round trip lossy.**
      //
      // A row's `spans` is read off the file into the row model during parse; a row whose cells were collapsed away has
      // none, and one synthesised here never had one. Without it the row is written as `<row r="4">` where it arrived as
      // `<row r="4" spans="1:3">` — every cell identical, and the file still not the one that was read. Recomputed only
      // when this rectangle actually added something, so a row that already had its own span keeps it.
      if (cells.length !== before) {
        const columns = cells
          .map(cell => spanColumn(cell.address))
          .filter((column): column is number => column !== undefined);
        if (columns.length > 0) {
          // **`min`/`max`, not `spans`.** The row xform renders the attribute from those two numbers; a `spans` string
          // set here is a field nothing reads, which is exactly what the first attempt produced — cells byte-identical
          // and the row tag still missing its attribute.
          const row = target as { min?: number; max?: number };
          row.min = row.min === undefined ? Math.min(...columns) : Math.min(row.min, ...columns);
          row.max = row.max === undefined ? Math.max(...columns) : Math.max(row.max, ...columns);
        }
      }
    }
  }
  rows.sort((left, right) => left.number - right.number);
  // **The dimension has to grow with them.** It is computed from the cells that existed when the workbook was committed,
  // so a collapsed read reported `A1:H200` for a sheet whose formatting reached H8000 and the written file said so.
  // Excel treats the dimension as advisory, which is exactly why a wrong one is easy to ship unnoticed.
  const dimensions = (
    model as {
      dimensions?: { top: number; left: number; bottom: number; right: number };
    }
  ).dimensions;
  if (dimensions !== undefined) {
    for (const range of ranges) {
      dimensions.top = Math.min(dimensions.top, range.firstRow + 1);
      dimensions.left = Math.min(dimensions.left, range.firstColumn + 1);
      dimensions.bottom = Math.max(dimensions.bottom, range.lastRow + 1);
      dimensions.right = Math.max(dimensions.right, range.lastColumn + 1);
    }
  }
  // Consumed. Leaving it would make a second `prepare` — which `writeBothFormats` does, once per container — expand
  // the same rectangles onto cells that already exist, and that is a silent doubling rather than an error.
  delete model.styledBlankRanges;
}

/**
 * The one-based column of an `"A4"`-style address, for a row's `spans`.
 *
 * `decodeCol` plus one rather than a private base-26 loop: this file held two such loops — one decoding to a *one*-based
 * column and one encoding from a *zero*-based one — which made them look like they disagreed about the base when they
 * were simply serving callers that use different ones. Sharing the parser leaves the `+ 1` as the only difference, which
 * is the thing that is actually true here, and brings the upper-bound check with it.
 */
function spanColumn(address: string | undefined): number | undefined {
  const match = address === undefined ? null : /^([A-Z]+)/i.exec(address);
  if (match === null) {
    return undefined;
  }
  try {
    return decodeCol(match[1]!.toUpperCase()) + 1;
  } catch {
    // A column past the sheet's last is not a span this row can state. `spans` is a hint Excel recomputes, so omitting
    // it costs nothing — where writing `XFE` into it would be a value no reader accepts.
    return undefined;
  }
}

const NOTHING_MODELLED: ReadonlySet<string> = new Set();

/** The attributes `holder` keeps, alone: for a writer that hands an element's xform a model built anew. */
function keptOnly(holder: unknown): Record<string, unknown> {
  const kept = (holder as Record<string, unknown> | undefined)?.[KEPT_ATTRIBUTES_KEY];
  return kept === undefined ? {} : { [KEPT_ATTRIBUTES_KEY]: kept };
}

class WorkSheetXform extends BaseXform {
  get writerNamespaces(): WriterNamespaces {
    return WORKSHEET_WRITER_NAMESPACES;
  }

  /**
   * The child xforms, keyed by element name.
   *
   * Typed as the base class, which loses every child's own signature. `dataValidations` is named separately
   * below because its `render` takes the workbook's date system as a third argument, and reaching it through
   * this map would have needed a cast at the call site — a cast being exactly how a signature change stops
   * being checked.
   */
  declare public map: Record<string, BaseXform>;
  declare private ignoreNodes: string[];
  declare public parser?: BaseXform;
  declare private namespaceAttributes?: Record<string, string>;
  declare private mcIgnorable?: string;
  /** A `<sheetCalcPr>`'s attributes, kept whole. */
  declare private sheetCalcPr?: KeptAttributes;

  static WORKSHEET_ATTRIBUTES = {
    xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "xmlns:x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "mc:Ignorable": "x14ac"
  };

  /**
   * Styled blank cells this sheet collapsed, when the read asked for it.
   *
   * Accumulated as rectangles by `StyledBlankRuns` and handed to the model in `parseClose`, where both writers expand
   * them again. Created eagerly so the row xform can hold a reference to the collector rather than reach back through
   * this class for one.
   */
  declare private styledBlanks?: StyledBlankRuns;

  /**
   * The data-validation child, held at its own type so `render` can be given the workbook's date system.
   *
   * The same instance that sits in `map`, so parsing and reconciling reach it either way.
   */
  private readonly dataValidations = new DataValidationsXform();

  /** The read's `maxRows` / `maxEmptyRows` / `maxCols`, which `reconcile` holds the whole sheet to. */
  private readonly limits: SheetHoldingLimits;

  /** The rows of the sheet being parsed, counted to refuse one past the read's limits before it is all parsed. */
  private rowTally?: RowTally;

  constructor(options?: {
    maxRows?: number;
    maxEmptyRows?: number;
    maxCols?: number;
    ignoreNodes?: string[];
    blankCells?: "keep" | "collapse";
  }) {
    super();

    const { maxRows, maxEmptyRows, maxCols, ignoreNodes, blankCells } = options || {};
    this.limits = { maxRows, maxEmptyRows, maxCols };
    this.styledBlanks = blankCells === "collapse" ? new StyledBlankRuns() : undefined;

    this.ignoreNodes = ignoreNodes ?? [];

    this.map = {
      sheetPr: new SheetPropertiesXform(),
      dimension: new DimensionXform(),
      sheetViews: new ListXform({
        tag: "sheetViews",
        count: false,
        childXform: new SheetViewXform()
      }),
      sheetFormatPr: new SheetFormatPropertiesXform(),
      cols: new ListXform({ tag: "cols", count: false, childXform: new ColXform() }),
      sheetData: new ListXform({
        tag: "sheetData",
        count: false,
        empty: true,
        childXform: new RowXform({
          maxItems: maxCols,
          ...(blankCells === undefined ? {} : { blankCells }),
          ...(this.styledBlanks === undefined
            ? {}
            : {
                collectStyledBlank: (row: number, column: number, styleId: number): void => {
                  this.styledBlanks!.add(row, column, styleId);
                }
              })
        }),
        admit: (row: RowModel) => this.admitRow(row)
      }),
      autoFilter: new AutoFilterXform(),
      sortState: new PreservedSubtreeXform(),
      mergeCells: new ListXform({
        tag: "mergeCells",
        count: true,
        childXform: new MergeCellXform()
      }),
      rowBreaks: new RowBreaksXform(),
      colBreaks: new ColBreaksXform(),
      hyperlinks: new ListXform({
        tag: "hyperlinks",
        count: false,
        childXform: new HyperlinkXform()
      }),
      pageMargins: new PageMarginsXform(),
      dataValidations: this.dataValidations,
      pageSetup: new PageSetupXform(),
      headerFooter: new HeaderFooterXform(),
      printOptions: new PrintOptionsXform(),
      picture: new PictureXform(),
      drawing: new DrawingXform(),
      legacyDrawingHF: new DrawingXform("legacyDrawingHF"),
      sheetProtection: new SheetProtectionXform(),
      tableParts: new ListXform({
        tag: "tableParts",
        count: true,
        childXform: new TablePartXform()
      }),
      conditionalFormatting: new ConditionalFormattingsXform(),
      extLst: new ExtLstXform(),
      ignoredErrors: new IgnoredErrorsXform(),
      controls: new SheetControlsXform()
    };
  }

  prepare(model, options) {
    // Plain assignable fields reach the writer unchecked; refuse a value outside the format before writing anything.
    checkSheetSettings(`Write XLSX (worksheet ${JSON.stringify(model.name)})`, model);
    // A value a reader set aside goes back as it was read, wherever no one has set the field since.
    Object.assign(model, withKeptSheetSettings(model));
    // The links the sheet holds beside its values; the cells' own are collected as the cells are prepared.
    const sheetLinks: readonly SheetHyperlink[] = model.hyperlinks ?? [];
    model.hyperlinks = options.hyperlinks = [];
    model.comments = options.comments = [];

    // **Every sheet gets a view, as Excel writes one.** `<sheetViews>` is optional in the schema, but Excel for Windows
    // reads the row heights of a sheet without one at the screen's scale rather than in points: at 125% display
    // scaling a 144-point row opened at about 115 (issue #289), at 150% a 100-point one at 66.7 (Open-XML-SDK #137),
    // and saving kept the shrunken heights. Some Excel builds are also strict about a sheet without one when legacy
    // form controls exist.
    if (!model.views || model.views.length === 0) {
      model.views = [{ workbookViewId: 0 }];
    }

    // **The collapsed styled blanks, put back before anything is written.**
    //
    // This is the half that makes `blankCells: "collapse"` lossless in *this* container. The XLSB writer expands the
    // same rectangles in `sheetRowsFromModel`; doing it here means a formatted region survives a round trip through
    // either one, and that an option's fidelity does not depend on which container a workbook came from.
    //
    // Done in `prepare` rather than during render because the cells have to exist before the row xform counts them,
    // assigns spans and resolves styles — the same reason every other derived cell is materialised here.
    expandStyledBlanks(model);

    options.formulae = {};
    options.siFormulae = 0;
    // The table each cell sits in, so an unnamed this-row reference is written with its table's name.
    options.tableNameAt = tableNameAt(model.tables);
    options.arrayRanges = [];
    this.map.cols.prepare(model.cols, options);
    options.columnStyleId = columnStyleLookup(model.cols);
    this.map.sheetData.prepare(model.rows, options);
    if (sheetLinks.length > 0) {
      // A cell whose value carries a link answers for itself; a second `<hyperlink>` for the same cell would be two.
      const carried = new Set(model.hyperlinks.map(link => link.address));
      for (const link of sheetLinks) {
        if (!carried.has(link.ref)) {
          const inside = link.target !== undefined && link.location !== undefined;
          model.hyperlinks.push({
            address: link.ref,
            // A place inside an external destination keeps its two parts apart, as it was read: the relationship's
            // `Target` and the element's `location`.
            ...(inside
              ? { target: link.target, location: link.location }
              : { target: linkDestination(link) }),
            ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
            ...(link.display === undefined ? {} : { display: link.display })
          });
        }
      }
    }
    dropUnwrittenBlanks(model);
    this.map.conditionalFormatting.prepare(model.conditionalFormattings, options);
    // The workbook's date system, recorded on the *worksheet* model so that `render` — which runs on a
    // separately constructed `WorksheetXform`, with no options bag and no shared instance state — can convert a
    // `type: "date"` validation bound against the right epoch. It is not written onto the caller's validation
    // rules: those are the objects `Cell.getValidation` hands back, and a serialiser must not leave anything
    // behind in them.
    //
    // Cleared rather than set to `false`, so a workbook written under the 1904 system and then switched back
    // does not keep a stale `true`, and so the default leaves no trace in a model a caller can inspect.
    if (options.date1904 === true) {
      model.date1904 = true;
    } else {
      delete model.date1904;
    }

    // prepare relationships
    const rels: RelationshipModel[] = (model.rels = []);

    // Highest-plus-one, not length-plus-one: a preserved drawing group keeps a subset of its original rel ids,
    // so a list's length says nothing about which ids are free. Amortised O(1) per id — see `rel-ids.ts`.
    const nextRid = createMaxRelIds();

    model.hyperlinks.forEach(hyperlink => {
      // Internal links (e.g. "#Sheet2!A1") use the location attribute only,
      // no relationship is needed in the .rels file.
      if (isInternalLink(hyperlink.target)) {
        return;
      }
      const rId = nextRid(rels);
      hyperlink.rId = rId;
      rels.push({
        Id: rId,
        Type: RelType.Hyperlink,
        Target: hyperlink.target,
        TargetMode: "External"
      });
    });

    // prepare comment relationships
    // Use fileIndex (sequential 1-based) for file naming instead of model.id
    // (the workbook-level sheet ID) because model.id can have gaps when sheets
    // have been deleted, causing a mismatch between the relationship targets
    // and the actual ZIP entry paths written by addWorksheets().
    const { fileIndex } = model;
    if (model.comments.length > 0) {
      const comment = {
        Id: nextRid(rels),
        Type: RelType.Comments,
        Target: commentsRelTargetFromWorksheet(fileIndex)
      };
      rels.push(comment);
      const vmlDrawing = {
        Id: nextRid(rels),
        Type: RelType.VmlDrawing,
        Target: vmlDrawingRelTargetFromWorksheet(fileIndex)
      };
      rels.push(vmlDrawing);

      const pixels = modelSheetPixels(model);
      model.comments.forEach(item => {
        item.refAddress = colCache.decodeAddress(item.ref);
        item.vmlAnchor = noteVmlAnchor(
          { row: item.refAddress.row - 1, col: item.refAddress.col - 1 },
          noteBoxSize(item.note),
          pixels,
          OOXML_SHEET_LIMITS,
          notePosition(item.note)
        );
      });

      options.commentRefs.push({
        commentName: `comments${fileIndex}`,
        vmlDrawing: `vmlDrawing${fileIndex}`
      });
    }

    // Office 365 threaded comments — a separate rel pointing at the
    // per-sheet `xl/threadedComments/threadedComment{N}.xml` part.
    // Excel requires the rel to exist even when the sheet already has
    // a classic comments rel (the two are independent — legacy VML
    // carries the fallback text, threaded comments carry the modern
    // conversation tree).
    if (model.threadedComments && model.threadedComments.length > 0) {
      rels.push({
        Id: nextRid(rels),
        Type: RelType.ThreadedComments,
        Target: `../threadedComments/threadedComment${fileIndex}.xml`
      });
    }

    // Relationships to preserved parts this library does not model — printer
    // settings, query tables. `rels` is rebuilt from empty on every write, so
    // without this the part survives in the package with nothing pointing at it,
    // which to Excel is the same as it not being there.
    //
    // The original rId is reused when free, because the preserved part's own XML
    // may name it; on a collision `nextRid` allocates above every id in use.
    const opaqueIdRemap = new Map<string, string>();
    const usedIds = new Set(rels.map(rel => rel.Id));
    for (const opaque of model.opaqueRels ?? []) {
      const id = usedIds.has(opaque.id) ? nextRid(rels) : opaque.id;
      usedIds.add(id);
      if (id !== opaque.id) {
        opaqueIdRemap.set(opaque.id, id);
      }
      rels.push({
        Id: id,
        Type: opaque.type,
        Target: opaque.target,
        ...(opaque.targetMode ? { TargetMode: opaque.targetMode } : {})
      });
    }

    // Sheet XML that names one of those ids has to follow it. `<pageSetup r:id>`
    // is the case that occurs in practice: without this the reference either
    // vanishes with the id or, worse, keeps pointing at an id a hyperlink or
    // drawing has since been given — a silently wrong target rather than a
    // missing one.
    if (model.pageSetup?.rId) {
      const remapped = opaqueIdRemap.get(model.pageSetup.rId);
      if (remapped) {
        model.pageSetup = { ...model.pageSetup, rId: remapped };
      } else if (!usedIds.has(model.pageSetup.rId)) {
        // The printer-settings part is gone (dropped as unreachable, or never
        // preserved), so the attribute must go rather than dangle.
        model.pageSetup = { ...model.pageSetup, rId: undefined };
      }
    }

    // Handle pre-loaded drawing (from file read) that may contain charts or other non-image content.
    // Chart anchors (with chartNumber from reconcile) are preserved and get fresh rels.
    // Preserved anchors (a group, a text box or a connector captured verbatim by
    // GenericEchoXform — no programmatic API mutates these) are kept as-is. Image anchors are
    // discarded here and rebuilt from model.media below, since that is the path
    // Image.place()/etc. actually mutate.
    if (model.drawing && model.drawing.anchors) {
      const drawing = model.drawing;
      drawing.rId = nextRid(rels);
      if (!drawing.name) {
        drawing.name = `drawing${++options.drawingsCount}`;
      }

      // Separate chart anchors (preserved + renumbered) and preserved anchors
      // (kept verbatim) from image anchors (rebuilt from model.media
      // below). `a` is a drawing-anchor model element (a prepare()-model
      // substructure shared with the drawing xform); kept `any` until that
      // model is typed.
      const chartAnchors = drawing.anchors.filter((a: any) => a.chartNumber || a.chartExNumber);
      const preserved = preservedDrawingObjects(drawing);

      // Reset anchors — chart anchors re-added (renumbered) below, preserved
      // anchors kept verbatim, image anchors rebuilt from model.media.
      drawing.anchors = [...preserved.anchors];
      drawing.rels = [...preserved.rels];

      // Re-add chart anchors and build their rels
      for (const anchor of chartAnchors) {
        const chartRId = nextRid(drawing.rels);
        if (anchor.chartExNumber) {
          // Office 2016+ cx chart
          drawing.rels.push({
            Id: chartRId,
            Type: RelType.ChartEx,
            Target: chartExRelTargetFromDrawing(anchor.chartExNumber)
          });
          anchor.graphicFrame = {
            ...anchor.graphicFrame,
            rId: chartRId,
            isChartEx: true,
            index: anchor.graphicFrame?.index,
            name: anchor.graphicFrame?.name ?? `Chart ${anchor.chartExNumber}`
          };
          // ChartEx MUST be serialised inside `<mc:AlternateContent>`
          // — see TwoCellAnchorXform.render for the full rationale.
          // Tag the anchor here so re-saves of files we authored
          // ourselves (which load without the wrapper in the current
          // codebase) still emit the correct structure on the next
          // write. Files that came in already wrapped keep whatever
          // requires value the parser captured.
          if (!anchor.alternateContent) {
            anchor.alternateContent = { requires: "cx1" };
          }
        } else {
          // Traditional c: chart
          drawing.rels.push({
            Id: chartRId,
            Type: RelType.Chart,
            Target: chartRelTargetFromDrawing(anchor.chartNumber)
          });
          anchor.graphicFrame = {
            ...anchor.graphicFrame,
            rId: chartRId,
            index: anchor.graphicFrame?.index,
            name: anchor.graphicFrame?.name ?? `Chart ${anchor.chartNumber}`
          };
        }
        drawing.anchors.push(anchor);
      }

      options.drawings.push(drawing);
      rels.push({
        Id: drawing.rId,
        Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
        Target: drawingRelTargetFromWorksheet(drawing.name)
      });
    }

    // Handle programmatic charts (from worksheet.addChart API) that are NOT already
    // in the drawing. Charts loaded from XLSX are already in drawing.anchors with
    // chartNumber — only add truly new charts.
    if (model.charts && model.charts.length > 0) {
      // Collect chartNumbers already present in the drawing
      const existingChartNumbers = new Set<number>();
      const existingChartExNumbers = new Set<number>();
      if (model.drawing?.anchors) {
        for (const a of model.drawing.anchors) {
          if (a.chartNumber) {
            existingChartNumbers.add(a.chartNumber);
          }
          if (a.chartExNumber) {
            existingChartExNumbers.add(a.chartExNumber);
          }
        }
      }

      // `c` is a model.charts element (prepare()-model substructure); kept
      // `any` until that model is typed.
      const newCharts = model.charts.filter((c: any) => {
        if (c.chartNumber && !existingChartNumbers.has(c.chartNumber)) {
          return true;
        }
        if (c.chartExNumber && !existingChartExNumbers.has(c.chartExNumber)) {
          return true;
        }
        return false;
      });

      if (newCharts.length > 0) {
        // Ensure a drawing exists
        if (!model.drawing) {
          model.drawing = {
            anchors: [],
            rels: [],
            rId: nextRid(rels),
            name: `drawing${++options.drawingsCount}`
          };
          options.drawings.push(model.drawing);
          rels.push({
            Id: model.drawing.rId,
            Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
            Target: drawingRelTargetFromWorksheet(model.drawing.name)
          });
        }

        const drawing = model.drawing;
        for (const chartAnchor of newCharts) {
          // Chart `ChartAnchorModel.range` stores absolute position
          // (`pos.x/y`) and extent (`ext.cx/cy`) in EMU — the native
          // OOXML unit. The drawing xform pipeline (PosXform,
          // ExtXform) expects pixels at 96 dpi (the image convention
          // — `ext.width/height`) and multiplies by `EMU_PER_PIXEL_AT_96_DPI`
          // on render. Normalise at this boundary: convert the EMU
          // values to pixels so downstream xforms re-convert to EMU
          // without doubling.
          //
          // Without this conversion an absolute-anchored chart wrote
          // `<xdr:pos x="8709660000" y="8709660000"/>` for a 914400
          // EMU position (a 9525× overshoot) and
          // `<xdr:ext cx="NaN" cy="NaN"/>` because `ext` carried
          // `{ cx, cy }` keys but ExtXform looked for `{ width,
          // height }`.
          const normalizedRange: Record<string, unknown> = { ...chartAnchor.range };
          if (chartAnchor.range.pos) {
            normalizedRange.pos = {
              x: emuToPx(chartAnchor.range.pos.x),
              y: emuToPx(chartAnchor.range.pos.y)
            };
          }
          if (chartAnchor.range.ext && chartAnchor.range.ext.cx !== undefined) {
            normalizedRange.ext = {
              width: emuToPx(chartAnchor.range.ext.cx),
              height: emuToPx(chartAnchor.range.ext.cy)
            };
          }
          const chartRId = nextRid(drawing.rels);
          if (chartAnchor.chartExNumber) {
            drawing.rels.push({
              Id: chartRId,
              Type: RelType.ChartEx,
              Target: chartExRelTargetFromDrawing(chartAnchor.chartExNumber)
            });
            drawing.anchors.push({
              range: normalizedRange,
              chartExNumber: chartAnchor.chartExNumber,
              alternateContent: { requires: "cx1" },
              graphicFrame: {
                rId: chartRId,
                isChartEx: true,
                name: `Chart ${chartAnchor.chartExNumber}`
              }
            });
          } else {
            drawing.rels.push({
              Id: chartRId,
              Type: RelType.Chart,
              Target: chartRelTargetFromDrawing(chartAnchor.chartNumber)
            });
            drawing.anchors.push({
              range: normalizedRange,
              chartNumber: chartAnchor.chartNumber,
              graphicFrame: {
                rId: chartRId,
                name: `Chart ${chartAnchor.chartNumber}`
              }
            });
          }
        }
      }
    }

    // Split `model.media` (a discriminated union keyed by `type`) into the four
    // concrete member types so each downstream branch is typed.
    //
    // NOTE: `imageMedia` is typed as the `ImageModel` `image` member here, but it
    // flows into `buildDrawingAnchorsAndRels`, whose `ImageMedium.range` is the
    // looser `DrawingRange` whose `ext` requires `{ width: number; height: number }`
    // (or `{ cx; cy }`), while `ImageRangeModel.ext` is `{ width?; height? }`. The
    // two are NOT assignable (optional vs required ext dims), so the call site below
    // bridges via `unknown`. Unifying `ImageRangeModel`/`DrawingRange` is a separate
    // drawing-subsystem refactor; until then the bridge cast is explicit and local.
    const backgroundMedia: Extract<ImageModel, { type: "background" }>[] = [];
    const imageMedia: Extract<ImageModel, { type: "image" }>[] = [];
    const watermarkMedia: Extract<ImageModel, { type: "watermark" }>[] = [];
    const headerImageMedia: Extract<ImageModel, { type: "headerImage" }>[] = [];
    (model.media as ImageModel[]).forEach(medium => {
      if (medium.type === "background") {
        backgroundMedia.push(medium);
      } else if (medium.type === "image") {
        imageMedia.push(medium);
      } else if (medium.type === "watermark") {
        watermarkMedia.push(medium);
      } else if (medium.type === "headerImage") {
        headerImageMedia.push(medium);
      }
    });

    // Handle background images. Background pictures are always embedded —
    // external (linked) images are rejected in addBackgroundImage because Excel
    // drops a background whose relationship uses TargetMode="External".
    backgroundMedia.forEach(medium => {
      const bookImage = options.media[medium.imageId];
      // Guard against an invalid imageId — same as the image/watermark paths.
      if (!bookImage) {
        return;
      }
      const rId = nextRid(rels);
      rels.push({
        Id: rId,
        Type: RelType.Image,
        Target: resolveMediaTarget(bookImage)
      });
      model.background = { rId };
      model.image = bookImage;
    });

    // Handle embedded images — create drawing model using shared utility
    if (imageMedia.length > 0) {
      let { drawing } = model;
      if (!drawing) {
        drawing = model.drawing = {
          rId: nextRid(rels),
          name: `drawing${++options.drawingsCount}`,
          anchors: [],
          rels: []
        };
        options.drawings.push(drawing);
        rels.push({
          Id: drawing.rId,
          Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
          Target: drawingRelTargetFromWorksheet(drawing.name)
        });
      }

      // Bridge to the drawing subsystem's looser media shape — see the NOTE on
      // `imageMedia` above. `ImageRangeModel.ext` (`{ width?; height? }`) is not
      // assignable to `DrawingRange.ext` (`{ width; height }` | `{ cx; cy }`),
      // so cross via `unknown`. The runtime shapes are compatible.
      const result = buildDrawingAnchorsAndRels(
        imageMedia as unknown as Parameters<typeof buildDrawingAnchorsAndRels>[0],
        drawing.rels,
        {
          getBookImage: id => options.media[id as number],
          nextRId: currentRels => nextRid(currentRels)
        }
      );
      drawing.anchors.push(...result.anchors);
      drawing.rels = result.rels;
    }

    // Handle watermark overlay images — placed as a full-sheet drawing with transparency
    if (watermarkMedia.length > 0) {
      let { drawing } = model;
      if (!drawing) {
        drawing = model.drawing = {
          rId: nextRid(rels),
          name: `drawing${++options.drawingsCount}`,
          anchors: [],
          rels: []
        };
        options.drawings.push(drawing);
        rels.push({
          Id: drawing.rId,
          Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
          Target: drawingRelTargetFromWorksheet(drawing.name)
        });
      }

      // `buildWatermarkOverlayAnchors` rather than the arithmetic inline, because the XLSB writer needs
      // the identical picture and had nothing of the sort — it wrote an overlay watermark into the
      // header/footer VML instead.
      drawing.anchors.push(
        ...buildWatermarkOverlayAnchors(
          watermarkMedia as { imageId: string | number; opacity?: number }[],
          {
            getBookImage: id => options.media[id as number],
            nextRId: () => nextRid(drawing!.rels),
            extent: {
              right: model.dimensions?.model?.right,
              bottom: model.dimensions?.model?.bottom
            }
          },
          drawing.rels
        )
      );
    }

    // Handle user-drawn shapes — anchored drawing parts with no media/rel.
    const shapes = model.shapes ?? [];
    if (shapes.length > 0) {
      let { drawing } = model;
      if (!drawing) {
        drawing = model.drawing = {
          rId: nextRid(rels),
          name: `drawing${++options.drawingsCount}`,
          anchors: [],
          rels: []
        };
        options.drawings.push(drawing);
        rels.push({
          Id: drawing.rId,
          Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
          Target: drawingRelTargetFromWorksheet(drawing.name)
        });
      }

      // Through `buildShapeAnchors`, which the XLSB writer also calls. Sixty inline lines here was the
      // reason that writer had no shapes: the anchoring arithmetic had one home and it was this file.
      drawing.anchors.push(...buildShapeAnchors(shapes, drawing.anchors.length));
    }

    if (headerImageMedia.length > 0) {
      // One shape for each page set the picture is on, named for its section and pages (`LH`, `LHEVEN`, `LHFIRST`).
      const preparedImages = headerImageMedia
        .flatMap(medium =>
          headerImagePages(medium.applyTo, model.headerFooter).map(pages => ({ medium, pages }))
        )
        .flatMap(({ medium, pages }, index) => {
          const bookImage = options.media[medium.imageId];
          return bookImage
            ? [
                {
                  imageId: medium.imageId,
                  bookImage,
                  imageRelId: `rId${index + 1}`,
                  position: headerImageShapeName(medium.position ?? "CH", pages),
                  headerWidth: medium.headerWidth,
                  headerHeight: medium.headerHeight,
                  vmlShape: medium.vmlShape
                }
              ]
            : [];
        });
      if (preparedImages.length > 0) {
        const rIdVml = nextRid(rels);
        rels.push({
          Id: rIdVml,
          Type: RelType.VmlDrawing,
          Target: vmlDrawingHFRelTargetFromWorksheet(fileIndex)
        });
        // Store header image info on the model for the VML writer and worksheet render
        model.headerImages = preparedImages;
        // One shape per section — the VML writer keeps the last image declared for each.
        model.headerImageShapeIds = allocateVmlShapeIds(vmlShapeIdSpace(options), {
          count: new Set(preparedImages.map(image => image.position)).size
        }).free;
        model.headerImage = {
          vmlRelId: rIdVml,
          ...preparedImages[0]
        };

        // Flag for content-types registration
        options.hasHeaderWatermark = true;

        // The `&G` placeholder is owned by the worksheet API
        // (`addWatermark`) and by the parsed source file, so the writer never
        // synthesises header/footer fields here. Emitting them in two places
        // let the two rules drift apart (e.g. a footer-positioned image that
        // the writer still announced in the centre header).
        if (!model.headerFooter) {
          model.headerFooter = {};
        }
      }
    }

    // prepare tables
    model.tables.forEach(table => {
      // relationships
      const rId = nextRid(rels);
      table.rId = rId;
      rels.push({
        Id: rId,
        Type: RelType.Table,
        Target: tableRelTargetFromWorksheet(table.target)
      });

      // dynamic styles
      table.columns.forEach(column => {
        const { style } = column;
        if (style) {
          column.dxfId = options.styles.addDxfStyle(style);
        }
      });
    });

    // prepare pivot tables
    (model.pivotTables ?? []).forEach((pivotTable: { tableNumber: number }) => {
      rels.push({
        Id: nextRid(rels),
        Type: RelType.PivotTable,
        Target: pivotTableRelTargetFromWorksheet(pivotTable.tableNumber)
      });
    });

    // The sheet's notes and form controls share one VML part, so they share its shape-id blocks. The
    // controls keep the ids they were read or created with unless another part of the workbook already
    // holds those blocks; a copy carries a renumbered id, so the live checkbox is not touched.
    if (model.comments.length > 0 || hasVmlControls(model)) {
      const controls = model.formControls ?? [];
      const legacy: LegacyControlModel[] = model.legacyControls ?? [];
      const ids = allocateVmlShapeIds(vmlShapeIdSpace(options), {
        owner: model,
        fixed: [
          ...controls.map((control: { shapeId: number }) => control.shapeId),
          ...legacy.map(control => control.shapeId)
        ],
        count: model.comments.length
      });
      // A control without a name of its own is named after its place in its block ("Check Box 3"), so
      // the renumbered copy takes the name the id it was read or created with gives it.
      model.formControls = controls.map(
        (control: { shapeId: number; name?: string }, index: number) =>
          control.shapeId === ids.fixed[index]
            ? control
            : {
                ...control,
                shapeId: ids.fixed[index],
                name: control.name || defaultCheckboxName(control.shapeId)
              }
      );
      // A preserved control is written from a copy for the same reason; its own model is never touched.
      model.legacyControls = legacy.map((control, index): PreparedLegacyControl => ({
        ...control,
        shapeId: ids.fixed[controls.length + index]
      }));
      model.vmlShapeIds = ids.free;
    }

    // prepare form controls (legacy checkboxes and the controls kept as read)
    // Form controls share the VML file with comments, but need separate ctrlProp relationships
    if (hasVmlControls(model)) {
      // Ensure a DrawingML drawing part exists for form controls.
      // Excel often repairs sheets that have legacy controls but no <drawing> part.
      let { drawing } = model;
      if (!drawing) {
        drawing = model.drawing = {
          rId: nextRid(rels),
          name: `drawing${++options.drawingsCount}`,
          anchors: [],
          rels: []
        };
        options.drawings.push(drawing);
        rels.push({
          Id: drawing.rId,
          Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
          Target: drawingRelTargetFromWorksheet(drawing.name)
        });
      }

      // If no comments, we need to add the VML drawing relationship for form controls
      if (model.comments.length === 0) {
        rels.push({
          Id: nextRid(rels),
          Type: RelType.VmlDrawing,
          Target: vmlDrawingRelTargetFromWorksheet(fileIndex)
        });
      }

      // Add ctrlProp relationships for each form control, then the hidden DrawingML anchors that
      // bridge to their VML shapes. The anchors come from `buildFormControlAnchors`, which the XLSB
      // writer also calls — the `spid` link between an anchor and its VML shape is exactly the kind of
      // detail two implementations get differently.
      const addCtrlProp = (control: { ctrlPropId?: number; ctrlPropRelId?: string }) => {
        const globalCtrlPropId = options.formControlRefs.length + 1;
        control.ctrlPropId = globalCtrlPropId;
        const relId = nextRid(rels);
        control.ctrlPropRelId = relId;
        rels.push({
          Id: relId,
          Type: RelType.CtrlProp,
          Target: ctrlPropRelTargetFromWorksheet(globalCtrlPropId)
        });
        options.formControlRefs.push(globalCtrlPropId);
      };
      const checkboxes = model.formControls ?? [];
      checkboxes.forEach(addCtrlProp);
      // A preserved control's `<control>` is written when what its `r:id` reached is written too: its
      // ctrlProp part, re-numbered here, or a preserved part (an ActiveX control's) whose relationship
      // the sheet keeps. Without either the entry would dangle, so only the shape is kept.
      const legacy: PreparedLegacyControl[] = model.legacyControls ?? [];
      for (const control of legacy) {
        if (control.control === undefined) {
          continue;
        }
        if (control.ctrlPropXml !== undefined) {
          addCtrlProp(control);
          continue;
        }
        const rId = String(control.control.attrs["r:id"] ?? "");
        if ((model.opaqueRels ?? []).some((rel: { id: string }) => rel.id === rId)) {
          control.ctrlPropRelId = opaqueIdRemap.get(rId) ?? rId;
        }
      }
      drawing.anchors.push(
        ...buildFormControlAnchors(
          [...checkboxes, ...legacy.filter(control => control.ctrlPropRelId !== undefined)],
          drawing.anchors.length
        )
      );
    }

    // **A drawing with nothing left in it is not written.** A drawing read from a file is carried
    // through every write, and once its last picture is removed nothing above puts an anchor back —
    // so an empty `<xdr:wsDr/>` was written with its relationship and the sheet's `<drawing>` naming it.
    // Everything that lives in a drawing (pictures, charts, shapes, groups, control bridges) has been
    // added by now, so an empty one is empty for good.
    if (model.drawing && (model.drawing.anchors ?? []).length === 0) {
      const empty = model.drawing;
      const relIndex = rels.findIndex(rel => rel.Id === empty.rId);
      if (relIndex !== -1) {
        rels.splice(relIndex, 1);
      }
      const drawingIndex = options.drawings.indexOf(empty);
      if (drawingIndex !== -1) {
        options.drawings.splice(drawingIndex, 1);
      }
      model.drawing = undefined;
    }
  }

  render(xmlStream, model) {
    xmlStream.openXml(StdDocAttributes);
    const worksheetAttrs: Record<string, string> = {
      ...WorkSheetXform.WORKSHEET_ATTRIBUTES,
      ...model.worksheetNamespaceAttributes
    };
    if (model.worksheetMcIgnorable) {
      worksheetAttrs["mc:Ignorable"] = [
        ...new Set(
          `${worksheetAttrs["mc:Ignorable"]} ${model.worksheetMcIgnorable}`.trim().split(/\s+/)
        )
      ].join(" ");
    }
    if (hasVmlControls(model)) {
      worksheetAttrs["xmlns:x14"] = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
      worksheetAttrs["xmlns:xdr"] =
        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
      worksheetAttrs["mc:Ignorable"] = [
        ...new Set(`${worksheetAttrs["mc:Ignorable"]} x14`.trim().split(/\s+/))
      ].join(" ");
    }
    xmlStream.openNode("worksheet", worksheetAttrs);

    const sheetFormatPropertiesModel = model.properties
      ? {
          ...keptOnly(model.properties),
          defaultRowHeight: model.properties.defaultRowHeight,
          dyDescent: model.properties.dyDescent,
          outlineLevelCol: model.properties.outlineLevelCol,
          outlineLevelRow: model.properties.outlineLevelRow,
          customHeight: model.properties.customHeight,
          ...(model.properties.defaultColWidth
            ? { defaultColWidth: model.properties.defaultColWidth }
            : {}),
          ...(model.properties.baseColWidth === undefined
            ? {}
            : { baseColWidth: model.properties.baseColWidth })
        }
      : undefined;
    const sheetPropertiesModel = {
      ...keptOnly(model.properties),
      codeName: model.properties?.codeName,
      outlineProperties: model.properties && model.properties.outlineProperties,
      tabColor: model.properties && model.properties.tabColor,
      pageSetup:
        model.pageSetup &&
        (model.pageSetup.fitToPage || hasKeptAttributes(model.pageSetup, "pageSetUpPr"))
          ? {
              ...keptOnly(model.pageSetup),
              fitToPage: model.pageSetup.fitToPage
            }
          : undefined
    };
    const pageMarginsModel = model.pageSetup && model.pageSetup.margins;
    const printOptionsModel = {
      ...keptOnly(model.pageSetup),
      showRowColHeaders: model.pageSetup && model.pageSetup.showRowColHeaders,
      showGridLines: model.pageSetup && model.pageSetup.showGridLines,
      horizontalCentered: model.pageSetup && model.pageSetup.horizontalCentered,
      verticalCentered: model.pageSetup && model.pageSetup.verticalCentered
    };
    const sheetProtectionModel = model.sheetProtection;

    this.map.sheetPr.render(xmlStream, sheetPropertiesModel);
    this.map.dimension.render(xmlStream, model.dimensions);
    this.map.sheetViews.render(xmlStream, model.views);
    this.map.sheetFormatPr.render(xmlStream, sheetFormatPropertiesModel);
    this.map.cols.render(xmlStream, model.cols);
    this.map.sheetData.render(xmlStream, model.rows);
    const sheetCalcPr = model.keptAttributes?.sheetCalcPr;
    if (sheetCalcPr !== undefined) {
      xmlStream.leafNode("sheetCalcPr", sheetCalcPr);
    }
    this.map.sheetProtection.render(xmlStream, sheetProtectionModel); // Note: must be after sheetData and before autoFilter
    (this.map.autoFilter as AutoFilterXform).render(
      xmlStream,
      model.autoFilter,
      model.autoFilterCriteria
    );
    if (
      model.sortStateXml &&
      (model.sortStateAutoFilterRef === undefined ||
        (model.autoFilter &&
          model.sortStateAutoFilterRef === resolveAutoFilterRef(model.autoFilter)))
    ) {
      xmlStream.writeRaw(model.sortStateXml);
    }
    this.map.mergeCells.render(xmlStream, model.mergeCells);
    this.map.conditionalFormatting.render(xmlStream, model.conditionalFormattings); // Note: must be before dataValidations
    this.dataValidations.render(
      xmlStream,
      model.dataValidations,
      model.date1904 === true,
      model.keptAttributes?.dataValidations
    );

    // For some reason hyperlinks have to be after the data validations
    this.map.hyperlinks.render(xmlStream, model.hyperlinks);

    this.map.printOptions.render(xmlStream, printOptionsModel); // Note: must be before pageMargins
    this.map.pageMargins.render(xmlStream, pageMarginsModel);
    this.map.pageSetup.render(xmlStream, model.pageSetup);
    this.map.headerFooter.render(xmlStream, model.headerFooter);
    this.map.rowBreaks.render(xmlStream, model.rowBreaks);
    this.map.colBreaks.render(xmlStream, model.colBreaks);
    // `ignoredErrors` must precede `drawing` per ECMA-376 §18.3.1.99
    // CT_Worksheet (… colBreaks, customProperties, cellWatches,
    // ignoredErrors, smartTags, drawing, legacyDrawing, …). Emitting
    // it after `controls` produced out-of-order XML that strict
    // validators reject and some Excel builds repair on open
    // (dropping the ignoredErrors block entirely). Previously the
    // comment on this call claimed the opposite order — it was
    // factually wrong.
    this.map.ignoredErrors.render(xmlStream, model.ignoredErrors);
    this.map.drawing.render(xmlStream, model.drawing); // Note: must be after rowBreaks/colBreaks

    // ECMA-376 §18.3.1.99 CT_Worksheet child sequence is:
    //   … drawing → legacyDrawing → legacyDrawingHF → drawingHF → picture → oleObjects → controls →
    //   webPublishItems → tableParts → extLst
    // `legacyDrawing` and `legacyDrawingHF` therefore MUST be emitted
    // before the background `<picture>` element. The previous order here
    // had picture before legacyDrawing, which validates against strict
    // OOXML checkers as out-of-order and was the root cause of several
    // "Excel needs to repair" reports.
    if (model.rels) {
      // Add a <legacyDrawing /> node for each VML drawing relationship (comments and/or form controls).
      model.rels.forEach(rel => {
        if (rel.Type === RelType.VmlDrawing) {
          // Skip VML rels that are for header images (they use legacyDrawingHF instead)
          if (model.headerImage && rel.Id === model.headerImage.vmlRelId) {
            return;
          }
          xmlStream.leafNode("legacyDrawing", { "r:id": rel.Id });
        }
      });
    }

    // legacyDrawingHF — VML drawing for header/footer images (watermark in header mode)
    if (model.headerImage) {
      xmlStream.leafNode("legacyDrawingHF", { "r:id": model.headerImage.vmlRelId });
    }

    // Background image: must be emitted AFTER drawing/legacyDrawing per
    // the CT_Worksheet sequence noted above.
    this.map.picture.render(xmlStream, model.background);

    // Controls section for legacy form controls (checkboxes, etc.)
    // Excel expects <controls> entries that reference ctrlProp relationships.
    const legacyEntries = ((model.legacyControls ?? []) as PreparedLegacyControl[]).filter(
      control => control.control !== undefined && control.ctrlPropRelId !== undefined
    );
    if ((model.formControls?.length ?? 0) > 0 || legacyEntries.length > 0) {
      xmlStream.openNode("mc:AlternateContent");
      xmlStream.openNode("mc:Choice", { Requires: "x14" });
      xmlStream.openNode("controls");

      for (const control of model.formControls ?? []) {
        if (!control.ctrlPropRelId) {
          continue;
        }

        const defaultName = defaultCheckboxName(control.shapeId);
        xmlStream.openNode("mc:AlternateContent");
        xmlStream.openNode("mc:Choice", { Requires: "x14" });
        xmlStream.openNode("control", {
          shapeId: control.shapeId,
          "r:id": control.ctrlPropRelId,
          name: control.name || defaultName
        });
        xmlStream.openNode("controlPr", {
          locked: 0,
          defaultSize: 0,
          print: control.print ? 1 : 0,
          autoFill: 0,
          autoLine: 0,
          autoPict: 0
        });
        const placement = formCheckboxPlacement(control);
        xmlStream.openNode("anchor", {
          moveWithCells: placement === "absolute" ? undefined : 1,
          sizeWithCells: placement === "twoCell" ? 1 : undefined
        });
        xmlStream.openNode("from");
        xmlStream.leafNode("xdr:col", undefined, control.tl.col);
        xmlStream.leafNode("xdr:colOff", undefined, control.tl.colOff);
        xmlStream.leafNode("xdr:row", undefined, control.tl.row);
        xmlStream.leafNode("xdr:rowOff", undefined, control.tl.rowOff);
        xmlStream.closeNode();
        xmlStream.openNode("to");
        xmlStream.leafNode("xdr:col", undefined, control.br.col);
        xmlStream.leafNode("xdr:colOff", undefined, control.br.colOff);
        xmlStream.leafNode("xdr:row", undefined, control.br.row);
        xmlStream.leafNode("xdr:rowOff", undefined, control.br.rowOff);
        xmlStream.closeNode(); // to
        xmlStream.closeNode(); // anchor
        xmlStream.closeNode(); // controlPr
        xmlStream.closeNode(); // control
        xmlStream.closeNode(); // mc:Choice
        xmlStream.leafNode("mc:Fallback");
        xmlStream.closeNode(); // mc:AlternateContent
      }

      const echo = new GenericEchoXform("control");
      for (const control of legacyEntries) {
        xmlStream.openNode("mc:AlternateContent");
        xmlStream.openNode("mc:Choice", { Requires: "x14" });
        echo.render(xmlStream, {
          ...control.control!,
          attrs: {
            ...control.control!.attrs,
            shapeId: String(control.shapeId),
            "r:id": control.ctrlPropRelId!
          }
        });
        xmlStream.closeNode(); // mc:Choice
        xmlStream.leafNode("mc:Fallback");
        xmlStream.closeNode(); // mc:AlternateContent
      }

      xmlStream.closeNode();
      xmlStream.closeNode();
      xmlStream.leafNode("mc:Fallback");
      xmlStream.closeNode();
    }

    // `ignoredErrors` is rendered earlier (before `drawing`) per
    // ECMA-376 §18.3.1.99 schema order — see the block above
    // `this.map.drawing.render(...)`. Only `tableParts` and `extLst`
    // remain in this tail section.
    this.map.tableParts.render(xmlStream, model.tables);

    // extLst should be the last element in the worksheet.
    this.map.extLst.render(xmlStream, model);

    xmlStream.closeNode();
  }

  /**
   * Whether `<sheetData>` keeps a parsed row ({@link rowModelIsHeld}), counting it — with a cell or without one —
   * against the read's limits as it does. `reconcile` counts the sheet whole, the cells its merges and notes add
   * included.
   */
  private admitRow(row: RowModel): boolean {
    if (!rowModelIsHeld(row)) {
      return false;
    }
    tallyRow(this.rowTally, row.number, row.cells.length > 0);
    return true;
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    if (node.name === "worksheet") {
      Object.values(this.map).forEach((xform: BaseXform) => {
        xform.reset();
      });
      this.rowTally = startRowTally(this.limits);
      this.namespaceAttributes = Object.fromEntries(
        Object.entries(node.attributes).filter(
          ([key]) => key.startsWith("xmlns:") && !(key in WorkSheetXform.WORKSHEET_ATTRIBUTES)
        )
      ) as Record<string, string>;
      const extraIgnorable = (node.attributes["mc:Ignorable"] ?? "")
        .split(/\s+/)
        .filter(token => token && token !== "x14ac");
      this.mcIgnorable = extraIgnorable.length > 0 ? extraIgnorable.join(" ") : undefined;
      this.sheetCalcPr = undefined;
      (this.map.dataValidations as DataValidationsXform).containerKept = undefined;
      return true;
    }

    // Nothing in the model is `<sheetCalcPr>`'s, so the element is kept whole: it has attributes only.
    if (node.name === "sheetCalcPr") {
      this.sheetCalcPr =
        keepAttributes(node.attributes, NOTHING_MODELLED, KEPT_ATTRIBUTE_DEFAULTS.sheetCalcPr) ??
        {};
      return true;
    }

    if (this.map[node.name] && !this.ignoreNodes.includes(node.name)) {
      this.parser = this.map[node.name];
      this.parser.parseOpen(node);
    }
    return true;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case "worksheet": {
        const properties = this.map.sheetFormatPr.model || {};
        if (this.map.sheetPr.model && this.map.sheetPr.model.tabColor) {
          properties.tabColor = this.map.sheetPr.model.tabColor;
        }
        if (this.map.sheetPr.model && this.map.sheetPr.model.outlineProperties) {
          properties.outlineProperties = this.map.sheetPr.model.outlineProperties;
        }
        if (this.map.sheetPr.model?.codeName !== undefined) {
          properties.codeName = this.map.sheetPr.model.codeName;
        }
        // One object holds what `<sheetFormatPr>` and `<sheetPr>` each kept.
        mergeKeptAttributes(properties, this.map.sheetPr.model);
        const sheetProperties = {
          fitToPage:
            (this.map.sheetPr.model &&
              this.map.sheetPr.model.pageSetup &&
              this.map.sheetPr.model.pageSetup.fitToPage) ||
            false,
          margins: this.map.pageMargins.model
        };
        const pageSetup = mergeKeptAttributes(
          Object.assign(sheetProperties, this.map.pageSetup.model, this.map.printOptions.model),
          this.map.sheetPr.model?.pageSetup,
          this.map.pageSetup.model,
          this.map.printOptions.model
        );
        const conditionalFormattings = mergeConditionalFormattings(
          this.map.conditionalFormatting.model,
          this.map.extLst.model && this.map.extLst.model["x14:conditionalFormattings"]
        );
        this.model = {
          dimensions: this.map.dimension.model,
          cols: this.map.cols.model,
          rows: this.map.sheetData.model,
          // The rectangles this sheet's styled blanks collapsed into, closed here because a rectangle is only final once
          // no further row can extend it. Absent unless the read asked for the collapse.
          ...(this.styledBlanks === undefined
            ? {}
            : { styledBlankRanges: this.styledBlanks.ranges() }),
          mergeCells: this.map.mergeCells.model,
          hyperlinks: this.map.hyperlinks.model,
          dataValidations: mergeDataValidations(
            this.map.dataValidations.model,
            this.map.extLst.model?.x14DataValidations?.model
          ),
          properties,
          views: this.map.sheetViews.model,
          pageSetup,
          headerFooter: this.map.headerFooter.model,
          background: this.map.picture.model,
          drawing: this.map.drawing.model,
          legacyDrawingHF: this.map.legacyDrawingHF.model,
          tables: this.map.tableParts.model,
          // The sparkline extension, reached the same way `x14:conditionalFormattings` is. Without this the
          // block was parsed and then thrown away at the last step, which is the same defect one level up from
          // the one in `ext-lst-xform.ts`.
          ...(this.map.extLst.model?.sparklineGroups === undefined
            ? {}
            : { sparklineGroups: this.map.extLst.model.sparklineGroups }),
          conditionalFormattings,
          rowBreaks: this.map.rowBreaks.model ?? [],
          colBreaks: this.map.colBreaks.model ?? [],
          ignoredErrors: this.map.ignoredErrors.model ?? []
        };
        if (this.map.controls.model?.length) {
          this.model.controlEntries = this.map.controls.model;
        }
        // The `x14` container's settings (`disablePrompts`, …) are the sheet's too: kept with the classic container's,
        // which states the same settings and wins where both state one.
        const classicKept = (this.map.dataValidations as DataValidationsXform).containerKept;
        const x14Kept = this.map.extLst.model?.x14DataValidations?.containerKept;
        const containerKept =
          classicKept === undefined && x14Kept === undefined
            ? undefined
            : { ...x14Kept, ...classicKept };
        if (containerKept !== undefined || this.sheetCalcPr !== undefined) {
          this.model.keptAttributes = {
            ...(containerKept === undefined ? {} : { dataValidations: containerKept }),
            ...(this.sheetCalcPr === undefined ? {} : { sheetCalcPr: this.sheetCalcPr })
          };
        }

        if (this.map.autoFilter.model) {
          this.model.autoFilter = this.map.autoFilter.model;
          // Filter criteria are not part of the public `autoFilter` range
          // model; carry them separately so a save can replay them.
          const { criteria } = this.map.autoFilter as AutoFilterXform;
          if (criteria) {
            this.model.autoFilterCriteria = criteria;
          }
        }
        if (this.namespaceAttributes && Object.keys(this.namespaceAttributes).length > 0) {
          this.model.worksheetNamespaceAttributes = this.namespaceAttributes;
        }
        if (this.mcIgnorable) {
          this.model.worksheetMcIgnorable = this.mcIgnorable;
        }
        if (this.map.sortState.model) {
          // The sort the user last applied. Not modelled, so preserved as XML.
          this.model.sortStateXml = this.map.sortState.model;
          if (this.map.autoFilter.model) {
            this.model.sortStateAutoFilterRef = resolveAutoFilterRef(this.map.autoFilter.model);
          }
        }
        if (this.map.sheetProtection.model) {
          this.model.sheetProtection = this.map.sheetProtection.model;
        }
        // A setting outside the format's vocabulary is read as absent and kept as read, so that writing the sheet back
        // neither refuses a value the caller never set nor loses one the file had. `readWithDiagnostics` reports it.
        // Every value this reader parses has text to keep; what is dropped is an item Office refuses whole (a page
        // break that starts after it ends). The part does not know its sheet's name, so each line is worded after it
        // — `": rowBreaks[0].min …"`, a `DroppedWhenRead` detail — and the read reports it under the name (`reconcile`).
        const dropped = setAsideInvalidSheetSettings("", this.model);
        if (dropped.length > 0) {
          this.model.droppedSettings = dropped;
        }

        return false;
      }

      default:
        // not quite sure how we get here!
        return true;
    }
  }

  reconcile(model, options) {
    // Build rel index first, then process comments and VML in two passes so
    // that the result is independent of the order rels appear in the file.
    const relList = model.relationships ?? [];
    const rels = relList.reduce((h, rel) => {
      h[rel.Id] = rel;
      return h;
    }, {});

    // Pass 1: resolve comments
    for (const rel of relList) {
      if (rel.Type === RelType.Comments) {
        const resolvedPath = resolveRelTarget("xl/worksheets/", rel.Target);
        const commentEntry = options.comments?.[resolvedPath];
        if (commentEntry) {
          model.comments = commentEntry.comments;
        }
      }
    }

    // Pass 2: merge VML note metadata (requires model.comments from pass 1)
    if (model.comments && model.comments.length) {
      for (const rel of relList) {
        if (rel.Type === RelType.VmlDrawing) {
          const resolvedVmlPath = resolveRelTarget("xl/worksheets/", rel.Target);
          const vmlEntry = options.vmlDrawings?.[resolvedVmlPath];
          if (vmlEntry) {
            // Build a ref-keyed map from VML comments for order-independent merge.
            // Fall back to index-based merge if VML entries lack row/col.
            const vmlComments = vmlEntry.comments;
            // Value type is the VML comment element from `options.vmlDrawings`;
            // `any` because `options` is the untyped prepare()/render() bag.
            const vmlByRef: Record<string, any> = {};
            let hasRefInfo = false;
            for (const vc of vmlComments) {
              if (vc.row != null && vc.col != null) {
                const ref = colCache.encodeAddress(vc.row, vc.col);
                vmlByRef[ref] = vc;
                hasRefInfo = true;
              }
            }

            const pixels = modelSheetPixels(model);
            const merge = (comment: any, shape: VmlNoteShape): void => {
              const cell = colCache.decodeAddress(comment.ref);
              comment.note = withVmlNote(
                comment.note ?? {},
                shape,
                { row: cell.row - 1, col: cell.col - 1 },
                pixels
              );
            };
            if (hasRefInfo) {
              // Merge by cell reference (robust against order differences)
              for (const comment of model.comments) {
                const vml = vmlByRef[comment.ref];
                if (vml) {
                  merge(comment, vml);
                }
              }
            } else {
              // Fallback: index-based merge for VML files without row/col
              model.comments.forEach((comment, index) => {
                if (index < vmlComments.length) {
                  merge(comment, vmlComments[index]);
                }
              });
            }
          }
        }
      }
    }
    // Legacy form controls: the VML shape draws a control and says most of what it is; the sheet's
    // `<controls>` entry names it and anchors it exactly; its ctrlProp part holds the state Excel 2010+
    // reads. All three are joined here, the VML first because a control without a shape is not drawn.
    const sheetVml = relList
      .filter(
        rel =>
          rel.Type === RelType.VmlDrawing &&
          rel.TargetMode !== "External" &&
          rel.Id !== model.legacyDrawingHF?.rId
      )
      .map(rel => options.vmlDrawings?.[resolveRelTarget("xl/worksheets/", rel.Target)]);
    const vmlControls = sheetVml.flatMap(vml => vml?.formControls ?? []);
    const ctrlPropFor = (rId: string) => {
      const rel = rels[rId];
      return rel?.Type === RelType.CtrlProp
        ? options.ctrlProps?.[resolveRelTarget("xl/worksheets/", rel.Target)]
        : undefined;
    };
    if (vmlControls.length > 0) {
      model.formControls = joinFormControls(vmlControls, model.controlEntries ?? [], ctrlPropFor);
    }
    // Every other control — a button, a list box, a spinner — is kept whole, so the regenerated VML and
    // `<controls>` carry it too.
    const legacyControls = sheetVml.flatMap(vml => vml?.legacyControls ?? []);
    if (legacyControls.length > 0) {
      model.legacyControls = joinLegacyControls(
        legacyControls,
        model.controlEntries ?? [],
        ctrlPropFor
      );
    }
    delete model.controlEntries;

    // **Attached by address after the cell pass, not looked up by every cell.** The per-cell lookup ran once per cell
    // whether or not the sheet had a single hyperlink or comment; measured on a 3.4M-cell sheet with neither, it was
    // about a second of a 4.8 s read. See `attachAnnotations`.
    const commentsMap = new Map<string, unknown>();
    for (const comment of model.comments ?? []) {
      if (comment.ref) {
        commentsMap.set(comment.ref, comment);
      }
    }
    // A link over one cell is matched to that cell, which carries it when it holds text or a formula; a link over a
    // range, or a destination the part does not resolve, is not matched to anything. See `core/hyperlink.ts`.
    const hyperlinkMap = new Map<string, SheetHyperlink>();
    const sheetLinks: SheetHyperlink[] = [];
    for (const hyperlink of model.hyperlinks ?? []) {
      let destination: { target: string; location?: string } | { location: string } | undefined;
      if (hyperlink.rId) {
        // External link: resolve target from relationship, with the place inside it kept apart when one is given —
        // the two are written back the same way, and `target#location` as one string would not be.
        const rel = rels[hyperlink.rId];
        if (rel) {
          destination =
            hyperlink.location === undefined
              ? { target: rel.Target }
              : { target: rel.Target, location: hyperlink.location };
        }
      } else if (hyperlink.target) {
        // Internal link: target was restored from location attribute (with "#" prefix)
        destination = linkFromDestination(hyperlink.target);
      }
      if (destination === undefined || typeof hyperlink.address !== "string") {
        continue;
      }
      let ref: string;
      try {
        ref = normalizeLinkRef(hyperlink.address);
      } catch {
        continue;
      }
      const link: SheetHyperlink = {
        ref,
        ...destination,
        ...(hyperlink.tooltip ? { tooltip: hyperlink.tooltip } : {}),
        ...(hyperlink.display === undefined ? {} : { display: hyperlink.display })
      };
      if (!carriesLinkOnValue(link, "text")) {
        // A range, or a place inside an external destination: the sheet's, whatever the cell holds.
        sheetLinks.push(link);
      } else {
        hyperlinkMap.set(ref, link);
      }
    }
    // Attached after the cell pass, because a hyperlink's display text is the resolved value.
    options.formulae = {};
    options.sharedFormulaText = {};
    options.pendingSharedFormulas = [];

    // compact the rows and cells — remove any holes from sparse parse results
    if (model.rows) {
      if (model.rows.includes(undefined)) {
        model.rows = model.rows.filter(Boolean);
      }
      for (let i = 0; i < model.rows.length; i++) {
        const row = model.rows[i];
        if (row.cells?.includes(undefined)) {
          row.cells = row.cells.filter(Boolean);
        }
      }
    } else {
      model.rows = [];
    }

    // Before the rectangles' styles are resolved, so the cells taken out of them are reconciled like any other.
    if (hyperlinkMap.size > 0 || commentsMap.size > 0) {
      restoreAnnotatedBlanks(model, [...hyperlinkMap.keys(), ...commentsMap.keys()]);
    }

    // **A style index is only meaningful against the table it came from.**
    //
    // The rectangles were collected during parse, where only the `s` attribute is available — and the style table is
    // rebuilt on write, so index 1 in the source can mean something else in the output. Worse, a style no cell in the
    // model references is never registered at all: the rebuilt `styles.xml` came out with `<fills count="2">` where the
    // source had 3, and the blank cells pointed at whatever landed at that index.
    //
    // Resolved here because `options.styles` exists here, into the same shape the XLSB reader stores. That path never
    // had this problem precisely because it resolved to a style *object* at read time; making the two agree is the whole
    // reason the representation is shared.
    const ranges = (model as { styledBlankRanges?: readonly StyledBlankRangeModel[] })
      .styledBlankRanges;
    if (ranges !== undefined) {
      const styles = options.styles as { getStyleModel(id: number): unknown } | undefined;
      (model as { styledBlankRanges?: readonly StyledBlankRangeModel[] }).styledBlankRanges =
        ranges.map(range => ({ ...range, style: styles?.getStyleModel(range.styleIndex) }));
    }

    this.map.cols.reconcile(model.cols, options);
    this.map.sheetData.reconcile(model.rows, options);
    settleSharedFormulas(options);

    // **A comment on an empty cell needs a cell to live on.**
    //
    // Comments are attached during cell reconcile, so a comment whose `ref` has no `<c>` element in the sheet was
    // dropped — and a `<c>` is not required for one: `comments1.xml` keys them by address and Excel shows a comment
    // on an empty cell perfectly well. Three of `poi-comments.xlsb`'s four notes were lost this way when it was
    // converted to XLSX, and the one that survived was the only one whose cell also held a value.
    //
    // Found by the cross-container check in `verify-xlsb-corpus`, which is worth saying because an XLSX round trip
    // never showed it: a workbook this library *wrote* put values in those cells, so the comment always had one.
    if (hyperlinkMap.size > 0 || commentsMap.size > 0) {
      attachAnnotations(model.rows as ReconcileRowModel[], hyperlinkMap, commentsMap, sheetLinks);
    }
    // Every cell the sheet will hold is in `model.rows` now, but for the ones its merges add when it is loaded.
    checkHoldings(model, this.limits);
    this.map.conditionalFormatting.reconcile(model.conditionalFormattings, options);
    // A `type: "date"` bound is a serial, so it needs the workbook's epoch just as a cell value does. Reconcile
    // rather than parse, because the epoch is not known while the sheet is being tokenised.
    this.map.dataValidations.reconcile(model.dataValidations, options);

    model.media = [];
    if (model.drawing) {
      const drawingRel = rels[model.drawing.rId];
      if (drawingRel) {
        const match = drawingRel.Target.match(/\/drawings\/([a-zA-Z0-9]+)[.][a-zA-Z]{3,4}$/);
        if (match) {
          const drawingName = match[1];
          const drawing = options.drawings[drawingName];
          if (drawing) {
            // Preserve the drawing object for round-trip (charts, etc.)
            // This includes the name, anchors, and rels
            model.drawing = {
              ...drawing,
              name: drawingName,
              rels: options.drawingRels?.[drawingName] ?? drawing.rels ?? []
            };
            // A form control's hidden bridge shape is regenerated from the control on write, so keeping the one
            // read here as well would put two shapes on the sheet for one control.
            const controlShapeIds = new Set(
              [...(model.formControls ?? []), ...(model.legacyControls ?? [])]
                .map((control: { shapeId?: number }) => control.shapeId)
                .filter((shapeId): shapeId is number => shapeId !== undefined)
            );
            if (controlShapeIds.size > 0) {
              model.drawing.anchors = model.drawing.anchors.filter((anchor: any) => {
                const shapeId =
                  anchor.preserved?.tag === "xdr:sp" ? bridgedShapeId(anchor.preserved) : undefined;
                return shapeId === undefined || !controlShapeIds.has(shapeId);
              });
            }

            // Also extract images to model.media for backward compatibility. Overlay watermarks are
            // the pictures drawn translucent; see `mediaFromDrawingAnchors`, which the XLSB reader
            // shares, and the drawing-reset block in prepare() for why the geometry is carried.
            model.media.push(...mediaFromDrawingAnchors(drawing.anchors));
          } else {
            // Drawing data not found - clear the stale reference
            model.drawing = undefined;
          }
        } else {
          // Target path doesn't match expected drawing pattern
          model.drawing = undefined;
        }
      } else {
        // Relationship missing (corrupted/malicious file) - clear stale reference
        model.drawing = undefined;
      }
    }

    const backgroundRel = model.background && rels[model.background.rId];
    if (backgroundRel) {
      const target = backgroundRel.Target.split("/media/")[1];
      const imageId = options.mediaIndex && options.mediaIndex[target];
      if (imageId !== undefined) {
        model.media.push({
          type: "background",
          imageId
        });
      }
    } else if (model.background) {
      // Relationship missing - clear stale reference
      model.background = undefined;
    }

    const headerVmlRel = model.legacyDrawingHF && rels[model.legacyDrawingHF.rId];
    if (headerVmlRel) {
      const match = /\/(vmlDrawing(?:HF)?\d+)[.]vml$/.exec(headerVmlRel.Target);
      const name = match?.[1];
      const images = name && options.vmlDrawingHF?.[name];
      const imageRels = name && options.vmlDrawingRels?.[name];
      if (images && imageRels) {
        const relMap = Object.fromEntries(imageRels.map(rel => [rel.Id, rel]));
        for (const image of images) {
          const target = relMap[image.imageRelId]?.Target?.split("/media/")[1];
          const imageId = target && options.mediaIndex?.[target];
          const section = parseHeaderImageShapeName(image.position);
          if (imageId !== undefined && section !== undefined) {
            model.media.push({
              type: "headerImage",
              imageId,
              headerWidth: image.width,
              headerHeight: image.height,
              position: section.section,
              ...(section.pages === "odd" ? {} : { applyTo: section.pages }),
              ...(image.shape === undefined ? {} : { vmlShape: image.shape })
            });
          }
        }
      }
    }

    model.tables = (model.tables ?? []).reduce((acc, tablePart) => {
      const rel = rels[tablePart.rId];
      if (rel) {
        const resolvedPath = resolveRelTarget("xl/worksheets/", rel.Target);
        const table = options.tables[resolvedPath];
        if (table) {
          acc.push(table);
        }
      }
      return acc;
    }, []);

    // Link pivot tables from relationships to worksheet
    // This is needed so that when writing, the worksheet knows which pivot tables it contains
    model.pivotTables = [];
    (model.relationships ?? []).forEach(rel => {
      if (rel.Type === RelType.PivotTable && options.pivotTables) {
        const resolvedPath = resolveRelTarget("xl/worksheets/", rel.Target);
        const pivotTable = options.pivotTables[resolvedPath];
        if (pivotTable) {
          model.pivotTables.push(pivotTable);
        }
      }
    });

    delete model.relationships;
    // What remains are the links the sheet holds beside its values — `WorksheetModel.hyperlinks`.
    if (sheetLinks.length > 0) {
      model.hyperlinks = sheetLinks;
    } else {
      delete model.hyperlinks;
    }
    delete model.comments;
  }
}

/** The worksheet writer declares its fixed set, and writes back the root's other declarations. */
const WORKSHEET_WRITER_NAMESPACES: WriterNamespaces = {
  fixed: WorkSheetXform.WORKSHEET_ATTRIBUTES,
  preservesDocumentPrefixes: true
};

export { WorkSheetXform };
