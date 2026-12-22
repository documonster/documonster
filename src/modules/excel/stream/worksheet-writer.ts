import { viewsOfHiddenUnselected } from "@excel/core/active-sheet";
import { anchorCreate, anchorModel } from "@excel/core/anchor";
import type { CellData, SharedFollowerIndex } from "@excel/core/cell";
import {
  cellHyperlink,
  cellIsHyperlink,
  cellFindSharedFill,
  cellStoredValue,
  detachSharedFill,
  cellUnmerge,
  checkRowList,
  forgetSharedMastersIn,
  checkRowValues
} from "@excel/core/cell";
import type { ColumnData, ColumnDefn } from "@excel/core/column";
import { columnToModel } from "@excel/core/column";
import type { DataValidationsData } from "@excel/core/data-validations";
import { createDataValidations } from "@excel/core/data-validations";
import type { LinkIndex, SheetHyperlink } from "@excel/core/hyperlink";
import {
  createLinkIndex,
  linkBounds,
  linkDestination,
  linkIndexAdd,
  linkIndexFind
} from "@excel/core/hyperlink";
import {
  addToMergeIndex,
  mergeExtent,
  isMasterSlot,
  mergeOverlaps,
  mergesOnRow,
  removeFromMergeIndex
} from "@excel/core/merge-index";
import type { RangeData } from "@excel/core/range";
import { rangeCreate, rangeRange } from "@excel/core/range";
import type { RowData } from "@excel/core/row";
import { rowCreate, rowFindCell, rowGetModel, rowHasValues } from "@excel/core/row";
import type { WorkbookFormat } from "@excel/core/workbook-format";
import type { ProtectSheetOptions, WorksheetData } from "@excel/core/worksheet";
import {
  columnCreate,
  columnSetDefn,
  getSheetModel,
  rowGetCellEx,
  rowSetValues
} from "@excel/core/worksheet";
import {
  checkColumnNumber,
  checkSharedFormulaRows,
  eachHeldCellIn,
  mergeCellsOf,
  rowGetCell,
  rowHoldsValues
} from "@excel/core/worksheet-core";
import {
  ExcelArgumentError,
  ExcelStreamStateError,
  ExcelImageError,
  ExcelInvalidAddressError,
  ExcelMergeConflictError,
  ExcelRowOutOfBoundsError
} from "@excel/errors";
import { NoteBoxes } from "@excel/stream/note-boxes";
import { SheetCommentsWriter } from "@excel/stream/sheet-comments-writer";
import { SheetRelsWriter } from "@excel/stream/sheet-rels-writer";
import type { Medium as WriterMedium } from "@excel/stream/workbook-writer";
import {
  StreamedXlsbWorksheet,
  streamedHyperlinkRelId,
  streamedWorksheetPath,
  type StreamedXlsbTables,
  xlsbSheetOptionsFromModel
} from "@excel/stream/xlsb-writer";
import { decodeCell } from "@excel/utils/address";
import { argumentChecks, checkProtectCall, normalizeReference } from "@excel/utils/arguments";
import { needsArrayEvaluation, unwritableFormulaReason } from "@excel/utils/array-evaluation";
import { overlappingArrayReason, type ArrayRange } from "@excel/utils/array-ranges";
import { colCache } from "@excel/utils/col-cache";
import { checkConditionalFormatting } from "@excel/utils/conditional-formatting-checks";
import type { DrawingAnchor, DrawingRel } from "@excel/utils/drawing-utils";
import { buildDrawingAnchorsAndRels, isExternalImage } from "@excel/utils/drawing-utils";
import { hasUnnamedThisRow, withFormulaNames } from "@excel/utils/future-functions";
import {
  drawingRelTargetFromWorksheet,
  mediaRelTargetFromRels,
  worksheetPath
} from "@excel/utils/ooxml-paths";
import type { PackageSink } from "@excel/utils/package-sink";
import type { SharedStrings } from "@excel/utils/shared-strings";
import { buildSheetProtection, splitPasswordOptions } from "@excel/utils/sheet-protection";
import { namesAnotherSheet } from "@excel/utils/sheet-references";
import { checkSheetSettings } from "@excel/utils/sheet-settings-checks";
import type { StreamBuf } from "@excel/utils/stream-buf";
import { tableNameAt } from "@excel/utils/table-at";
import {
  writableConditionalFormattings,
  writableDataValidations
} from "@excel/utils/unwritable-formulas";
import type { VmlShapeIdSpace } from "@excel/utils/vml-shape-ids";
import type { SheetComment } from "@excel/xlsb/comments";
import { rowFormulas, sheetLevelFormulas } from "@excel/xlsb/write/future-names";
import {
  commentsFromModel,
  hyperlinksFromModel,
  sheetRowsFromModel,
  withFollowers,
  type HyperlinkLike
} from "@excel/xlsb/write/model-adapter";
import type { SheetRow } from "@excel/xlsb/write/types";
import type { WriteWorksheetPartOptions } from "@excel/xlsb/write/worksheet";
import { RelType } from "@excel/xlsx/rel-type";
import type { CommentModel } from "@excel/xlsx/xform/comment/comment-xform";
import { StringBuf } from "@utils/string-buf";

const xmlBuffer = /* @__PURE__ */ new StringBuf();

import type {
  RowBreak,
  ColBreak,
  PageSetup,
  HeaderFooter,
  WorksheetProperties,
  WorksheetView,
  WorksheetState,
  AutoFilter,
  WorksheetProtection,
  ConditionalFormattingOptions,
  AddImageRange,
  IgnoredError,
  WatermarkOptions,
  RowValues
} from "@excel/types";
// ============================================================================================
// Xforms
import { ListXform } from "@excel/xlsx/xform/list-xform";
import { AutoFilterXform } from "@excel/xlsx/xform/sheet/auto-filter-xform";
import { overlappedArrayRange, writesDynamicArray } from "@excel/xlsx/xform/sheet/cell-xform";
import { ConditionalFormattingsXform } from "@excel/xlsx/xform/sheet/cf/conditional-formattings-xform";
import { ColBreaksXform } from "@excel/xlsx/xform/sheet/col-breaks-xform";
import { ColXform } from "@excel/xlsx/xform/sheet/col-xform";
import { DataValidationsXform } from "@excel/xlsx/xform/sheet/data-validations-xform";
import { DrawingXform as DrawingPartXform } from "@excel/xlsx/xform/sheet/drawing-xform";
import { ExtLstXform } from "@excel/xlsx/xform/sheet/ext-lst-xform";
import { HeaderFooterXform } from "@excel/xlsx/xform/sheet/header-footer-xform";
import { HyperlinkXform } from "@excel/xlsx/xform/sheet/hyperlink-xform";
import { IgnoredErrorsXform } from "@excel/xlsx/xform/sheet/ignored-errors-xform";
import { PageMarginsXform } from "@excel/xlsx/xform/sheet/page-margins-xform";
import { PageSetupXform } from "@excel/xlsx/xform/sheet/page-setup-xform";
import { PictureXform } from "@excel/xlsx/xform/sheet/picture-xform";
import { RowBreaksXform } from "@excel/xlsx/xform/sheet/row-breaks-xform";
import { RowXform } from "@excel/xlsx/xform/sheet/row-xform";
import { SheetFormatPropertiesXform } from "@excel/xlsx/xform/sheet/sheet-format-properties-xform";
import { SheetPropertiesXform } from "@excel/xlsx/xform/sheet/sheet-properties-xform";
import { SheetProtectionXform } from "@excel/xlsx/xform/sheet/sheet-protection-xform";
import { SheetViewXform } from "@excel/xlsx/xform/sheet/sheet-view-xform";
import { XmlWriter } from "@xml/writer";

// since prepare and render are functional, we can use singletons
const xform = {
  dataValidations: new DataValidationsXform(),
  sheetProperties: new SheetPropertiesXform(),
  sheetFormatProperties: new SheetFormatPropertiesXform(),
  columns: new ListXform({ tag: "cols", count: false, childXform: new ColXform() }),
  row: new RowXform(),
  hyperlinks: new ListXform({
    tag: "hyperlinks",
    count: false,
    childXform: new HyperlinkXform()
  }),
  sheetViews: new ListXform({
    tag: "sheetViews",
    count: false,
    childXform: new SheetViewXform()
  }),
  sheetProtection: new SheetProtectionXform(),
  pageMargins: new PageMarginsXform(),
  pageSeteup: new PageSetupXform(),
  autoFilter: new AutoFilterXform(),
  picture: new PictureXform(),
  drawing: new DrawingPartXform(),
  conditionalFormattings: new ConditionalFormattingsXform(),
  extLst: new ExtLstXform(),
  ignoredErrors: new IgnoredErrorsXform(),
  headerFooter: new HeaderFooterXform(),
  rowBreaks: new RowBreaksXform(),
  colBreaks: new ColBreaksXform()
};

// ============================================================================================

/**
 * Structural view of the fields/methods WorksheetWriter needs from its
 * parent WorkbookWriter. Defined here (rather than importing WorkbookWriter
 * directly) to avoid the circular `workbook-writer.ts <-> worksheet-writer.ts`
 * dependency. The shape must stay in sync with the concrete WorkbookWriter.
 */
export interface WorkbookWriterLike {
  /** Shared-string table (deduplicates plain/rich-text cell values). */
  readonly sharedStrings: SharedStrings;
  /**
   * Style manager. Typed loosely here (`unknown`) because the concrete
   * `StylesXform` is an internal xform class and pulling it in would
   * reintroduce the circular import. Xform methods accept it by duck-typing.
   */
  readonly styles: object;
  /** Incremented once per dynamic-array formula cell during row commit. */
  dynamicArrayCount: number;
  /** Lookup a media (image/chart) by registered id. */
  getImage(id: number): WriterMedium | undefined;
  /** The workbook-wide VML shape-id space, created by the first sheet that needs one. */
  vmlShapeIds?: VmlShapeIdSpace;
  /** Accumulated comment-part references (for the content-types manifest). */
  commentRefs: { commentName: string; vmlDrawing: string }[];
  /** Open a streaming entry in the output zip for the given path. */
  _openStream(path: string): InstanceType<typeof StreamBuf>;
  /**
   * The workbook-wide names a BIFF12 formula resolves against — see `WorkbookWriter.xlsbFormulaContext`.
   *
   * Optional so an XLSX-only host need not provide it; absent means cross-sheet formulas cannot be encoded, which is
   * then reported rather than written as a blank cell.
   */
  xlsbFormulaContext?: () => {
    readonly sheetNames: readonly string[];
    readonly definedNames: readonly string[];
    readonly externSheets: { first: number; last: number }[];
  };
  /**
   * Whether the workbook counts days from 1904 — see `WorkbookWriter.date1904Flag`.
   *
   * Optional for the same reason as `xlsbFormulaContext`; absent means the 1900 system, which is the default a host
   * that does not model the setting would want.
   */
  date1904Flag?: () => boolean;
  /**
   * The workbook's defined names, upper-cased, as `toFileFormula` takes them — a bare function name passed as an
   * argument is written `_xleta.SUM` unless the workbook defines it. Optional like `date1904Flag`; absent means such
   * a name is written as given.
   */
  formulaNames?: () => ReadonlySet<string>;
  /** Which container is being written. `"xlsb"` sends rows through the binary encoder. */
  readonly format: WorkbookFormat;
  /** The workbook-wide interning tables for a streamed XLSB. Absent for XLSX. */
  readonly xlsbTables?: StreamedXlsbTables;
  /** The zip as a `PackageSink`, which is what the binary sheet writer takes. */
  packageSink(): PackageSink;
}

interface WorksheetWriterOptions {
  id: number;
  name?: string;
  workbook: WorkbookWriterLike;
  useSharedStrings?: boolean;
  properties?: Partial<WorksheetProperties>;
  state?: WorksheetState;
  pageSetup?: Partial<PageSetup>;
  views?: Partial<WorksheetView>[];
  autoFilter?: AutoFilter;
  headerFooter?: Partial<HeaderFooter>;
}

/** An image placed by `WorksheetWriter#addImage`, as `WorksheetWriter#getImages` lists it. */
interface WriterImageModel {
  type: "image";
  imageId: string;
  range: {
    tl: { nativeCol: number; nativeColOff: number; nativeRow: number; nativeRowOff: number };
    br?: { nativeCol: number; nativeColOff: number; nativeRow: number; nativeRowOff: number };
    ext?: { width: number; height: number };
    editAs?: string;
    /** Absolute position in pixels — mutually exclusive with tl/br cell anchors. */
    pos?: { x: number; y: number };
  };
  hyperlinks?: { hyperlink?: string; tooltip?: string };
  /** Internal dedup marker for watermark-generated entries (not serialized as-is). */
  _watermarkTag?: boolean;
  /** Watermark opacity, carried on watermark entries. */
  opacity?: number;
}

/** A streamed sheet's tables, as the this-row lookup sees them: none (`WorksheetWriter.tables` is always empty). */
const STREAMED_SHEET_TABLES = tableNameAt(undefined);

/**
 * One sheet of a streaming workbook writer, from `WorkbookWriter.addWorksheet`. Rows are added in order and written
 * when committed (`Stream.commitRow`, or `commit` for the rest); a committed row, and a committed sheet, take no more
 * edits.
 *
 * `TWorkbook` is the writer that made the sheet, which {@link workbook} hands back. The public
 * `Stream.WorksheetWriter` fixes it to `Stream.WorkbookWriter`; it is a parameter here only because
 * this file cannot import the workbook writer that imports it.
 */
class WorksheetWriter<TWorkbook = WorkbookWriterLike> {
  id: number;
  name: string;
  /**
   * Alias of {@link name} under the field that flat cell helpers
   * (`cellFullAddress`, defined-name registration, …) read from a worksheet.
   * Record worksheets store the name in `_name`; the streaming writer keeps it
   * in the public `name`, so we mirror it here for cross-cutting helpers.
   *
   * @deprecated Use {@link name}; this mirror exists for the shared helpers, not for callers. Removed in 1.0.
   */
  get _name(): string {
    return this.name;
  }
  state: WorksheetState;
  /** Rows stored while being worked on. Set to null after commit. */
  private _rows: (RowData | undefined)[] | null;
  /**
   * The held rows' shared-formula dependents by master address, as `WorksheetData._sharedFollowers` — kept by
   * `core/cell.ts`, and emptied of a row's masters once the row is written.
   * @internal
   */
  _sharedFollowers?: SharedFollowerIndex;
  /** Column definitions */
  private _columns: ColumnData[];
  /** Column keys mapping: key => Column */
  private _keys: { [key: string]: ColumnData };
  /**
   * @internal Merged cell ranges keyed by master address, as a worksheet keeps them — in the order they were added,
   * which is the order `<mergeCells>` lists them in. A covered slot this writer holds no cell for answers from them
   * (`findMergeMaster` in `core/worksheet-core`), and new merges are checked against them through the overlap index.
   */
  _merges: Record<string, RangeData>;
  /**
   * The master cell of each merge whose row has been written — kept, because the merge's later rows are still to come
   * and their covered slots answer with it. While the row is held, its own cell is the master: replacing the row's
   * values (`Row.setValues`) makes that cell anew.
   */
  private _mergeMasters: Map<RangeData, CellData>;
  private _sheetRelsWriter: SheetRelsWriter;
  private _sheetCommentsWriter: SheetCommentsWriter;
  /**
   * Notes collected as rows were committed, for the XLSB comments part.
   *
   * Named `_retainedComments` because `getSheetModel` reads it under that name — see the field it emits. Small by
   * construction: one entry per annotated cell, not per row.
   *
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  readonly _retainedComments: SheetComment[] = [];
  /**
   * Hyperlinks collected as rows were committed, for the sheet part's `BrtHLink` records and the sheet's `.rels` —
   * named so `getSheetModel` reads it, as `_retainedComments`. One entry per linked cell.
   *
   * @internal
   */
  readonly _retainedHyperlinks: HyperlinkLike[] = [];
  /** The ref of every link this sheet will write — added, or carried by a committed cell's value — by where it lies. */
  private readonly _linkIndex: LinkIndex<string> = createLinkIndex();
  /** Shared formulas being written cell by cell in XLSB, kept across rows — see `sheetRowsFromModel`. */
  private readonly _unsharedFormulas = new Map<string, string>();
  /** Array ranges written in XLSB, kept across rows so a later master inside one is reported. */
  private readonly _arrayRanges: ArrayRange[] = [];
  /** XLSB rows an array range's followers fall in, held until that row is written — see `_writeRowXlsb`. */
  private readonly _pendingRows = new Map<number, SheetRow>();
  private _dimensions: RangeData;
  private _rowZero: number;
  private _rowOffset: number;
  committed: boolean;
  dataValidations: DataValidationsData;
  /** Shared formulae by address */
  private _formulae: { [key: string]: unknown };
  private _siFormulae: number;
  /** The streamed notes' boxes, each placed once the rows it spans are written. */
  private _noteBoxes = new NoteBoxes();
  private _noteBoxesSized = false;
  conditionalFormatting: ConditionalFormattingOptions[];
  /**
   * The rest of what a worksheet is, so `getSheetModel` can be handed this object.
   *
   * **`_asWorksheet` used to be a cast with a note calling it "a deliberate, contained masquerade".** It was
   * passed only to the core factories, which store it as a back-pointer and never look inside — so nothing
   * checked the claim, and the model that both binary writers consume could not be obtained from a streaming
   * sheet at all. Filling the gaps makes the cast honest and gives `format: "xlsb"` the whole of
   * `writeXlsbPackage`'s model→records mapping for free, rather than a second adapter reaching into twenty
   * private fields.
   *
   * **Empty is not a placeholder here, it is the truth.** A streaming worksheet has no charts, shapes,
   * sparklines, tables or pivot tables — those need a second pass over cells this writer has already discarded,
   * which is the whole point of it. `Worksheet` reports the same fields as populated because it keeps its cells;
   * this one reports them as absent because they are.
   *
   * `conditionalFormattings` is the exception and is a genuine naming split rather than a gap: this class has
   * always called the same thing `conditionalFormatting`, and `getSheetModel` reads the plural. The getter below
   * bridges the two rather than renaming a public field.
   *
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  readonly tables: Record<string, unknown> = {};
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly pivotTables: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly threadedComments: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly formControls: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly _charts: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly _shapes: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly _sparklineGroups: readonly unknown[] = [];
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly _worksheetMcIgnorable: string | undefined = undefined;
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  readonly _sortStateAutoFilterRef: string | undefined = undefined;
  /**
   * Tab position, allocated across worksheets and chartsheets — see `core/sheet-order`.
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  orderNo?: number;
  /**
   * The file-path number, which is this sheet's `id` for a streaming writer.
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  get sheetNo(): number {
    return this.id;
  }
  /**
   * What `getSheetModel` reads; this class spells the same field singular — use {@link conditionalFormatting}.
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  get conditionalFormattings(): ConditionalFormattingOptions[] {
    return this.conditionalFormatting;
  }
  ignoredErrors: IgnoredError[];
  rowBreaks: RowBreak[];
  colBreaks: ColBreak[];
  properties: Partial<WorksheetProperties> & {
    defaultRowHeight: number;
    dyDescent?: number;
    outlineLevelCol: number;
    outlineLevelRow: number;
  };
  headerFooter: Partial<HeaderFooter>;
  pageSetup: Partial<PageSetup> & { margins: PageSetup["margins"] };
  useSharedStrings: boolean;
  // WorkbookWriter parent — structural reference to avoid the circular
  // dependency between workbook-writer.ts and worksheet-writer.ts.
  private _workbook: WorkbookWriterLike;
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  hasComments: boolean;
  private _views: Partial<WorksheetView>[];
  autoFilter: AutoFilter | null;
  private _media: WriterImageModel[];
  sheetProtection: {
    sheet?: boolean;
    algorithmName?: string;
    saltValue?: string;
    spinCount?: number;
    hashValue?: string;
    [key: string]: unknown;
  } | null;
  private _stream?: InstanceType<typeof StreamBuf>;
  /** @deprecated Internal; not part of the public API. Removed in 1.0. */
  startedData: boolean;
  private _background?: { imageId?: number; rId?: string };
  private _headerRowCount?: number;
  /** Watermark configuration */
  private _watermark: WatermarkOptions | null;
  /** The binary sheet part being written forward, when the target is XLSB. */
  private _xlsb: StreamedXlsbWorksheet | undefined;
  /** What the binary encoder could not express in this sheet. */
  private _xlsbLosses: readonly string[] = [];

  /**
   * What the binary encoder could not express in this sheet, once `commit()` has run.
   *
   * **Public because it had no reader at all.** The row encoder reports what it cannot express — a formula whose token
   * stream needs a workbook-wide context the streaming path does not have becomes a blank cell — and the report was
   * stored in a private field nothing consulted. The package writer cannot recover it either: by the time it runs, the
   * sheet is already in the ZIP and its rows are gone, so `writeXlsbPackage` sees nothing to report. The result was a
   * cross-sheet formula silently becoming an empty cell with `xlsbUnsupported` reading `[]`.
   *
   * `WorkbookWriter.commit()` folds this into `WorkbookWriter.unsupported` (and, as before, the deprecated
   * `xlsbUnsupported`), which is where a caller looks.
   *
   * @deprecated Use {@link unsupported}, which reports both formats and names the sheet. Removed in 1.0.
   */
  get xlsbUnsupported(): readonly string[] {
    return this._xlsbLosses;
  }
  /**
   * What this sheet's rows could not express, in either format, once `commit()` has run — each as `Sheet!A1: reason`,
   * the form the buffered writers report. `WorkbookWriter.commit()` folds it into `WorkbookWriter.unsupported`.
   */
  get unsupported(): readonly string[] {
    const losses = this._xlsb === undefined ? this._xlsxLosses : this._xlsbLosses;
    return losses.map(loss => `${this.name}!${loss}`);
  }
  /** What the XLSX row writer could not express: an unnamed this-row reference, written as its cached value. */
  private readonly _xlsxLosses: string[] = [];
  /** The conditional formats `_writeConditionalFormatting` wrote, which `_writeExtLst` writes the extensions of. */
  private _writtenConditionalFormatting: ConditionalFormattingOptions[] = [];
  /** The masters written as their cached value because Excel would not open their formula; their dependents follow. */
  private readonly _xlsxUnwritableMasters = new Set<string>();
  /** The XLSX array ranges written so far, so a master inside one is written as its cached result and reported. */
  private readonly _xlsxArrayRanges: ArrayRange[] = [];
  /** Drawing model — populated during commit if images were added */
  private _drawing?: {
    rId: string;
    name: string;
    anchors: DrawingAnchor[];
    rels: DrawingRel[];
  };
  /**
   * Relationship Id - assigned by WorkbookWriter.
   * @deprecated Internal; not part of the public API. Removed in 1.0.
   */
  rId?: string;

  /** @internal Sheets are made by `WorkbookWriter.addWorksheet`, which is the only caller. */
  constructor(options: WorksheetWriterOptions) {
    // in a workbook, each sheet will have a number
    this.id = options.id;

    // and a name
    this.name = options.name || `Sheet${this.id}`;

    // add a state
    this.state = options.state ?? "visible";

    // rows are stored here while they need to be worked on.
    // when they are committed, they will be deleted.
    this._rows = [];

    // column definitions
    this._columns = [];

    // column keys (addRow convenience): key ==> this._columns index
    this._keys = {};

    // keep a record of all row and column pageBreaks
    this._merges = {};
    this._mergeMasters = new Map();

    // keep record of all hyperlinks
    this._sheetRelsWriter = new SheetRelsWriter(options);

    this._sheetCommentsWriter = new SheetCommentsWriter(
      this as unknown as { comments?: CommentModel[] },
      this._sheetRelsWriter,
      options
    );

    // keep a record of dimensions
    this._dimensions = rangeCreate();

    // first uncommitted row
    this._rowZero = 1;

    // Internal offset into `_rows` to avoid O(n) `Array.shift()` in hot path.
    this._rowOffset = 0;

    // committed flag
    this.committed = false;

    // for data validations
    this.dataValidations = createDataValidations();

    // for sharing formulae
    this._formulae = {};
    this._siFormulae = 0;

    // keep a record of conditionalFormattings
    this.conditionalFormatting = [];

    // ignored errors (suppress green triangles in Excel)
    this.ignoredErrors = [];

    // keep a record of all row and column pageBreaks
    this.rowBreaks = [];
    this.colBreaks = [];

    // for default row height, outline levels, etc
    this.properties = Object.assign(
      {},
      {
        defaultRowHeight: 15,
        outlineLevelCol: 0,
        outlineLevelRow: 0
      },
      options.properties
    );

    this.headerFooter = Object.assign(
      {},
      {
        differentFirst: false,
        differentOddEven: false,
        scaleWithDoc: true,
        alignWithMargins: true,
        oddHeader: null,
        oddFooter: null,
        evenHeader: null,
        evenFooter: null,
        firstHeader: null,
        firstFooter: null
      },
      options.headerFooter
    );

    // for all things printing
    this.pageSetup = Object.assign(
      {},
      {
        margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
        orientation: "portrait",
        // Absent, expressed as absent. This used to be 4294967295, a sentinel the XLSX writer stripped on the
        // way out — which worked for exactly one writer and left the XLSB one stating 0xFFFFFFFF where the
        // schema's default is 600. `core/worksheet.ts` already had it this way with a note saying why.
        horizontalDpi: undefined,
        verticalDpi: undefined,
        fitToPage: !!(
          options.pageSetup &&
          (options.pageSetup.fitToWidth || options.pageSetup.fitToHeight) &&
          !options.pageSetup.scale
        ),
        pageOrder: "downThenOver",
        blackAndWhite: false,
        draft: false,
        cellComments: "None",
        errors: "displayed",
        scale: 100,
        fitToWidth: 1,
        fitToHeight: 1,
        paperSize: undefined,
        showRowColHeaders: false,
        showGridLines: false,
        horizontalCentered: false,
        verticalCentered: false,
        rowBreaks: null,
        colBreaks: null
      },
      options.pageSetup
    );

    // using shared strings creates a smaller xlsx file but may use more memory
    this.useSharedStrings = options.useSharedStrings ?? false;

    this._workbook = options.workbook;

    this.hasComments = false;

    // views
    this._views = options.views ?? [];

    // auto filter
    this.autoFilter = options.autoFilter ?? null;

    this._media = [];

    // watermark
    this._watermark = null;

    // worksheet protection
    this.sheetProtection = null;

    // start writing to stream now
    if (this._workbook.format === "xlsb") {
      // **No XML prologue, and no ZIP entry yet.** The binary prologue describes the columns, panes and views, and
      // a caller sets those after `addWorksheet` — so the part is opened on the first committed row instead. The
      // XLSX path emits `<cols>` on the first row for the same reason; this just moves one more record behind the
      // same line.
      this._xlsb = new StreamedXlsbWorksheet(
        this._workbook.packageSink(),
        streamedWorksheetPath(this.id),
        this._workbook.xlsbTables!,
        () => this._xlsbSheetOptions(),
        () =>
          sheetLevelFormulas(getSheetModel(this as unknown as Parameters<typeof getSheetModel>[0]))
      );
    } else {
      this._writeOpenWorksheet();
    }

    this.startedData = false;
  }

  /** The workbook writer this sheet belongs to. */
  get workbook(): TWorkbook {
    // The workbook passed in at construction is always the writer that made the sheet.
    return this._workbook as TWorkbook;
  }

  /**
   * The streaming writer impersonates an in-memory `Worksheet` when calling the
   * shared core factories (`columnCreate`/`rowCreate`/`anchorCreate`), which
   * only store the reference as a back-pointer on the produced model. The
   * writer is not a full `WorksheetData`, so this is a deliberate, contained
   * masquerade rather than a structural guarantee.
   */
  private get _asWorksheet(): WorksheetData {
    return this as unknown as WorksheetData;
  }

  /**
   * @deprecated The sheet part's output while the writer encodes it; writing to it directly corrupts the part, and
   * nothing outside the writer needs it. Removed in 1.0.
   */
  get stream(): InstanceType<typeof StreamBuf> {
    return this._sheetStream;
  }

  private get _sheetStream(): InstanceType<typeof StreamBuf> {
    if (!this._stream) {
      this._stream = this._workbook._openStream(worksheetPath(this.id));

      // DO NOT pause stream - fflate migration requires data events to flow
      // The stream uses 'data' events to pipe to ZipPassThrough
      // this._stream.pause();
    }
    return this._stream;
  }

  // destroy - not a valid operation for a streaming writer
  // even though some streamers might be able to, it's a bad idea.
  destroy(): void {
    throw new ExcelStreamStateError("destroy", "Invalid operation for a streaming writer");
  }

  commit(): void {
    if (this.committed) {
      return;
    }
    this._checkSettings();
    // commit all rows
    for (let i = this._rowOffset; i < this._rows!.length; i++) {
      const cRow = this._rows![i];
      if (cRow) {
        this._writeRow(cRow);
      }
    }

    // we _cannot_ accept new rows from now on
    this._rows = null;
    this._sharedFollowers = undefined;

    if (this._xlsb !== undefined) {
      // The epilogue reads the sheet's metadata — merges, conditional formats, panes, page setup — at this moment
      // rather than when the part was opened, which is what makes it legal for a caller to keep setting those
      // while rows arrive. Nothing after this point touches the rows.
      // A range may reach past the last row the caller committed.
      this._flushPendingRows();
      const { unsupported } = this._xlsb.end();
      this._xlsbLosses = unsupported;
      this._noteBoxes.flush();
      this._sheetCommentsWriter.commit();
      this._sheetRelsWriter.commit();
      this.committed = true;
      return;
    }

    if (!this.startedData) {
      this._writeOpenSheetData();
    }
    this._writeCloseSheetData();
    this._writeSheetProtection(); // Note: must be after sheetData and before autoFilter
    this._writeAutoFilter();
    this._writeMergeCells();

    // for some reason, Excel can't handle dimensions at the bottom of the file
    // this._writeDimensions();

    this._writeHyperlinks();
    this._writeConditionalFormatting();
    this._writeDataValidations();
    this._writePageMargins();
    this._writePageSetup();
    this._writeHeaderFooter();
    this._writeRowBreaks();
    this._writeColBreaks();
    this._writeDrawing(); // Note: must be after rowBreaks/colBreaks
    this._writeBackground(); // Note: must be after drawing

    // Legacy Data tag for comments
    this._writeLegacyData();

    // ignoredErrors must be before extLst
    this._writeIgnoredErrors();

    // extLst must be the last child element before </worksheet>
    this._writeExtLst();

    this._writeCloseWorksheet();
    // signal end of stream to workbook
    this._sheetStream.end();

    this._noteBoxes.flush();
    this._sheetCommentsWriter.commit();
    // also commit the hyperlinks if any
    this._sheetRelsWriter.commit();

    this.committed = true;
  }

  // return the current dimensions of the writer
  get dimensions(): RangeData {
    return this._dimensions;
  }

  get views(): Partial<WorksheetView>[] {
    return this._views;
  }

  /**
   * @internal Whether the file selects this sheet's tab, or `undefined` while its views are not written yet: an XLSX
   * sheet writes them as it is added, an XLSB sheet with its first committed row.
   *
   * Recorded when they are written rather than read off `views`, which stays assignable: a view changed afterwards
   * says nothing about the file, so judging by it let a sheet stay selected beside the active one, or refused a change
   * the file allowed.
   */
  _selectedAsWritten(): boolean | undefined {
    return this._xlsb === undefined ? this._xlsxSelectedAsWritten : this._xlsb.selectedAsWritten;
  }

  /** What `_writeOpenWorksheet` wrote for the tab's selection. */
  private _xlsxSelectedAsWritten: boolean | undefined;

  // =========================================================================
  // Columns

  // get the current columns array.
  get columns(): ColumnData[] {
    return this._columns;
  }

  // set the columns from an array of column definitions.
  // Note: any headers defined will overwrite existing values.
  set columns(value: Partial<ColumnData>[]) {
    // calculate max header row count
    this._headerRowCount = value.reduce((pv, cv) => {
      const headerCount = (cv.header && 1) || (Array.isArray(cv.header) && cv.header.length) || 0;
      return Math.max(pv, headerCount);
    }, 0);

    // construct Column objects
    let count = 1;
    const columns: ColumnData[] = (this._columns = []);
    value.forEach(defn => {
      const column = columnCreate(this._asWorksheet, count++, false);
      columns.push(column);
      columnSetDefn(column, defn as ColumnDefn);
    });
  }

  // The column-key registry. `Column.setKey(ws, col, key)` and `Column.getKey(ws, col)` set and read a column's key by
  // position, and every `Column` function takes a key where it takes a column; these four address the registry itself —
  // a column handle by key, a key without a column's own `key`, removal, iteration — which `Column` has no form of.

  /** The column handle registered under `key`, or `undefined`. */
  getColumnKey(key: string): ColumnData | undefined {
    return this._keys[key];
  }

  setColumnKey(key: string, value: ColumnData): void {
    this._keys[key] = value;
  }

  deleteColumnKey(key: string): void {
    delete this._keys[key];
  }

  eachColumnKey(f: (column: ColumnData, key: string) => void): void {
    Object.keys(this._keys).forEach(key => f(this._keys[key], key));
  }

  // get a single column by col number. If it doesn't exist, it and any gaps before it
  // are created.
  getColumn(c: string | number): ColumnData {
    if (typeof c === "string") {
      // if it matches a key'd column, return that — an own key only, not `Object.prototype.toString`
      const col = Object.hasOwn(this._keys, c) ? this._keys[c] : undefined;
      if (col) {
        return col;
      }

      // otherwise, assume letter
      c = colCache.l2n(c);
    } else {
      // Checked before any column is created, as the document model's `getColumn` does.
      c = checkColumnNumber(c);
    }
    if (c > this._columns.length) {
      let n = this._columns.length + 1;
      while (n <= c) {
        this._columns.push(columnCreate(this._asWorksheet, n++));
      }
    }
    return this._columns[c - 1];
  }

  // =========================================================================
  // Rows
  /**
   * The row `addRow` appends: after the last row held, and after the last row a merge covers — a merge's rows are the
   * sheet's whether or not it holds a cell in them, so a row appended after a merge comes below it.
   */
  private get _nextRow(): number {
    return Math.max(this._heldRowEnd(), (mergeExtent(this._merges)?.bottom ?? 0) + 1);
  }

  /** The last row a merge covers that is not yet written, or `undefined` when no merge reaches past what is written. */
  private _lastCoveredRow(): number | undefined {
    const bottom = mergeExtent(this._merges)?.bottom;
    return bottom !== undefined && bottom >= this._rowZero ? bottom : undefined;
  }

  /** @internal The master cell of `range`, one of this writer's merges — see {@link _mergeMasters}. */
  _mergeMaster(range: RangeData): CellData | undefined {
    return this._mergeMasters.get(range) ?? this.findRow(range.top)?.cells[range.left - 1];
  }

  // iterate over every uncommitted row in the worksheet, including maybe empty rows
  eachRow(
    options: { includeEmpty?: boolean } | ((row: RowData, rowNumber: number) => void),
    iteratee?: (row: RowData, rowNumber: number) => void
  ): void {
    let callback: ((row: RowData, rowNumber: number) => void) | undefined;
    let opts: { includeEmpty?: boolean } | undefined;

    if (typeof options === "function") {
      callback = options;
      opts = undefined;
    } else {
      callback = iteratee;
      opts = options;
    }

    if (this._rows === null) {
      // Committed: no row is left to visit.
      return;
    }
    if (opts && opts.includeEmpty) {
      const n = this._nextRow;
      for (let i = this._rowZero; i < n; i++) {
        callback!(this.getRow(i), i);
      }
    } else if (this._lastCoveredRow() === undefined) {
      this._rows!.forEach(row => {
        if (row && rowHasValues(row)) {
          callback!(row, row.number);
        }
      });
    } else {
      // A row a merge covers holds its merged cells whether or not this writer holds a cell there; this form hands out
      // the rows themselves, so it gives each such row its handle, as the handle getters make what they name.
      const n = this._nextRow;
      for (let i = this._rowZero; i < n; i++) {
        if (rowHoldsValues(this._asWorksheet, i)) {
          callback!(this.getRow(i), i);
        }
      }
    }
  }

  private _commitRow(cRow: RowData): void {
    // since rows must be written in order, we commit all rows up till and including cRow
    let found = false;

    const rows = this._rows!;
    while (this._rowOffset < rows.length && !found) {
      const row = rows[this._rowOffset];
      rows[this._rowOffset] = undefined;
      this._rowOffset++;
      this._rowZero++;
      if (row) {
        for (const merge of mergesOnRow(this._merges, row.number)) {
          if (merge.top === row.number) {
            this._mergeMasters.set(merge, row.cells[merge.left - 1]!);
          }
        }
        this._writeRow(row);
        forgetSharedMastersIn(row);
        found = row.number === cRow.number;
        this._rowZero = row.number + 1;
      }

      // Occasionally compact the buffer to keep indices small and reduce memory.
      if (this._rowOffset > 1024 && this._rowOffset > rows.length >> 1) {
        rows.splice(0, this._rowOffset);
        this._rowOffset = 0;
      }
    }
  }

  get lastRow(): RowData | undefined {
    // returns last uncommitted row
    const rows = this._rows!;
    let last: RowData | undefined;
    for (let i = rows.length - 1; i >= this._rowOffset; i--) {
      const row = rows[i];
      if (row) {
        last = row;
        break;
      }
    }
    // A merge's rows are the sheet's whether or not it holds a cell in them (see `_nextRow`); this getter hands out
    // the row, so it makes the one it names.
    const covered = this._lastCoveredRow();
    return covered !== undefined && covered > (last?.number ?? 0) ? this.getRow(covered) : last;
  }

  /**
   * Refuse an edit once the sheet is committed: its part is closed, so whatever the call added was lost — a row with a
   * raw `TypeError`, a merge, a format or a picture with no error at all.
   */
  /** @internal What every edit checks first — the namespaces that accept this writer call it too. */
  _checkOpen(operation: string): void {
    if (this.committed || this._rows === null) {
      throw new ExcelStreamStateError(
        operation,
        `worksheet "${this.name}" has been committed; nothing more can be written to it`
      );
    }
  }

  /** @internal The ref of a link this sheet already writes over a cell of `ref`, when there is one. */
  _linkedRef(ref: string): string | undefined {
    return linkIndexFind(this._linkIndex, linkBounds(ref));
  }

  /**
   * @internal The address of a cell inside `ref`, in a row not yet written, whose value carries a hyperlink of its
   * own — which a link over `ref` would cover a second time.
   */
  _pendingValueLinkIn(ref: string): string | undefined {
    const bounds = linkBounds(ref);
    for (const row of this._rows ?? []) {
      if (row === undefined || row.number < bounds.top || row.number > bounds.bottom) {
        continue;
      }
      for (let c = bounds.left; c <= Math.min(bounds.right, row.cells.length); c++) {
        const cell = row.cells[c - 1];
        if (cell !== undefined && cellIsHyperlink(cell) && cellHyperlink(cell)) {
          return cell.address;
        }
      }
    }
    return undefined;
  }

  /**
   * @internal Refuse `value` for the cell at `(row, col)` when it brings a hyperlink of its own inside a link
   * `Hyperlink.add` gave the sheet: a streamed cell cannot be taken out of a link, and the cell would be written under
   * two. Every value write checks this before it changes anything, so the refusal comes where the value is given rather
   * than when the row is written.
   */
  _checkValueLink(field: string, row: number, col: number, value: unknown): void {
    if (
      typeof value !== "object" ||
      value === null ||
      typeof (value as { hyperlink?: unknown }).hyperlink !== "string" ||
      (value as { hyperlink: string }).hyperlink === ""
    ) {
      return;
    }
    const address = colCache.encodeAddress(row, col);
    const taken = this._linkedRef(address);
    if (taken !== undefined) {
      throw new ExcelArgumentError(
        field,
        `worksheet "${this.name}": cell ${address} carries a hyperlink of its own inside the link over ${taken}; ` +
          "a streamed cell cannot be taken out of a link, so give it no hyperlink or add the range link around it"
      );
    }
  }

  /** @internal {@link _checkValueLink} for every value `values` would give row `rowNumber`, as `Row.setValues` does. */
  _checkRowValueLinks(field: string, rowNumber: number, values: RowValues): void {
    if (this._linkIndex.bands.size === 0 && this._linkIndex.tall.length === 0) {
      return;
    }
    // The values are laid out on a scratch row, which resolves column keys as the real write will.
    const scratch = rowCreate(this._asWorksheet, rowNumber);
    rowSetValues(scratch, values);
    for (const cell of scratch.cells) {
      if (cell !== undefined && cellIsHyperlink(cell) && cellHyperlink(cell)) {
        this._checkValueLink(field, rowNumber, cell.column.number, {
          hyperlink: cellHyperlink(cell)
        });
      }
    }
  }

  /**
   * The links the cells of `row` carry on their values, claimed as the row is written. Each value write has refused a
   * link inside a range link already ({@link _checkValueLink}); asking again here keeps one that reached the row some
   * other way from being written under two links.
   */
  private _claimValueLinks(row: RowData): void {
    const claimed: string[] = [];
    for (const cell of row.cells) {
      if (cell !== undefined && cellIsHyperlink(cell) && cellHyperlink(cell)) {
        this._checkValueLink("value", row.number, cell.column.number, {
          hyperlink: cellHyperlink(cell)
        });
        claimed.push(cell.address);
      }
    }
    for (const address of claimed) {
      linkIndexAdd(this._linkIndex, linkBounds(address), address);
    }
  }

  /**
   * @internal A link `Hyperlink.add` gives the sheet, with its `ref` already checked and normalised. Written with the
   * sheet's other links when it is committed: XLSX as a `<hyperlink>` element and its relationship, XLSB as a
   * `BrtHLink` record — the same holders a link a cell value carries reaches.
   */
  _addHyperlink(link: SheetHyperlink): void {
    linkIndexAdd(this._linkIndex, linkBounds(link.ref), link.ref);
    if (this._xlsb !== undefined) {
      const bounds = linkBounds(link.ref);
      const spans = bounds.bottom !== bounds.top || bounds.right !== bounds.left;
      const external = this._retainedHyperlinks.filter(
        entry => entry.location === undefined
      ).length;
      this._retainedHyperlinks.push({
        row: bounds.top - 1,
        column: bounds.left - 1,
        ...(spans ? { lastRow: bounds.bottom - 1, lastColumn: bounds.right - 1 } : {}),
        target: linkDestination(link),
        ...(link.location === undefined
          ? { relationshipId: streamedHyperlinkRelId(external) }
          : link.target === undefined
            ? { location: link.location }
            : {
                relationshipId: streamedHyperlinkRelId(external),
                relationshipTarget: link.target,
                externalLocation: link.location
              }),
        ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
        ...(link.display === undefined ? {} : { display: link.display })
      });
      return;
    }
    const inside = link.target !== undefined && link.location !== undefined;
    this._sheetRelsWriter.addHyperlink({
      address: link.ref,
      ...(inside
        ? { target: link.target!, location: link.location }
        : { target: linkDestination(link) }),
      ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
      ...(link.display === undefined ? {} : { display: link.display })
    });
  }

  /** The image `imageId` of the workbook, refused when there is none — a picture that names none was dropped. */
  private _checkImage(where: string, imageId: unknown): void {
    if (
      (typeof imageId !== "string" && typeof imageId !== "number") ||
      this._workbook.getImage(Number(imageId)) === undefined
    ) {
      throw new ExcelImageError(
        `${where}: the workbook has no image ${JSON.stringify(imageId)}; add it with Image.add first.`
      );
    }
  }

  /**
   * @internal Whether row `rowNumber` has been written — by `commitRow`, or with the sheet. Its handles then refuse
   * edits: they used to be accepted and to change nothing in the file.
   */
  isRowCommitted(rowNumber: number): boolean {
    return this.committed || this._rows === null || rowNumber < this._rowZero;
  }

  /**
   * Whether the sheet's column definitions have been written: they go out with the first committed row, so a width set
   * after that cannot reach the file.
   *
   * @internal
   */
  areColumnsWritten(): boolean {
    return (
      this.committed ||
      this._rows === null ||
      (this._xlsb !== undefined ? this._xlsb.isOpen : this.startedData)
    );
  }

  // find a row (if exists) by row number
  findRow(rowNumber: number): RowData | undefined {
    const index = rowNumber - this._rowZero + this._rowOffset;
    return this._rows?.[index];
  }

  /**
   * The row `rowNumber`, **created when the sheet has none** — the handle a streamed row is written through.
   * {@link findRow} looks one up without creating it.
   */
  getRow(rowNumber: number): RowData {
    this._checkOpen("get a row");
    if (!Number.isInteger(rowNumber) || rowNumber < 1 || rowNumber > 1048576) {
      throw new ExcelRowOutOfBoundsError(
        rowNumber,
        "Excel rows are whole numbers from 1 to 1048576"
      );
    }
    const index = rowNumber - this._rowZero + this._rowOffset;

    // may fail if rows have been comitted
    if (index < this._rowOffset) {
      throw new ExcelRowOutOfBoundsError(rowNumber, "this row has been committed");
    }
    let row = this._rows![index];
    if (!row) {
      this._rows![index] = row = rowCreate(this._asWorksheet, rowNumber);
      // A row a merge covers holds its merged cells; the handle is handed out with them, as one made before the merge
      // was given them when it merged.
      for (const merge of mergesOnRow(this._merges, rowNumber)) {
        for (let col = merge.left; col <= merge.right; col++) {
          if (!isMasterSlot(merge, rowNumber, col)) {
            rowGetCell(row, col);
          }
        }
      }
    }
    return row;
  }

  addRow(value: RowValues): RowData {
    this._checkOpen("add a row");
    checkRowValues("WorksheetWriter.addRow", value, "value");
    this._checkAppendedSharedFormulas("WorksheetWriter.addRow", [value], () => "value");
    this._checkAppendedLinks("value", [value]);
    return this._addCheckedRow(value);
  }

  addRows(values: RowValues[]): RowData[] {
    this._checkOpen("add a row");
    // Every row is checked before the first is added, so a refused value adds nothing.
    checkRowList("WorksheetWriter.addRows", values);
    this._checkAppendedSharedFormulas("WorksheetWriter.addRows", values, i => `values[${i}]`);
    this._checkAppendedLinks("values", values);
    return values.map(value => this._addCheckedRow(value));
  }

  /**
   * @internal `Row.add` / `Row.addMany`, which have checked `values` with the same rules under their own name —
   * `where`, with `argumentOf(i)` the argument holding row `i`.
   */
  _appendCheckedRows(
    values: readonly RowValues[],
    where: string,
    argumentOf: (index: number) => string
  ): RowData[] {
    this._checkOpen("add a row");
    this._checkAppendedSharedFormulas(where, values, argumentOf);
    this._checkAppendedLinks("values", values);
    return values.map(value => this._addCheckedRow(value));
  }

  /** `checkSharedFormulaRows` for rows about to be appended, before the first of them is. */
  private _checkAppendedSharedFormulas(
    where: string,
    values: readonly RowValues[],
    argumentOf: (index: number) => string
  ): void {
    checkSharedFormulaRows(this._asWorksheet, where, this._nextRow, values, argumentOf);
  }

  /** {@link _checkRowValueLinks} for rows about to be appended, before the first of them is. */
  private _checkAppendedLinks(field: string, values: readonly RowValues[]): void {
    const first = this._nextRow;
    values.forEach((value, i) => this._checkRowValueLinks(field, first + i, value));
  }

  private _addCheckedRow(value: RowValues): RowData {
    const row = rowCreate(this._asWorksheet, this._nextRow);
    this._rows![row.number - this._rowZero + this._rowOffset] = row;
    rowSetValues(row, value);
    return row;
  }

  // ================================================================================
  // Cells

  // returns the cell at [r,c] or address given by r. If not found, return undefined
  findCell(r: string | number, c?: number): CellData | undefined {
    const address = colCache.getAddress(r, c);
    const row = this.findRow(address.row);
    return row ? rowFindCell(row, address.col) : undefined;
  }

  /**
   * The cell at `r` (an address) or `[r, c]`, **created — with its row — when the sheet has none**: the handle the
   * `Stream.setCell*` operations write through. {@link findCell} looks one up without creating it.
   */
  getCell(r: string | number, c?: number): CellData {
    if (typeof r === "string" && c === undefined) {
      argumentChecks("WorksheetWriter.getCell").reference("address", r);
      r = normalizeReference(r);
    }
    const address = colCache.getAddress(r, c);
    const row = this.getRow(address.row);
    return rowGetCellEx(row, address);
  }

  /** @deprecated Use {@link Worksheet.merge}: `Worksheet.merge(ws, "A1:B2")`. Removed in 1.0. */
  mergeCells(...cells: (string | number)[]): void {
    this._checkOpen("merge cells");
    this._merge(this._mergeRange(cells));
  }

  /**
   * @internal Merge a range already checked — what `Worksheet.merge` and `Worksheet.mergeWithoutStyle` do to this
   * writer. `ignoreStyle` leaves every cell's own style as it is.
   */
  _merge(dimensions: RangeData, ignoreStyle = false): void {
    this._checkOpen("merge cells");
    // A single cell is left as it is, as `Worksheet.merge` leaves it: Excel stores no such merge.
    if (dimensions.top === dimensions.bottom && dimensions.left === dimensions.right) {
      return;
    }

    // check cells aren't already merged
    if (mergeOverlaps(this._merges, dimensions)) {
      throw new ExcelMergeConflictError();
    }

    const master = mergeCellsOf(this._asWorksheet, dimensions, {
      ignoreStyle,
      wholeHeldRows: true
    });

    // index merge
    this._merges[master.address] = dimensions;
    addToMergeIndex(this._merges, master.address, dimensions);
  }

  /** @internal One past the last row this writer holds a row object for. */
  _heldRowEnd(): number {
    return this._rowZero + (this._rows!.length - this._rowOffset);
  }

  /** @internal Unmerge `range`, one of this writer's merges, leaving its cells as they are. */
  _unmerge(range: RangeData): void {
    const key = colCache.encodeAddress(range.top, range.left);
    if (this._merges[key] !== range) {
      return;
    }
    delete this._merges[key];
    removeFromMergeIndex(this._merges, key, range);
    this._mergeMasters.delete(range);
    // A covered slot this writer holds no cell for has nothing to give back; it is simply no longer covered.
    eachHeldCellIn(this._asWorksheet, range, cell => cellUnmerge(cell));
  }

  /**
   * The range a merge names, checked as `Worksheet.merge` checks it: an `A1:B2` string (any case), its two corners or
   * four numbers, inside the grid and on this sheet. A sheet name was written into `<mergeCell ref>`, which Excel
   * repairs, and a range that was none failed with `Row NaN`.
   */
  private _mergeRange(cells: (string | number)[]): RangeData {
    const check = argumentChecks("WorksheetWriter.mergeCells");
    const describe = () => cells.map(cell => String(cell)).join(", ");
    if (cells.length === 1 || cells.length === 2) {
      cells.forEach((cell, i) => {
        check.required(`cells[${i}]`, cell);
        check.reference(`cells[${i}]`, cell, { range: cells.length === 1 });
      });
      cells = cells.map(cell => normalizeReference(cell as string));
    }
    const range = rangeCreate(cells);
    const bounds = [range.top, range.left, range.bottom, range.right];
    if (
      !bounds.every(n => Number.isInteger(n) && n >= 1) ||
      range.bottom > 1048576 ||
      range.right > 16384
    ) {
      throw new ExcelInvalidAddressError(
        describe(),
        "WorksheetWriter.mergeCells: the range must name cells inside A1:XFD1048576"
      );
    }
    return range;
  }

  // ===========================================================================
  // Conditional Formatting
  /**
   * Add a block of conditional-formatting rules, checked as `ConditionalFormatting.add` checks them; a copy is kept.
   * A rule Excel cannot use was silently left out of the written sheet.
   *
   * @deprecated Use {@link ConditionalFormatting.add}: `ConditionalFormatting.add(ws, cf)`. Removed in 1.0.
   */
  addConditionalFormatting(cf: ConditionalFormattingOptions): void {
    this._checkOpen("add conditional formatting");
    checkConditionalFormatting("WorksheetWriter.addConditionalFormatting", cf);
    this._addConditionalFormatting(cf);
  }

  /** @internal Add a block of rules already checked, and return the block the sheet holds. */
  _addConditionalFormatting(cf: ConditionalFormattingOptions): ConditionalFormattingOptions {
    this._checkOpen("add conditional formatting");
    // Stored canonical, as `ConditionalFormatting.add` stores it: `a1:b2` is `A1:B2` in the file.
    const stored = { ...structuredClone(cf), ref: normalizeReference(cf.ref) };
    this.conditionalFormatting.push(stored);
    return stored;
  }

  /**
   * @deprecated Use {@link ConditionalFormatting.remove} (one block) or {@link ConditionalFormatting.clear} (all).
   * Removed in 1.0.
   */
  removeConditionalFormatting(
    filter?: number | ((cf: ConditionalFormattingOptions) => boolean)
  ): void {
    if (typeof filter === "number") {
      this.conditionalFormatting.splice(filter, 1);
    } else if (typeof filter === "function") {
      // Predicate selects rules to drop, not rules to keep.
      this.conditionalFormatting = this.conditionalFormatting.filter(cf => !filter(cf));
    } else {
      this.conditionalFormatting = [];
    }
  }

  // =========================================================================

  /**
   * Use the workbook image `imageId` as the sheet's background. @throws {ExcelImageError} when there is no such image.
   *
   * @deprecated Use {@link Image.setBackground}: `Image.setBackground(ws, imageId)`. Removed in 1.0.
   */
  addBackgroundImage(imageId: string | number): void {
    this._setBackground("WorksheetWriter.addBackgroundImage", imageId);
  }

  /** @internal What `Image.setBackground` does to this writer; `where` names the public call in an error. */
  _setBackground(where: string, imageId: string | number): void {
    this._checkOpen("add a background image");
    this._checkImage(where, imageId);
    const bookImage = this._workbook.getImage(Number(imageId));
    if (bookImage && isExternalImage(bookImage)) {
      throw new ExcelImageError(
        "Background images cannot be external (linked) images. " +
          "Use an embedded image (buffer/base64/filename). " +
          "External images are only supported for cell pictures and overlay watermarks."
      );
    }
    this._background = {
      imageId: Number(imageId)
    };
  }

  /**
   * @deprecated Use {@link Image.getBackground}, which answers with the id as a string (`"0"`), as it does for a
   * document-model sheet. Removed in 1.0.
   */
  getBackgroundImageId(): number | undefined {
    return this._background && this._background.imageId;
  }

  /** @internal What `Image.removeBackground` does to this writer. Returns `true` if the sheet had a background. */
  _removeBackground(): boolean {
    this._checkOpen("remove a background image");
    const had = this._background !== undefined;
    this._background = undefined;
    return had;
  }

  // =========================================================================
  // Images

  /**
   * Using the image id from `WorkbookWriter.addImage`,
   * embed an image within the worksheet to cover a range.
   *
   * @deprecated Use {@link Image.place}: `Image.place(ws, imageId, range)`. Removed in 1.0.
   */
  addImage(imageId: string | number, range: AddImageRange): void {
    this._placeImage("WorksheetWriter.addImage", imageId, range);
  }

  /** @internal What `Image.place` does to this writer, returning the placed image; `where` names the public call. */
  _placeImage(where: string, imageId: string | number, range: AddImageRange): WriterImageModel {
    this._checkOpen("add an image");
    this._checkImage(where, imageId);
    const model = this._parseImageRange(String(imageId), range);
    this._media.push(model);
    return model;
  }

  /**
   * Return the images that have been added to this worksheet.
   * Each entry contains imageId and the normalised range (with native anchors).
   *
   * @deprecated Use {@link Image.list}, which lists the placed pictures without the entry an overlay watermark adds.
   * Removed in 1.0.
   */
  getImages(): ReadonlyArray<WriterImageModel> {
    return this._media;
  }

  /** @internal The placed pictures, as `Image.list` lists them: an overlay watermark's own entry is not one. */
  _listImages(): WriterImageModel[] {
    return this._media.filter(m => m._watermarkTag !== true);
  }

  /** @internal What `Image.remove` does to this writer: a picture {@link _listImages} listed, or its index there. */
  _removeImage(image: WriterImageModel | number): boolean {
    this._checkOpen("remove an image");
    const images = this._listImages();
    const target =
      typeof image === "number"
        ? Number.isInteger(image) && image >= 0
          ? images[image]
          : undefined
        : images.find(m => m === image);
    if (target === undefined) {
      return false;
    }
    this._media.splice(this._media.indexOf(target), 1);
    return true;
  }

  // =========================================================================
  // Watermark

  /**
   * Add a watermark to the worksheet using an image from `WorkbookWriter.addImage()`.
   * Supports overlay mode (DrawingML with transparency) and header mode (VML behind content).
   *
   * `mode: "overlay"` supports external (linked) images; `mode: "header"` does
   * not — VML header/footer images require embedded media, so a linked image
   * with `mode: "header"` throws an `ExcelImageError`.
   *
   * @throws {ExcelImageError} If `mode: "header"` is used with an external (linked) image.
   *
   * @deprecated Use {@link Watermark.set}: `Watermark.set(ws, options)`. Removed in 1.0.
   */
  addWatermark(options: WatermarkOptions): void {
    this._setWatermark("WorksheetWriter.addWatermark", options);
  }

  /** @internal What `Watermark.set` does to this writer; `where` names the public call in an error. */
  _setWatermark(where: string, options: WatermarkOptions): void {
    this._checkOpen("add a watermark");
    const mode = options.mode ?? "overlay";

    // Validate BEFORE mutating any state: VML header/footer images use
    // embedded media; external (linked) images are not representable here.
    // Reject them up front so a failed call leaves existing watermark media
    // untouched (no partial mutation).
    if (mode === "header") {
      const bookImage = this._workbook.getImage(Number(options.imageId));
      if (bookImage && isExternalImage(bookImage)) {
        throw new ExcelImageError(
          "Header watermark images cannot be external (linked) images. " +
            "Use an embedded image (buffer/base64/filename), or use overlay mode for linked images."
        );
      }
      throw new ExcelImageError(
        "Header/footer watermark images are not supported by the streaming worksheet writer. " +
          "Use a regular Workbook worksheet, or use overlay mode when streaming."
      );
    }

    this._checkImage(where, options.imageId);

    // Remove existing watermark entries (both stored type tags)
    this._media = this._media.filter(m => m._watermarkTag !== true);

    const opacity =
      options.opacity !== undefined ? Math.max(0, Math.min(1, options.opacity)) : 0.15;

    this._watermark = {
      imageId: String(options.imageId),
      mode,
      opacity,
      headerWidth: options.headerWidth,
      headerHeight: options.headerHeight,
      applyTo: options.applyTo,
      position: options.position
    };

    if (this._watermark.mode === "overlay") {
      // Coverage range is computed lazily during commit() via _resolveWatermarkRange()
      const entry: WriterImageModel = {
        type: "image",
        imageId: String(options.imageId),
        range: {
          tl: { nativeCol: 0, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0 },
          br: { nativeCol: 100, nativeColOff: 0, nativeRow: 200, nativeRowOff: 0 },
          editAs: "absolute"
        },
        // Internal tag for dedup — not part of the WriterImageModel type
        _watermarkTag: true,
        opacity
      };
      this._media.push(entry);
    }
  }

  /**
   * Get the current watermark configuration, or `null` when the sheet has none.
   *
   * @deprecated Use {@link Watermark.get}, which answers with a copy. Removed in 1.0.
   */
  getWatermark(): WatermarkOptions | null {
    return this._watermark;
  }

  /**
   * Remove the watermark from the worksheet. Returns `true` if it had one, as `Watermark.remove` does.
   *
   * @deprecated Use {@link Watermark.remove}. Removed in 1.0.
   */
  removeWatermark(): boolean {
    const had = this._watermark !== null;
    this._watermark = null;
    this._media = this._media.filter(m => m._watermarkTag !== true);
    return had;
  }

  /**
   * Parse the user-supplied range into a normalised internal model
   * mirroring what the regular Worksheet / Image class does.
   */
  private _parseImageRange(imageId: string, range: AddImageRange): WriterImageModel {
    if (typeof range === "string") {
      // e.g. "A1:C3"
      const decoded = colCache.decode(range);
      if ("top" in decoded) {
        return {
          type: "image",
          imageId,
          range: {
            tl: anchorModel(
              anchorCreate(this._asWorksheet, { col: decoded.left, row: decoded.top }, -1)
            ),
            br: anchorModel(
              anchorCreate(this._asWorksheet, { col: decoded.right, row: decoded.bottom }, 0)
            ),
            editAs: "oneCell"
          }
        };
      }
      throw new ExcelImageError(`Invalid image range: "${range}". Expected a range like "A1:C3".`);
    }

    // Absolute positioning (pos + ext, no cell anchors)
    if ("pos" in range && range.pos) {
      return {
        type: "image",
        imageId,
        range: {
          tl: { nativeCol: 0, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0 },
          ext: range.ext,
          pos: range.pos
        },
        hyperlinks: range.hyperlinks
      };
    }

    // Cell-based positioning (tl/br anchors)
    const cellRange = range as Exclude<typeof range, string | { pos: unknown }>;
    const tl = anchorModel(anchorCreate(this._asWorksheet, cellRange.tl, 0));
    const br = cellRange.br
      ? anchorModel(anchorCreate(this._asWorksheet, cellRange.br, 0))
      : undefined;
    return {
      type: "image",
      imageId,
      range: {
        tl,
        br,
        ext: cellRange.ext,
        editAs: cellRange.editAs
      },
      hyperlinks: cellRange.hyperlinks
    };
  }

  // =========================================================================
  // Worksheet Protection
  /**
   * Protect the sheet, optionally with a password — the same options object
   * `Worksheet.protect(ws, { password, ...flags })` takes.
   *
   * @deprecated Use {@link Worksheet.protect}: `Worksheet.protect(ws, { password, ...flags })`. Removed in 1.0.
   */
  protect(options?: ProtectSheetOptions): Promise<void>;
  /**
   * @deprecated Use {@link Worksheet.protect}: `Worksheet.protect(ws, { password, ...options })`.
   * Removed in 1.0.
   */
  protect(password: string | undefined, options?: Partial<WorksheetProtection>): Promise<void>;
  async protect(
    passwordOrOptions?: string | ProtectSheetOptions,
    legacyOptions?: Partial<WorksheetProtection>
  ): Promise<void> {
    // Checked as `Worksheet.protect` checks it: `{ password: 42 }` used to be hashed as the text "42".
    checkProtectCall("WorksheetWriter.protect", passwordOrOptions, legacyOptions, "sheet");
    const [password, options] = splitPasswordOptions(passwordOrOptions, legacyOptions);
    await this._protect(password, options);
  }

  /** @internal What `Worksheet.protect` does to this writer, once it has checked the options. */
  async _protect(
    password: string | undefined,
    options?: Partial<WorksheetProtection>
  ): Promise<void> {
    // Synchronous pre-set so callers that don't await still see sheetProtection
    // before commit() (the original code was synchronous on the no-password path).
    this.sheetProtection = { sheet: true };
    this.sheetProtection = await buildSheetProtection(password, options);
  }

  /** @deprecated Use {@link Worksheet.unprotect}. Removed in 1.0. */
  unprotect(): void {
    this.sheetProtection = null;
  }

  // ================================================================================

  private _write(text: string): void {
    xmlBuffer.reset();
    xmlBuffer.addText(text);
    this._sheetStream.write(xmlBuffer);
  }

  private _writeSheetProperties(
    xmlBuf: StringBuf,
    properties: Partial<WorksheetProperties> | undefined,
    pageSetup: Partial<PageSetup> | undefined
  ): void {
    const sheetPropertiesModel = {
      outlineProperties: properties && properties.outlineProperties,
      tabColor: properties && properties.tabColor,
      pageSetup:
        pageSetup && pageSetup.fitToPage
          ? {
              fitToPage: pageSetup.fitToPage
            }
          : undefined
    };

    xmlBuf.addText(xform.sheetProperties.toXml(sheetPropertiesModel));
  }

  private _writeSheetFormatProperties(
    xmlBuf: StringBuf,
    properties: Partial<WorksheetProperties> | undefined
  ): void {
    const sheetFormatPropertiesModel = properties
      ? {
          defaultRowHeight: properties.defaultRowHeight,
          dyDescent: properties.dyDescent,
          outlineLevelCol: properties.outlineLevelCol,
          outlineLevelRow: properties.outlineLevelRow,
          ...(properties.defaultColWidth ? { defaultColWidth: properties.defaultColWidth } : {})
        }
      : undefined;

    xmlBuf.addText(xform.sheetFormatProperties.toXml(sheetFormatPropertiesModel));
  }

  /** Refuse a plain setting (`pageSetup`, `views`, …) the format cannot hold before any of it is written. */
  private _checkSettings(): void {
    checkSheetSettings(`Write XLSX (worksheet ${JSON.stringify(this.name)})`, this);
  }

  private _writeOpenWorksheet(): void {
    this._checkSettings();
    xmlBuffer.reset();

    xmlBuffer.addText('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    xmlBuffer.addText(
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
        ' mc:Ignorable="x14ac"' +
        ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">'
    );

    this._writeSheetProperties(xmlBuffer, this.properties, this.pageSetup);

    // At least one view, as the buffered writer writes: Excel for Windows reads the row heights of a sheet without one
    // at the screen's scale rather than in points (issue #289; see `WorkSheetXform.prepare`).
    const views = viewsOfHiddenUnselected(this.views, this.state);
    this._xlsxSelectedAsWritten =
      views.find(view => (view.workbookViewId ?? 0) === 0)?.tabSelected === true;
    xmlBuffer.addText(xform.sheetViews.toXml(views.length > 0 ? views : [{ workbookViewId: 0 }]));

    this._writeSheetFormatProperties(xmlBuffer, this.properties);

    this._sheetStream.write(xmlBuffer);
  }

  private _writeColumns(): void {
    const cols = columnToModel(this.columns);
    if (cols) {
      xform.columns.prepare(cols, { styles: this._workbook.styles });
      this._sheetStream.write(xform.columns.toXml(cols));
    }
  }

  private _writeOpenSheetData(): void {
    this._write("<sheetData>");
  }

  /**
   * The sheet's options for the binary prologue and epilogue, from the shared model→options mapping.
   *
   * `getSheetModel(this)` works because this class now carries every field a worksheet does — see the note on
   * `tables` above. That is the whole reason there is no second adapter here: merges, panes, views, page setup,
   * conditional formats, hyperlinks and the rest are read by `worksheetPartOptionsFromModel`, the same function
   * the buffered writer uses, so a field added there reaches this path without an edit.
   *
   * @internal This sheet's model as the XLSB package reads it.
   *
   * `getSheetModel` sees `_media`, the placed pictures. A background is kept apart in `_background`, because the XLSX
   * path writes it as a `<picture>` of its own; the binary writer finds it among the media, as it does for a buffered
   * sheet, so it is added here — or the medium is written and nothing in the sheet names it.
   */
  xlsbModel(): ReturnType<typeof getSheetModel> {
    const model = getSheetModel(this as unknown as Parameters<typeof getSheetModel>[0]);
    const imageId = this._background?.imageId;
    return imageId === undefined
      ? model
      : {
          ...model,
          media: [...(model.media ?? []), { type: "background", imageId: String(imageId) }]
        };
  }

  private _xlsbSheetOptions(): Omit<WriteWorksheetPartOptions, "rows" | "omitDimension"> {
    const model = this.xlsbModel();
    // The formula context comes from the workbook, not from this sheet: an `ixti` indexes the workbook's sheet list.
    // Fetched per call rather than captured, because `addWorksheet` runs between sheet commits — see
    // `WorkbookWriter.xlsbFormulaContext`.
    return xlsbSheetOptionsFromModel(
      model,
      this._workbook.xlsbTables!,
      this._workbook.xlsbFormulaContext?.(),
      this._workbook.date1904Flag?.() ?? false
    );
  }

  /**
   * One committed row, as binary records.
   *
   * Goes through `sheetRowsFromModel` on a one-row view of this sheet, which is where a cell's value, style,
   * number format, hyperlink and shared-formula role are decided. Deciding them again here would be the ninth
   * instance of this module's most repeated defect.
   */
  private _writeRowXlsb(row: RowData): void {
    const model = rowGetModel(row);
    if (model === null || model === undefined) {
      return;
    }
    // **Notes are kept, because this sheet will not have its rows when the package is written.**
    //
    // The XLSX branch of `_writeRow` collects a row's comments into `_sheetCommentsWriter` as it goes; this branch
    // returned before ever reaching that code, and nothing else carried them — a BIFF12 comments part is written whole at
    // the end, from `commentsFromModel`, which reads `rows[].cells[].comment` off a row store that `commit()` has already
    // released. So a note written through the streaming XLSB writer vanished: no `comments1.bin`, no VML, no indicator on
    // the cell. Measured against the two paths that work — streaming XLSX and buffered XLSB both produce a comments part
    // and its VML for the same workbook.
    //
    // Through `commentsFromModel` on a one-row view, which is the same extraction rule the buffered path uses. A second
    // implementation of "which cells have notes and what is in them" is this module's most repeated defect.
    for (const comment of commentsFromModel({ rows: [model] } as unknown as Parameters<
      typeof commentsFromModel
    >[0])) {
      this._retainedComments.push(comment);
      const cell = decodeCell(comment.ref);
      this._noteBoxes.add({ row: cell.r + 1, col: cell.c + 1 }, comment.note, anchor => {
        comment.vmlAnchor = anchor;
      });
    }
    this._noteBoxes.rowWritten(model.number, model.height);
    // **Hyperlinks too, and for the same reason.** `BrtHLink` is written after the rows, and the rows are gone by then.
    // An external link's relationship id is claimed here, because the record naming it is inside this part.
    let external = this._retainedHyperlinks.filter(link => link.location === undefined).length;
    for (const link of hyperlinksFromModel({ rows: [model] } as unknown as Parameters<
      typeof hyperlinksFromModel
    >[0])) {
      this._retainedHyperlinks.push(
        link.location === undefined
          ? { ...link, relationshipId: streamedHyperlinkRelId(external++) }
          : link
      );
    }
    // The names this row's formulas call have to be in the defined-name list before they are encoded.
    this._xlsb!.names(rowFormulas([model] as never));
    for (const sheetRow of sheetRowsFromModel(
      { rows: [model] } as unknown as Parameters<typeof sheetRowsFromModel>[0],
      // **The workbook's date system, not a literal `false`.** A serial is four years and a day out under the wrong
      // epoch, and the workbook part written at commit states the real setting — so the package disagreed with itself.
      // See `WorkbookWriter.date1904Flag`.
      this._workbook.date1904Flag?.() ?? false,
      this._unsharedFormulas,
      this._arrayRanges
    )) {
      // The followers of an array range over later rows: written with their row, never ahead of it, because
      // MS-XLSB wants each row once and in ascending order.
      if (sheetRow.row !== model.number - 1) {
        const pending = this._pendingRows.get(sheetRow.row);
        this._pendingRows.set(
          sheetRow.row,
          pending === undefined ? sheetRow : withFollowers(pending, sheetRow)
        );
        continue;
      }
      this._flushPendingRows(sheetRow.row);
      const pending = this._pendingRows.get(sheetRow.row);
      this._pendingRows.delete(sheetRow.row);
      this._xlsb!.row(pending === undefined ? sheetRow : withFollowers(sheetRow, pending));
    }
  }

  /** Write the held rows above `before` (all of them when omitted), in ascending order. */
  private _flushPendingRows(before = Infinity): void {
    for (const row of [...this._pendingRows.keys()].sort((left, right) => left - right)) {
      if (row >= before) {
        break;
      }
      this._xlsb!.row(this._pendingRows.get(row)!);
      this._pendingRows.delete(row);
    }
  }

  private _writeRow(row: RowData): void {
    // A row is written once, so a shared formula's master in it is final. The row's writer shares a formula with the
    // dependents it writes alongside the master, declared or not; a dependent in a later row is written after the master
    // has gone out, so it takes its own formula now unless the master declares a fill (`shareType: "shared"`, `ref`)
    // that covers it. Left pointing at a master written as an ordinary formula, it named a group the file never opened:
    // the XLSX reader dropped its formula and the XLSB writer wrote it pointing at nothing.
    for (const cell of row.cells) {
      if (cell !== undefined) {
        const fill = cellFindSharedFill(cell);
        if (fill !== undefined) {
          detachSharedFill(fill, cellStoredValue(cell), follower => follower.row === row);
        }
      }
    }
    this._claimValueLinks(row);
    if (!this._noteBoxesSized) {
      // The columns are fixed with the first row written, in either container.
      this._noteBoxes.setSheet(columnToModel(this.columns) ?? [], this.properties);
      this._noteBoxesSized = true;
    }
    if (this._xlsb !== undefined) {
      this._writeRowXlsb(row);
      return;
    }
    if (!this.startedData) {
      this._writeColumns();
      this._writeOpenSheetData();
      this.startedData = true;
    }

    // Whether the row is written at all is `rowGetModel`'s rule, as for XLSB and the buffered writer: a row is written
    // when anything in it is — a cell's value, style, note or link, or the row's own height, style, visibility or
    // outline. Asking for a value or a height instead dropped all the rest of an empty row.
    {
      const model = rowGetModel(row);
      if (!model) {
        return;
      }
      const options = {
        styles: this._workbook.styles,
        sharedStrings: this.useSharedStrings ? this._workbook.sharedStrings : undefined,
        hyperlinks: this._sheetRelsWriter.hyperlinksProxy,
        formulae: this._formulae,
        siFormulae: this._siFormulae,
        comments: [],
        // **The workbook's date system.** `CellXform.prepare` copies this onto each date cell's model and
        // `toXml` converts against it; omitting it left `model.date1904` undefined, so this path encoded every
        // serial against the 1900 epoch while the workbook part declared 1904 — four years and a day of silent
        // error, in the direction that makes the file wrong rather than merely different. The XLSB branch of
        // this class already reads it; see `WorkbookWriter.date1904Flag`.
        date1904: this._workbook.date1904Flag?.() ?? false,
        // A streamed sheet holds no table, so an unnamed this-row reference is outside every table: `CellXform` writes
        // the cell's cached value without the formula, and the loss is reported below — the buffered writer's rule,
        // through the same lookup.
        tableNameAt: STREAMED_SHEET_TABLES,
        // Kept across rows: the master that claims a cell may have arrived rows earlier.
        arrayRanges: this._xlsxArrayRanges,
        // A formula Excel would intersect where this library does not is written as a dynamic array — see `CellXform`.
        needsArrayEvaluation,
        // A formula Excel will not open is written as its cached value, and reported below — see `CellXform`.
        unwritableFormula: unwritableFormulaReason
      };
      for (const cell of model.cells ?? []) {
        const formula = (cell as { formula?: unknown } | undefined)?.formula;
        if (typeof formula === "string" && hasUnnamedThisRow(formula)) {
          this._xlsxLosses.push(
            `${(cell as { address: string }).address}: formula (an unnamed this-row reference outside any table)`
          );
        }
        const address = (cell as { address: string } | undefined)?.address;
        const reason = typeof formula === "string" ? unwritableFormulaReason(formula) : undefined;
        const master = (cell as { sharedFormula?: unknown } | undefined)?.sharedFormula;
        if (reason !== undefined && address !== undefined) {
          this._xlsxUnwritableMasters.add(address);
          this._xlsxLosses.push(`${address}: ${reason}`);
        } else if (typeof master === "string" && this._xlsxUnwritableMasters.has(master)) {
          this._xlsxLosses.push(
            `${address}: formula (its shared master ${master} cannot be written)`
          );
        }
      }
      xform.row.prepare(model, options);
      // The next shared formula's `si`, which `prepare` advanced on the options: kept for the next row, or every group
      // in the sheet was numbered from 0 and the second one's master claimed the first one's index.
      this._siFormulae = options.siFormulae;
      for (const cell of model.cells ?? []) {
        const outer = cell === undefined ? undefined : overlappedArrayRange(cell);
        if (outer !== undefined) {
          this._xlsxLosses.push(
            `${(cell as { address: string }).address}: ${overlappingArrayReason(outer)}`
          );
        }
      }
      this._sheetStream.write(this._withFormulaNames(() => xform.row.toXml(model)));

      // Count dynamic array formula cells for metadata generation
      if (model.cells) {
        for (const cell of model.cells) {
          if (cell && writesDynamicArray(cell)) {
            this._workbook.dynamicArrayCount++;
          }
        }
      }

      if (options.comments.length) {
        this.hasComments = true;
        this._sheetCommentsWriter.addComments(options.comments, this._noteBoxes);
      }
      this._noteBoxes.rowWritten(model.number, model.height);
    }
  }

  private _writeCloseSheetData(): void {
    this._write("</sheetData>");
  }

  private _writeMergeCells(): void {
    const merges = Object.values(this._merges);
    if (merges.length) {
      xmlBuffer.reset();
      xmlBuffer.addText(`<mergeCells count="${merges.length}">`);
      merges.forEach(merge => {
        xmlBuffer.addText(`<mergeCell ref="${rangeRange(merge)}"/>`);
      });
      xmlBuffer.addText("</mergeCells>");

      this._sheetStream.write(xmlBuffer);
    }
  }

  private _writeHyperlinks(): void {
    this._sheetStream.write(xform.hyperlinks.toXml(this._sheetRelsWriter._hyperlinks));
  }

  private _writeConditionalFormatting(): void {
    const options = {
      styles: this._workbook.styles,
      namesAnotherSheet
    };

    // Prepared before either section is rendered: the prepare decides each rule's priority, format, placement and
    // GUID (`planX14`) for both, and the classic `<cfRule>` names its `x14` half by that GUID.
    // A rule whose formula Excel would not open is left out and reported, as the buffered writer does.
    this._writtenConditionalFormatting = writableConditionalFormattings(
      this.conditionalFormatting,
      unwritableFormulaReason,
      "",
      this._xlsxLosses
    );
    const written = this._writtenConditionalFormatting;
    xform.conditionalFormattings.prepare(written, options);

    // Render primary section (position: after hyperlinks, before dataValidations)
    this._sheetStream.write(
      this._withFormulaNames(() => xform.conditionalFormattings.toXml(written))
    );
  }

  /** Render with the workbook's defined names in force — see `WorkbookWriterLike.formulaNames`. */
  private _withFormulaNames<T>(render: () => T): T {
    return withFormulaNames(this._workbook.formulaNames?.(), render);
  }

  /**
   * Write the `<extLst>` section at the end of the worksheet.
   * Currently this only contains conditional formatting extensions (data bar
   * ext attributes, custom icon sets), but the ExtLstXform will automatically
   * skip rendering when there is no ext content.
   *
   * The prepare phase was already done in _writeConditionalFormatting().
   */
  private _writeExtLst(): void {
    const model = { conditionalFormattings: this._writtenConditionalFormatting };
    this._sheetStream.write(this._withFormulaNames(() => xform.extLst.toXml(model)));
  }

  private _writeIgnoredErrors(): void {
    if (this.ignoredErrors.length > 0) {
      this._sheetStream.write(xform.ignoredErrors.toXml(this.ignoredErrors));
    }
  }

  private _writeRowBreaks(): void {
    this._sheetStream.write(xform.rowBreaks.toXml(this.rowBreaks));
  }

  private _writeColBreaks(): void {
    this._sheetStream.write(xform.colBreaks.toXml(this.colBreaks));
  }

  private _writeDataValidations(): void {
    // **The workbook's date system reaches the bound here too.** The buffered writer routes this through
    // `WorksheetXform.render`, which was given the epoch; this path calls the validation xform directly and so
    // was still converting `type: "date"` bounds against 1900 while its own cells used 1904 — the bound landed
    // 1,462 days from the cells it constrained. `toXml` cannot carry the argument, so the render is done here.
    const writer = new XmlWriter();
    this._withFormulaNames(() =>
      xform.dataValidations.render(
        writer,
        writableDataValidations(
          this.dataValidations.model,
          unwritableFormulaReason,
          "",
          this._xlsxLosses
        ),
        this._workbook.date1904Flag?.() ?? false
      )
    );
    this._sheetStream.write(writer.xml);
  }

  private _writeSheetProtection(): void {
    this._sheetStream.write(xform.sheetProtection.toXml(this.sheetProtection));
  }

  private _writePageMargins(): void {
    this._sheetStream.write(xform.pageMargins.toXml(this.pageSetup.margins));
  }

  private _writePageSetup(): void {
    this._sheetStream.write(xform.pageSeteup.toXml(this.pageSetup));
  }

  private _writeHeaderFooter(): void {
    this._sheetStream.write(xform.headerFooter.toXml(this.headerFooter));
  }

  private _writeAutoFilter(): void {
    this._sheetStream.write(xform.autoFilter.toXml(this.autoFilter));
  }

  private _writeDrawing(): void {
    if (this._media.length === 0) {
      return;
    }

    // Resolve watermark coverage range from actual worksheet dimensions
    // (at commit time, all rows have been flushed so _dimensions is accurate)
    for (const entry of this._media) {
      if (entry._watermarkTag) {
        const dims = this._dimensions;
        const maxCol = dims ? Math.max(dims.right ?? 100, 100) : 100;
        const maxRow = dims ? Math.max(dims.bottom ?? 200, 200) : 200;
        entry.range.br = {
          nativeCol: maxCol,
          nativeColOff: 0,
          nativeRow: maxRow,
          nativeRowOff: 0
        };
      }
    }

    // Build the drawing model from the stored images.
    // The drawing XML will be generated later by WorkbookWriterBase.addDrawings().
    const drawingName = `drawing${this.id}`;
    const drawingRId = this._sheetRelsWriter.addRelationship({
      Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
      Target: drawingRelTargetFromWorksheet(drawingName)
    });

    // Build anchors and drawing-level rels using the shared utility
    const { anchors, rels } = buildDrawingAnchorsAndRels(this._media, [], {
      getBookImage: id => this._workbook.getImage(Number(id)),
      nextRId: currentRels => `rId${currentRels.length + 1}`
    });

    // Store drawing model for the workbook writer to generate the actual drawing XML
    this._drawing = {
      rId: drawingRId,
      name: drawingName,
      anchors,
      rels
    };

    // Write <drawing r:id="rIdN"/> into the worksheet XML
    this._sheetStream.write(xform.drawing.toXml({ rId: drawingRId }));
  }

  /**
   * The drawing model if images were added, for the workbook writer.
   *
   * @deprecated The workbook writer's view of the sheet while it writes the package; nothing outside the writer needs
   * it. `getImages()` lists what was added. Removed in 1.0.
   */
  get drawing():
    | { rId: string; name: string; anchors: DrawingAnchor[]; rels: DrawingRel[] }
    | undefined {
    return this._drawing;
  }

  private _writeBackground(): void {
    if (this._background) {
      if (this._background.imageId !== undefined) {
        const image = this._workbook.getImage(this._background.imageId);
        if (!image) {
          return;
        }
        // Background images are always embedded — external (linked) images are
        // rejected up front in addBackgroundImage (Excel drops them).
        const pictureId = this._sheetRelsWriter.addMedia({
          Target: mediaRelTargetFromRels(image.name),
          Type: RelType.Image
        });

        this._background = {
          ...this._background,
          rId: pictureId
        };
      }
      this._sheetStream.write(xform.picture.toXml({ rId: this._background.rId }));
    }
  }

  private _writeLegacyData(): void {
    if (this.hasComments) {
      xmlBuffer.reset();
      xmlBuffer.addText(`<legacyDrawing r:id="${this._sheetCommentsWriter.vmlRelId}"/>`);
      this._sheetStream.write(xmlBuffer);
    }
  }

  private _writeDimensions(): void {
    // for some reason, Excel can't handle dimensions at the bottom of the file
    // and we don't know the dimensions until the commit, so don't write them.
    // this._write('<dimension ref="' + this._dimensions + '"/>');
  }

  private _writeCloseWorksheet(): void {
    this._write("</worksheet>");
  }
}

export { WorksheetWriter };
export type { WriterImageModel };
