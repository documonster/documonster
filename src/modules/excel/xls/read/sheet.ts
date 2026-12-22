/**
 * A worksheet substream ([MS-XLS] 2.1.7.20.5): its cells, formulas, rows, columns, merges, views, validations, notes,
 * hyperlinks, conditional formatting, autofilter, headers and pictures, read into plain records the workbook reader
 * applies through the model's own setters.
 *
 * Everything the model cannot hold is named in `lost` rather than skipped: an embedded chart (a nested `BOF`), a
 * drawing object other than a note, a picture or a filter's drop-down, an autofilter's column criteria, a data table.
 *
 * A BIFF5 sheet (Excel 5.0/95) is read by the same loop. It has no merges, links, validations, conditional formats or
 * drawing layer — Excel 97 added them — and spells a handful of records its own way, each noted where it is read: its
 * strings, rich text runs, notes, page breaks, drawing objects, and the `ExternSheet` table its formulas refer through.
 */

import { StyledBlankRuns, type StyledBlankRange } from "@excel/core/styled-blanks";
import { ExcelLimitExceededError, XlsParseError } from "@excel/errors";
import type { Color, DataValidationRule } from "@excel/types";
import { encodeCell, encodeRange } from "@excel/utils/address";
import type { NoteAnchor } from "@excel/utils/note-geometry";
import { readSheetCalcSetting, type XlsSheetCalc } from "@excel/xls/biff/book-settings";
import type { CodePageText } from "@excel/xls/biff/code-page";
import {
  BiffCursor,
  type BiffRecord,
  type BiffString,
  type BiffStrings,
  readXlUnicodeString,
  readXlUnicodeStringNoCch
} from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";
import { DEFAULT_CELL_XF } from "@excel/xls/biff/xf";
import {
  decodeCellFormula,
  decodeFormula,
  isUndecodable,
  type XlsFormulaContext
} from "@excel/xls/formula/ptg-decode";
import {
  biff5References,
  readBiff5ExternSheet,
  type Biff5ExternTable
} from "@excel/xls/read/biff5-extern-sheets";
import { type Biff5PictureImage, readBiff5Picture } from "@excel/xls/read/biff5-picture";
import {
  XlsConditionalFormatReader,
  type XlsReadConditionalFormat
} from "@excel/xls/read/conditional-formatting";
import { dibToPng } from "@excel/xls/read/dib";
import {
  headerFooterPictureBody,
  headerFooterPictureKind,
  readDrawingObjectAnchors,
  readDrawingPictures,
  readHeaderFooterPictures,
  type XlsHeaderPicture,
  type XlsReadPicture
} from "@excel/xls/read/drawing";
import {
  cachedSheet,
  externalBook,
  externalSheet,
  readCrn,
  type XlsExternalBook,
  type XlsExternalBooks
} from "@excel/xls/read/external-books";
import { readHyperlinkObject } from "@excel/xls/read/hyperlink-object";
import { paletteColor } from "@excel/xls/read/styles";
import { decodeRk } from "@excel/xlsb/binary";
import {
  validationRuleFromFlags,
  validationTakesTwo,
  validationTypeOf
} from "@excel/xlsb/data-validation";
import { errorTextOf } from "@excel/xlsb/error-values";
import { concatUint8Arrays } from "@utils/binary";

/** One cell as the sheet's records give it. Rows and columns are zero-based. */
export interface XlsReadCell {
  readonly row: number;
  readonly col: number;
  readonly xf: number;
  value: string | number | boolean | null;
  isError?: boolean;
  /** `[charIndex, ifnt]` runs of a rich string. */
  runs?: readonly (readonly [number, number])[];
  formula?: string;
  shareType?: "shared" | "array";
  ref?: string;
  /** A cell of a shared or array formula whose master is elsewhere (or here, before its record arrives). */
  master?: { readonly row: number; readonly col: number };
}

export interface XlsReadColumn {
  readonly first: number;
  readonly last: number;
  readonly width: number;
  readonly xf: number;
  readonly hidden: boolean;
  readonly customWidth: boolean;
  readonly bestFit: boolean;
  readonly outlineLevel: number;
  readonly collapsed: boolean;
}

export interface XlsReadRow {
  readonly row: number;
  /** Points, when the row's height is the author's rather than the default. */
  readonly height?: number;
  readonly hidden: boolean;
  readonly outlineLevel: number;
  readonly collapsed: boolean;
  /** The row's format, when it has one. */
  readonly xf?: number;
}

export interface XlsReadHyperlink {
  /** `A1` or `A1:B2`. */
  readonly ref: string;
  /** The URL or file path the moniker names; absent for a place in this workbook. */
  readonly target?: string;
  /**
   * The record's location string: a place inside `target`, or — without a `target` — a place in this workbook
   * (`Sheet!A1`). Kept apart from `target`, as XLSX's `location` attribute is.
   */
  readonly location?: string;
  readonly tooltip?: string;
  /** The display string the record states, when it states one. */
  readonly display?: string;
}

export interface XlsReadNote {
  readonly row: number;
  readonly col: number;
  readonly text: string;
  readonly author: string;
  /** `[charIndex, ifnt]` formatting runs of the note's text box, from its `TxO`. */
  readonly runs: readonly (readonly [number, number])[];
  /** The cells the note's box spans, from its shape in the sheet's drawing. */
  anchor?: NoteAnchor;
  /** The box's size in points, where the file has no shape to measure: a BIFF5 note has none. */
  size?: { readonly width: number; readonly height: number };
  /** The `Obj` id the note's shape has, to find its anchor once the drawing is read. A BIFF5 note has no shape. */
  readonly objectId?: number;
}

export interface XlsReadView {
  readonly frozen?: { readonly columns: number; readonly rows: number; readonly topLeft: string };
  readonly split?: { readonly x: number; readonly y: number; readonly topLeft: string };
  readonly activePane?: "bottomRight" | "topRight" | "bottomLeft" | "topLeft";
  readonly showGridLines?: false;
  readonly showRowColHeaders?: false;
  readonly showZeros?: false;
  readonly showFormulas?: true;
  readonly showOutlineSymbols?: false;
  readonly rightToLeft?: true;
  readonly tabSelected?: true;
  readonly zoomScale?: number;
  /** The active cell of the active pane's `Selection`, when it is not A1. */
  readonly activeCell?: string;
}

/** What one worksheet substream holds. */
export interface XlsReadSheet {
  /** The calculation records, which state the workbook's settings: the first sheet's are read as the workbook's. */
  readonly calc: XlsSheetCalc;
  /** `CodeName`: the sheet's name in VBA. */
  codeName?: string;
  readonly cells: XlsReadCell[];
  readonly columns: XlsReadColumn[];
  readonly rows: XlsReadRow[];
  readonly merges: string[];
  readonly hyperlinks: XlsReadHyperlink[];
  readonly notes: XlsReadNote[];
  readonly validations: { readonly ranges: readonly string[]; readonly rule: DataValidationRule }[];
  conditionalFormats: readonly XlsReadConditionalFormat[];
  /** Picture shapes of the sheet's drawing, their BLIPs still indexes into the workbook's store. */
  pictures: readonly XlsReadPicture[];
  /** The header's and footer's pictures, their BLIPs indexes into the workbook's header/footer store. */
  headerPictures: readonly XlsHeaderPicture[];
  /** The sheet's background picture (`BkHim`), as a PNG. */
  background?: Uint8Array;
  /** BIFF5's pictures, each read from its `ImData`. */
  readonly biff5Pictures: {
    image: Biff5PictureImage;
    /** Its `Obj` anchor, which is read against the sheet's pixels. */
    anchor: NoteAnchor;
    editAs?: XlsReadPicture["editAs"];
  }[];
  /** The sheet has an autofilter (`AutoFilterInfo`); its range is the sheet's `_FilterDatabase` name. */
  autoFilter?: true;
  /**
   * The cells of the filter's drop-down arrows, as a range on their row — what Excel reads as the filter's range when
   * the workbook has no `_FilterDatabase` name for it (Excel shows such a filter over `A1:B1` for arrows on A1 and
   * B1). Absent when there are no arrows or they are not on one row.
   */
  filterArrowRange?: string;
  view?: XlsReadView;
  tabColor?: Partial<Color>;
  defaultColWidth?: number;
  defaultRowHeight?: number;
  /** Every row's height in points, custom or not, for measuring the notes' boxes. */
  readonly rowHeights: Map<number, number>;
  /** `DefaultRowHeight`'s height in points, whatever its flags say. */
  defaultRowPoints?: number;
  /** `StandardWidth`, the default column width with its padding, in characters. */
  standardWidth?: number;
  /** `Protect` with `ObjProtect` / `ScenarioProtect`, and the `EnhancedProtection` bits when a `FeatHdr` gives them. */
  protection?: {
    readonly objects: boolean;
    readonly scenarios: boolean;
    readonly allowed?: number;
    /** The `Password` record's verifier, 0 for none. */
    readonly password: number;
  };
  header?: string;
  footer?: string;
  /** `HeaderFooter`: the even-page and first-page texts, and the flags that turn them on. */
  extraHeaders?: {
    differentOddEven: boolean;
    differentFirst: boolean;
    scaleWithDoc: boolean;
    alignWithMargins: boolean;
    evenHeader?: string;
    evenFooter?: string;
    firstHeader?: string;
    firstFooter?: string;
  };
  margins?: {
    left?: number;
    right?: number;
    top?: number;
    bottom?: number;
    header?: number;
    footer?: number;
  };
  pageSetup?: {
    paperSize?: number;
    scale?: number;
    orientation?: "portrait" | "landscape";
    fitToWidth?: number;
    fitToHeight?: number;
    copies?: number;
    firstPageNumber?: number;
    blackAndWhite?: boolean;
    draft?: boolean;
    horizontalCentered?: boolean;
    verticalCentered?: boolean;
    showGridLines?: boolean;
    showRowColHeaders?: boolean;
  };
  fitToPage?: boolean;
  outlineProperties?: { summaryBelow?: false; summaryRight?: false };
  /** Manual page breaks, as the model's `RowBreak` / `ColBreak`: the first row or column of the new page. */
  readonly rowBreaks: { id: number; min?: number; max: number; man: number }[];
  readonly columnBreaks: { id: number; min?: number; max: number; man: number }[];
  /** Styled blank cells collected into rectangles, under `blankCells: "collapse"`. */
  styledBlanks: readonly StyledBlankRange[];
  readonly undecodedFormulas: string[];
  readonly cachedOnlyFormulas: string[];
  readonly lost: string[];
  readonly unknownRecords: Map<number, number>;
}

/** How the sheet reader treats formulas and limits. */
export interface XlsSheetReadOptions {
  readonly formulas: "preserve" | "cached";
  /** Collect styled blank cells into rectangles rather than one cell each. */
  readonly collapseBlanks?: boolean;
  readonly maxRows?: number;
  readonly maxCols?: number;
  readonly date1904: boolean;
  readonly palette: readonly string[] | undefined;
  /**
   * Take each cell as it is read rather than collecting them in `cells`, which then stays empty: a sheet's cells are
   * most of what a workbook holds, and holding all of them before the model has any doubled a read's peak memory.
   * A cell is handed over once complete — a formula once the `String`, `ShrFmla` or `Array` after it has been read —
   * with the sheet as read so far, which holds every `ColInfo` and `Row` record before it.
   */
  readonly onCell?: (cell: XlsReadCell, sheet: XlsReadSheet) => void;
  /** How the workbook spells its strings. */
  readonly strings: BiffStrings;
  /** What reading a BIFF5 sheet needs beyond a BIFF8 one. */
  readonly biff5?: XlsBiff5SheetOptions;
}

/** What reading a BIFF5 sheet needs beyond a BIFF8 one. */
export interface XlsBiff5SheetOptions {
  /** The workbook's code page. */
  readonly text: CodePageText;
  /** The workbook's external books, which the sheet's references are numbered among (and added to). */
  readonly externalBooks: XlsExternalBooks;
}

/** Record ids that hold something the model has no place for, with how a loss is named. */
const UNMODELLED: ReadonlyMap<number, string> = new Map([
  [BiffId.Table, "what-if data table"],
  [BiffId.SxView, "pivot table"],
  [BiffId.Feat, "shared feature (protected range, smart tag or list)"]
]);

/** `StandardWidth` ([MS-XLS] 2.4.324): the default column width, in 1/256 of a character. */
const STANDARD_WIDTH = 0x0099;
/** `HeaderFooter` ([MS-XLS] 2.4.137): first-page and even-page headers, read only for whether it has any. */
const HEADER_FOOTER = 0x089c;

/** The records Excel puts in every sheet that carry nothing the model holds, so are not counted as unknown. */
const IGNORED: ReadonlySet<number> = new Set<number>([
  BiffId.Dimensions,
  BiffId.Index,
  BiffId.DbCell,
  BiffId.Precision,
  BiffId.Uncalced,
  BiffId.Guts,
  BiffId.GridSet,
  BiffId.PrintRowCol,
  BiffId.Pls,
  BiffId.PhoneticInfo,
  BiffId.Continue,
  BiffId.SheetExt,
  BiffId.PLV,
  BiffId.DVal,
  BiffId.ExternCount,
  // BIFF5 repeats in a sheet's substream the window and country the globals hold, and gives it column widths of its
  // own (`GCW`) that only Excel's own layout uses.
  BiffId.Window1,
  BiffId.Country,
  BiffId.Gcw,
  0x0000
]);

/**
 * Read a worksheet substream, starting at the record after its `BOF`.
 *
 * @throws {XlsParseError} when the substream has no `EOF` or a record is malformed.
 */
export function readWorksheet(
  records: Iterator<BiffRecord>,
  sheetName: string,
  sharedStrings: readonly BiffString[],
  context: XlsFormulaContext,
  options: XlsSheetReadOptions
): XlsReadSheet {
  const sheet: XlsReadSheet = {
    calc: {},
    cells: [],
    columns: [],
    rows: [],
    merges: [],
    hyperlinks: [],
    notes: [],
    rowHeights: new Map(),
    validations: [],
    conditionalFormats: [],
    pictures: [],
    headerPictures: [],
    biff5Pictures: [],
    rowBreaks: [],
    columnBreaks: [],
    styledBlanks: [],
    undecodedFormulas: [],
    cachedOnlyFormulas: [],
    lost: [],
    unknownRecords: new Map()
  };
  const where = `Workbook stream, sheet "${sheetName}"`;
  /** The formula cell a `String`, `ShrFmla` or `Array` record that follows belongs to. */
  let lastFormula: XlsReadCell | undefined;
  /** Text of each note's text box, by object id: `Obj` names the id and the `TxO` after it holds the text. */
  const noteTexts = new Map<
    number,
    { text: string; runs: readonly (readonly [number, number])[] }
  >();
  let pendingNoteObject: number | undefined;
  /** Every `Obj`'s id, in order: the n-th belongs to the n-th shape of the drawing. */
  const objectIds: number[] = [];
  /** Each pane's active cell, from its `Selection`. */
  const selections = new Map<number, string>();
  let lostObjects = 0;
  let activeXControls = 0;
  let lostCharts = 0;
  let protect = false;
  let objectProtect = false;
  let scenarioProtect = false;
  let protectPassword = 0;
  let enhancedProtection: number | undefined;
  let frozen = false;
  let windowFlags = 0;
  let zoom: number | undefined;
  let pane: { x: number; y: number; topRow: number; leftCol: number; active: number } | undefined;
  const rowSeen = new Set<number>();
  const cellsPerRow = new Map<number, number>();
  const unmodelled = new Set<string>();
  let wsBool: number | undefined;
  let hCenter = false;
  let vCenter = false;
  let printGrid = false;
  let printHeadings = false;
  const conditionalFormats = new XlsConditionalFormatReader(context, options.palette);
  let filterCriteria = 0;
  let standardWidth: number | undefined;
  const drawing: Uint8Array[] = [];
  const headerFooterDrawing: Uint8Array[] = [];
  /** What the last `HFPicture` held, which one continuing it may leave unsaid. */
  let previousHeaderFooterPicture: "drawing" | "group" | undefined;
  let pictureObjects = 0;
  const { strings, biff5 } = options;
  /** BIFF5: the sheet's own `ExternSheet` records, which its formulas refer through. */
  const externTable: Biff5ExternTable = [];
  /** BIFF5: the external sheet whose `ExternSheet` came last, whose cells `CRN` records fill in. */
  let cacheTarget: { book: XlsExternalBook; sheet: string } | undefined;
  let formulaContext = context;
  let referencesChanged = false;
  /** The context the sheet's formulas are decoded in: for BIFF5, with the sheet's own references. */
  const contextNow = (): XlsFormulaContext => {
    if (referencesChanged && biff5 !== undefined) {
      formulaContext = {
        ...context,
        ...biff5References(externTable, context.sheetNames, context.sheetIndex, biff5.externalBooks)
      };
      referencesChanged = false;
    }
    return formulaContext;
  };
  /** The cells of an autofilter's drop-down arrows: BIFF5's from its `Obj`, BIFF8's from the drawing. */
  const filterArrows: { row: number; col: number }[] = [];
  /** BIFF8: the position among the `Obj` records of each filter arrow, whose cell the drawing gives. */
  const filterArrowObjects: number[] = [];
  let lastDropDown: "filter" | "validation" | undefined;
  /** {@link dropDownKind}, remembering which it was. */
  const generatedDropDown = (cursor: BiffCursor) => (lastDropDown = dropDownKind(cursor));
  /** BIFF5: the cells of the picture whose `ImData` comes next. */
  let pendingBiff5Picture: { anchor: NoteAnchor; editAs?: XlsReadPicture["editAs"] } | undefined;
  /** BIFF5: why each picture that could not be decoded was not. */
  const biff5PictureLosses: string[] = [];
  /** BIFF5 notes, their text still bytes: a long one goes on in further `Note` records. */
  const biff5Notes: { row: number; col: number; parts: Uint8Array[] }[] = [];

  const address = (row: number, col: number): string => encodeCell({ r: row, c: col });
  const countCell = (row: number): void => {
    const count = (cellsPerRow.get(row) ?? 0) + 1;
    cellsPerRow.set(row, count);
    if (options.maxCols !== undefined && count > options.maxCols) {
      throw limitError("column", options.maxCols);
    }
    countRow(row);
  };
  /** A row the model will hold — one with a cell, or a `Row` record that formats, sizes, hides or outlines it. */
  const countRow = (row: number): void => {
    if (!rowSeen.has(row)) {
      rowSeen.add(row);
      if (options.maxRows !== undefined && rowSeen.size > options.maxRows) {
        throw limitError("row", options.maxRows);
      }
    }
  };
  const blankRuns = options.collapseBlanks === true ? new StyledBlankRuns() : undefined;
  const pushBlank = (row: number, col: number, xf: number): void => {
    if (blankRuns === undefined) {
      push({ row, col, xf, value: null });
    } else {
      // Put in a rectangle, not held as a cell: it counts against neither `maxCols` nor `maxRows`.
      blankRuns.add(row, col, xf);
    }
  };
  /** Cells read but not yet handed to `onCell`: the last formula's, until the records completing it are read. */
  const pending: XlsReadCell[] = [];
  const onCell = options.onCell;
  const push = (cell: XlsReadCell): void => {
    countCell(cell.row);
    (onCell === undefined ? sheet.cells : pending).push(cell);
  };
  const flush = (): void => {
    for (const cell of pending) {
      onCell!(cell, sheet);
    }
    pending.length = 0;
  };

  for (let next = records.next(); next.done !== true; next = records.next()) {
    const record = next.value;
    const at = `${where}, record 0x${record.id.toString(16).padStart(4, "0")} at ${record.offset}`;
    const cursor = new BiffCursor(record.fragments, at);
    // A `String`, `ShrFmla` or `Array` belongs to the formula right before it; any other record ends that window.
    if (
      record.id !== BiffId.String &&
      record.id !== BiffId.ShrFmla &&
      record.id !== BiffId.Array &&
      record.id !== BiffId.Formula
    ) {
      lastFormula = undefined;
    }
    if (
      pending.length > 0 &&
      record.id !== BiffId.String &&
      record.id !== BiffId.ShrFmla &&
      record.id !== BiffId.Array
    ) {
      flush();
    }
    switch (record.id) {
      case BiffId.Eof:
        return finish();
      case BiffId.Bof: {
        // A nested substream: an embedded chart. Its records are skipped to its own `EOF`.
        skipSubstream(records, at);
        lostCharts++;
        continue;
      }
      case BiffId.Number: {
        const row = cursor.u16();
        const col = cursor.u16();
        push({ row, col, xf: cursor.u16(), value: cursor.f64() });
        continue;
      }
      case BiffId.RK: {
        const row = cursor.u16();
        const col = cursor.u16();
        push({ row, col, xf: cursor.u16(), value: decodeRk(cursor.u32()) });
        continue;
      }
      case BiffId.MulRk: {
        const row = cursor.u16();
        const first = cursor.u16();
        const count = (cursor.remaining() - 2) / 6;
        for (let index = 0; index < count; index++) {
          const xf = cursor.u16();
          push({ row, col: first + index, xf, value: decodeRk(cursor.u32()) });
        }
        continue;
      }
      case BiffId.Blank: {
        const row = cursor.u16();
        const col = cursor.u16();
        pushBlank(row, col, cursor.u16());
        continue;
      }
      case BiffId.MulBlank: {
        const row = cursor.u16();
        const first = cursor.u16();
        const count = (cursor.remaining() - 2) / 2;
        for (let index = 0; index < count; index++) {
          pushBlank(row, first + index, cursor.u16());
        }
        continue;
      }
      case BiffId.LabelSst: {
        const row = cursor.u16();
        const col = cursor.u16();
        const xf = cursor.u16();
        const index = cursor.u32();
        const entry = sharedStrings[index];
        if (entry === undefined) {
          throw new XlsParseError(at, `shared string ${index} does not exist`);
        }
        push({
          row,
          col,
          xf,
          value: entry.text,
          ...(entry.runs === undefined ? {} : { runs: entry.runs })
        });
        continue;
      }
      case BiffId.Label: {
        const row = cursor.u16();
        const col = cursor.u16();
        const xf = cursor.u16();
        push({ row, col, xf, value: strings.counted(cursor, 2) });
        continue;
      }
      case BiffId.RString: {
        const row = cursor.u16();
        const col = cursor.u16();
        const xf = cursor.u16();
        const { text, runs } =
          biff5 === undefined ? readRichString8(cursor) : readRichString5(cursor, biff5.text);
        push({ row, col, xf, value: text, ...(runs.length === 0 ? {} : { runs }) });
        continue;
      }
      case BiffId.BoolErr: {
        const row = cursor.u16();
        const col = cursor.u16();
        const xf = cursor.u16();
        const value = cursor.u8();
        const isError = cursor.u8() === 1;
        if (isError) {
          const text = errorTextOf(value);
          if (text === undefined) {
            throw new XlsParseError(at, `unknown error code 0x${value.toString(16)}`);
          }
          push({ row, col, xf, value: text, isError: true });
        } else {
          push({ row, col, xf, value: value !== 0 });
        }
        continue;
      }
      case BiffId.Formula: {
        lastFormula = readFormulaCell(cursor, at, contextNow(), options, sheet, sheetName, address);
        push(lastFormula);
        continue;
      }
      case BiffId.String: {
        if (lastFormula !== undefined) {
          lastFormula.value = strings.counted(cursor, 2);
        }
        lastFormula = undefined;
        continue;
      }
      case BiffId.ShrFmla:
      case BiffId.Array: {
        const firstRow = cursor.u16();
        const lastRow = cursor.u16();
        const firstCol = cursor.u8();
        const lastCol = cursor.u8();
        if (record.id === BiffId.ShrFmla) {
          cursor.skip(2);
        } else {
          cursor.skip(6);
        }
        const length = cursor.u16();
        const rgce = cursor.bytes(length);
        const extra = cursor.bytes(cursor.remaining());
        const master = lastFormula;
        if (master === undefined) {
          throw new XlsParseError(at, "a shared or array formula with no formula cell before it");
        }
        const ref = encodeRange({ r: firstRow, c: firstCol }, { r: lastRow, c: lastCol });
        master.shareType = record.id === BiffId.ShrFmla ? "shared" : "array";
        master.ref = ref;
        delete master.master;
        if (options.formulas === "cached") {
          continue;
        }
        try {
          master.formula = decodeFormula(
            rgce,
            extra,
            {
              ...contextNow(),
              origin: { row: master.row, col: master.col },
              role: record.id === BiffId.ShrFmla ? "cell" : "array"
            },
            at
          );
        } catch (error) {
          if (!isUndecodable(error)) {
            throw error;
          }
          sheet.undecodedFormulas.push(address(master.row, master.col));
          delete master.shareType;
          delete master.ref;
        }
        continue;
      }
      case BiffId.Row: {
        const row = cursor.u16();
        cursor.skip(4);
        const height = cursor.u16();
        cursor.skip(4);
        const flags = cursor.u8();
        cursor.u8();
        const xfField = cursor.u16();
        const outlineLevel = flags & 0x07;
        const collapsed = (flags & 0x10) !== 0;
        const hidden = (flags & 0x20) !== 0;
        const customHeight = (flags & 0x40) !== 0;
        const formatted = (flags & 0x80) !== 0;
        if ((height & 0x8000) === 0) {
          sheet.rowHeights.set(row, height / 20);
        }
        if (outlineLevel === 0 && !collapsed && !hidden && !customHeight && !formatted) {
          continue;
        }
        countRow(row);
        sheet.rows.push({
          row,
          ...(customHeight ? { height: (height & 0x7fff) / 20 } : {}),
          hidden,
          outlineLevel,
          collapsed,
          ...(formatted ? { xf: xfField & 0x0fff } : {})
        });
        continue;
      }
      case BiffId.ColInfo: {
        const first = cursor.u16();
        const last = cursor.u16();
        const width = cursor.u16();
        const xf = cursor.u16();
        const flags = cursor.u16();
        sheet.columns.push({
          first,
          // `colLast` may be 256, one past the last column BIFF8 has, to mean "to the end".
          last: Math.min(last, 0xff),
          width: width / 256,
          xf,
          hidden: (flags & 0x01) !== 0,
          customWidth: (flags & 0x02) !== 0,
          bestFit: (flags & 0x04) !== 0,
          outlineLevel: (flags >> 8) & 0x07,
          collapsed: (flags & 0x1000) !== 0
        });
        continue;
      }
      case BiffId.MsoDrawing:
        drawing.push(...record.fragments);
        continue;
      case BiffId.HFPicture: {
        const kind = headerFooterPictureKind(record.fragments, previousHeaderFooterPicture);
        previousHeaderFooterPicture = kind;
        if (kind === "drawing") {
          headerFooterDrawing.push(headerFooterPictureBody(record.fragments));
          continue;
        }
        break;
      }
      case BiffId.BkHim: {
        // `BkHim` ([MS-XLS] 2.4.19): `cf`, two reserved bytes, `lcb`, then the picture — for `cf` 9 a device-independent
        // bitmap, which is how Excel stores every background whatever it was given. The other form (`cf` 0x0E,
        // "native") is not one Excel writes.
        const format = cursor.u16();
        cursor.skip(2);
        const length = cursor.u32();
        const png =
          format === 0x0009
            ? dibToPng(cursor.bytes(Math.min(length, cursor.remaining())))
            : undefined;
        if (png === undefined) {
          sheet.lost.push(
            `${sheetName}: background picture in a form this reader does not decode (cf ${format})`
          );
        } else {
          sheet.background = png;
        }
        continue;
      }
      case HEADER_FOOTER: {
        cursor.skip(12 + 16);
        const flags = cursor.u16();
        const lengths = [cursor.u16(), cursor.u16(), cursor.u16(), cursor.u16()];
        // Each string is an `XLUnicodeString` whose count repeats the one above, present only when that is not 0.
        const [evenHeader, evenFooter, firstHeader, firstFooter] = lengths.map(length =>
          length === 0 ? undefined : readXlUnicodeString(cursor, 2)
        );
        sheet.extraHeaders = {
          differentOddEven: (flags & 0x01) !== 0,
          differentFirst: (flags & 0x02) !== 0,
          scaleWithDoc: (flags & 0x04) !== 0,
          alignWithMargins: (flags & 0x08) !== 0,
          ...(evenHeader === undefined ? {} : { evenHeader }),
          ...(evenFooter === undefined ? {} : { evenFooter }),
          ...(firstHeader === undefined ? {} : { firstHeader }),
          ...(firstFooter === undefined ? {} : { firstFooter })
        };
        continue;
      }
      case BiffId.CalcMode:
      case BiffId.CalcCount:
      case BiffId.RefMode:
      case BiffId.Iteration:
      case BiffId.Delta:
      case BiffId.CalcSaveRecalc:
        readSheetCalcSetting(record.id, cursor, sheet.calc);
        continue;
      case BiffId.CodeName:
        // BIFF8's, and its string BIFF8's spelling.
        if (biff5 === undefined) {
          const codeName = readXlUnicodeString(cursor);
          if (codeName !== "") {
            sheet.codeName = codeName;
          }
        }
        continue;
      case STANDARD_WIDTH:
        standardWidth = cursor.u16() / 256;
        sheet.standardWidth = standardWidth;
        continue;
      case BiffId.DefColWidth:
        sheet.defaultColWidth = cursor.u16();
        continue;
      case BiffId.DefaultRowHeight: {
        const flags = cursor.u16();
        const height = cursor.u16();
        sheet.defaultRowPoints = height / 20;
        if ((flags & 0x02) === 0) {
          sheet.defaultRowHeight = height / 20;
        }
        continue;
      }
      case BiffId.MergeCells: {
        const count = cursor.u16();
        for (let index = 0; index < count; index++) {
          const firstRow = cursor.u16();
          const lastRow = cursor.u16();
          const firstCol = cursor.u16();
          const lastCol = cursor.u16();
          sheet.merges.push(`${address(firstRow, firstCol)}:${address(lastRow, lastCol)}`);
        }
        continue;
      }
      case BiffId.Window2: {
        windowFlags = cursor.u16();
        frozen = (windowFlags & 0x08) !== 0;
        continue;
      }
      case BiffId.Scl: {
        const numerator = cursor.u16();
        const denominator = cursor.u16();
        if (denominator !== 0) {
          zoom = Math.round((numerator * 100) / denominator);
        }
        continue;
      }
      case BiffId.Selection: {
        // `pnn`, then the active cell; the selected ranges after it are not held by the model.
        const selectionPane = cursor.u8();
        const row = cursor.u16();
        const col = cursor.u16();
        selections.set(selectionPane, address(row, col));
        continue;
      }
      case BiffId.Pane: {
        const x = cursor.u16();
        const y = cursor.u16();
        const topRow = cursor.u16();
        const leftCol = cursor.u16();
        pane = { x, y, topRow, leftCol, active: cursor.u8() };
        continue;
      }
      case BiffId.SheetExt: {
        // `FrtHeader` (12 bytes), `cb`, then `icvPlain` in the low seven bits. The long form (`cb` 0x28) adds a
        // `CFColor` — the exact RGB or theme colour Excel 2007+ shows — which wins over the palette entry.
        cursor.skip(12);
        const size = cursor.u32();
        const icv = cursor.u32() & 0x7f;
        let color: Partial<Color> | undefined =
          icv === 0x7f ? undefined : paletteColor(icv, options.palette);
        if (size >= 0x28 && cursor.remaining() >= 20) {
          cursor.u32();
          const type = cursor.u32();
          const value = cursor.bytes(4);
          const tint = cursor.f64();
          // The tint as stored: rounded to six places it named another tint than the colour shows.
          const tinted = (base: Partial<Color>): Partial<Color> =>
            tint === 0 ? base : { ...base, tint };
          if (type === 1) {
            const indexed = paletteColor(value[0] | (value[1] << 8), options.palette);
            color = indexed === undefined ? undefined : tinted(indexed);
          } else if (type === 2) {
            color = tinted({
              argb: `FF${[value[0], value[1], value[2]]
                .map(byte => byte.toString(16).padStart(2, "0").toUpperCase())
                .join("")}`
            });
          } else if (type === 3) {
            color = tinted({ theme: value[0] | (value[1] << 8) });
          } else if (type === 0) {
            color = undefined;
          }
        }
        if (color !== undefined) {
          sheet.tabColor = color;
        }
        continue;
      }
      case BiffId.FeatHdr: {
        // `FrtHeader`, `isf`, a reserved byte, `cbHdrData`, then — for sheet protection (`isf` 2) — the
        // `EnhancedProtection` bits, each of which *allows* an action ([MS-XLS] 2.4.137, 2.5.104).
        cursor.skip(12);
        const isf = cursor.u16();
        cursor.u8();
        const size = cursor.u32();
        if (isf === 2 && size !== 0 && cursor.remaining() >= 4) {
          enhancedProtection = cursor.u32();
        }
        continue;
      }
      case BiffId.Protect:
        protect = cursor.u16() !== 0;
        continue;
      case BiffId.ObjProtect:
        objectProtect = cursor.u16() !== 0;
        continue;
      case BiffId.ScenarioProtect:
        scenarioProtect = cursor.u16() !== 0;
        continue;
      case BiffId.Password:
        protectPassword = cursor.u16();
        continue;
      case BiffId.Header:
      case BiffId.Footer: {
        if (cursor.remaining() === 0) {
          continue;
        }
        const text = strings.counted(cursor, biff5 === undefined ? 2 : 1);
        if (record.id === BiffId.Header) {
          sheet.header = text;
        } else {
          sheet.footer = text;
        }
        continue;
      }
      case BiffId.LeftMargin:
      case BiffId.RightMargin:
      case BiffId.TopMargin:
      case BiffId.BottomMargin: {
        const key =
          record.id === BiffId.LeftMargin
            ? "left"
            : record.id === BiffId.RightMargin
              ? "right"
              : record.id === BiffId.TopMargin
                ? "top"
                : "bottom";
        sheet.margins = { ...sheet.margins, [key]: cursor.f64() };
        continue;
      }
      case BiffId.Setup: {
        const paperSize = cursor.u16();
        const scale = cursor.u16();
        const firstPage = cursor.i16();
        const fitWidth = cursor.u16();
        const fitHeight = cursor.u16();
        const flags = cursor.u16();
        cursor.skip(4);
        const headerMargin = cursor.f64();
        const footerMargin = cursor.f64();
        const copies = cursor.remaining() >= 2 ? cursor.u16() : 1;
        sheet.margins = { ...sheet.margins, header: headerMargin, footer: footerMargin };
        // `fNoPls`: the printer fields are not initialised, and only the margins are meaningful.
        if ((flags & 0x04) !== 0) {
          continue;
        }
        sheet.pageSetup = {
          ...sheet.pageSetup,
          ...(paperSize === 0 ? {} : { paperSize }),
          ...(scale === 100 || scale === 0 ? {} : { scale }),
          ...((flags & 0x40) !== 0
            ? {}
            : { orientation: (flags & 0x02) !== 0 ? "portrait" : "landscape" }),
          fitToWidth: fitWidth,
          fitToHeight: fitHeight,
          ...(copies > 1 ? { copies } : {}),
          ...((flags & 0x80) !== 0 ? { firstPageNumber: firstPage } : {}),
          ...((flags & 0x08) !== 0 ? { blackAndWhite: true } : {}),
          ...((flags & 0x10) !== 0 ? { draft: true } : {})
        };
        continue;
      }
      case BiffId.HCenter:
        hCenter = cursor.u16() !== 0;
        continue;
      case BiffId.VCenter:
        vCenter = cursor.u16() !== 0;
        continue;
      case BiffId.PrintGrid:
        printGrid = cursor.u16() !== 0;
        continue;
      case BiffId.PrintRowCol:
        printHeadings = cursor.u16() !== 0;
        continue;
      case BiffId.WsBool:
        wsBool = cursor.u16();
        continue;
      case BiffId.HorizontalPageBreaks:
      case BiffId.VerticalPageBreaks: {
        const count = cursor.u16();
        for (let index = 0; index < count; index++) {
          const id = cursor.u16();
          // A BIFF5 break spans the whole row or column, which is how Excel 16 reads one: `max` 65,535 for a row
          // break and 1,048,575 for a column break, as its XLSX of such a sheet writes them.
          const min = biff5 === undefined ? cursor.u16() : 0;
          const max =
            biff5 !== undefined
              ? record.id === BiffId.HorizontalPageBreaks
                ? 65535
                : 1048575
              : cursor.u16();
          // `min` is left out at its default, 0, as the XLSX reader leaves it out of a break Excel wrote.
          (record.id === BiffId.HorizontalPageBreaks ? sheet.rowBreaks : sheet.columnBreaks).push({
            id,
            ...(min === 0 ? {} : { min }),
            max,
            man: 1
          });
        }
        continue;
      }
      case BiffId.Obj: {
        if (biff5 !== undefined) {
          const { type, flags, nameLength, anchor } = readBiff5ObjectHeader(cursor);
          pendingBiff5Picture = undefined;
          if (type === 0x08) {
            pictureObjects++;
            // Its image is the `ImData` record after it.
            pendingBiff5Picture = {
              anchor,
              // Flag 0x04 moves the picture with its cells and 0x02 sizes it with them, as Excel 16 reads the files
              // it writes: both for a two-cell anchor, the first alone for `oneCell`, neither for `absolute`.
              ...((flags & 0x04) === 0
                ? { editAs: "absolute" as const }
                : (flags & 0x02) === 0
                  ? { editAs: "oneCell" as const }
                  : {})
            };
          } else if (type === 0x14 && isBiff5FilterArrow(cursor, nameLength)) {
            filterArrows.push({ row: anchor.row1, col: anchor.col1 });
          } else {
            lostObjects++;
          }
          continue;
        }
        // `FtCmo` comes first: `ft`, `cb`, then the object type and id.
        cursor.u16();
        cursor.u16();
        const type = cursor.u16();
        const id = cursor.u16();
        objectIds.push(id);
        if (type === 0x19) {
          pendingNoteObject = id;
        } else if (type === 0x08) {
          pendingNoteObject = undefined;
          // An ActiveX control is a picture object too, its `FtPioGrbit` marked `fCtl`; its data is in the `Ctls`
          // stream, and the drawing has no picture for it.
          if (isActiveXControl(cursor)) {
            activeXControls++;
          } else {
            pictureObjects++;
          }
        } else if (type === 0x14 && generatedDropDown(cursor) !== undefined) {
          // The arrow Excel draws for an autofilter column or a list validation: part of that feature, not an object.
          // A filter's arrows are found in the drawing once it is read, to give the filter a range if it has none.
          pendingNoteObject = undefined;
          if (lastDropDown === "filter") {
            filterArrowObjects.push(objectIds.length - 1);
          }
        } else {
          pendingNoteObject = undefined;
          lostObjects++;
        }
        continue;
      }
      case BiffId.TxO: {
        if (pendingNoteObject === undefined) {
          continue;
        }
        cursor.skip(10);
        const length = cursor.u16();
        // The text fills the `Continue`s after the record — as many as it needs, each opening with its own
        // `fHighByte` — and the formatting runs start in the `Continue` after the one the text ends in.
        let text = "";
        let runsFrom = 2;
        if (record.fragments.length > 1 && length > 0) {
          const textCursor = new BiffCursor(record.fragments.slice(1), at);
          text = readXlUnicodeStringNoCch(textCursor, length);
          runsFrom = 1 + textCursor.fragmentIndex() + 1;
        }
        // `TxORuns` ([MS-XLS] 2.5.272): eight bytes a run, the last one marking the end.
        const runs: (readonly [number, number])[] = [];
        if (record.fragments.length > runsFrom) {
          const runCursor = new BiffCursor(record.fragments.slice(runsFrom), at);
          while (runCursor.remaining() >= 8) {
            const ich = runCursor.u16();
            const ifnt = runCursor.u16();
            runCursor.skip(4);
            if (ich < text.length) {
              runs.push([ich, ifnt]);
            }
          }
        }
        noteTexts.set(pendingNoteObject, { text, runs });
        pendingNoteObject = undefined;
        continue;
      }
      case BiffId.Note: {
        if (biff5 !== undefined) {
          // BIFF5's note is the cell, the text's length and as much of it as fits; the rest follows in `Note` records
          // whose row is 0xFFFF, each with its part's length. It has no author and no box.
          const row = cursor.u16();
          const col = cursor.u16();
          const length = cursor.u16();
          const part = cursor.bytes(Math.min(length, cursor.remaining()));
          if (row !== 0xffff) {
            biff5Notes.push({ row, col, parts: [part] });
          } else {
            biff5Notes.at(-1)?.parts.push(part);
          }
          continue;
        }
        const row = cursor.u16();
        const col = cursor.u16();
        cursor.u16();
        const id = cursor.u16();
        const author = cursor.remaining() >= 3 ? readXlUnicodeString(cursor, 2) : "";
        const body = noteTexts.get(id);
        sheet.notes.push({
          row,
          col,
          author,
          text: body?.text ?? "",
          runs: body?.runs ?? [],
          objectId: id
        });
        continue;
      }
      case BiffId.HLinkTooltip: {
        // `FrtRefHeaderNoGrbit` — the record type and the link's range — then the tooltip, NUL-terminated.
        cursor.skip(10);
        const tooltip = cursor
          .chars(Math.floor(cursor.remaining() / 2), true)
          .replace(TRAILING_NULS, "");
        const link = sheet.hyperlinks.at(-1);
        if (link !== undefined && tooltip !== "") {
          sheet.hyperlinks[sheet.hyperlinks.length - 1] = { ...link, tooltip };
        }
        continue;
      }
      case BiffId.HLink: {
        const link = readHyperlink(cursor);
        if (link === undefined) {
          sheet.lost.push(`${sheetName}: a hyperlink whose target this reader cannot decode`);
        } else {
          sheet.hyperlinks.push(link);
        }
        continue;
      }
      case BiffId.CondFmt:
        conditionalFormats.condFmt(cursor, false);
        continue;
      case BiffId.CondFmt12:
        conditionalFormats.condFmt(cursor, true);
        continue;
      case BiffId.CF:
        conditionalFormats.cf(cursor, at);
        continue;
      case BiffId.CF12:
        conditionalFormats.cf12(cursor, at);
        continue;
      case BiffId.CFEx:
        conditionalFormats.cfEx(cursor, at);
        continue;
      case BiffId.AutoFilterInfo:
        sheet.autoFilter = true;
        continue;
      case BiffId.AutoFilter:
        filterCriteria++;
        continue;
      case BiffId.FilterMode:
        continue;
      case BiffId.ImData: {
        if (biff5 === undefined || pendingBiff5Picture === undefined) {
          break;
        }
        const picture = readBiff5Picture(cursor.bytes(cursor.remaining()));
        if ("data" in picture) {
          sheet.biff5Pictures.push({ image: picture, ...pendingBiff5Picture });
        } else {
          biff5PictureLosses.push(picture.reason);
        }
        pendingBiff5Picture = undefined;
        continue;
      }
      case BiffId.ExternSheet:
        if (biff5 === undefined) {
          break;
        }
        {
          const sheet = readBiff5ExternSheet(cursor, biff5.text);
          externTable.push({ sheet, names: [] });
          // The `XCT` after an external sheet's record caches its cells.
          cacheTarget = undefined;
          if (sheet.kind === "external" && sheet.sheet !== undefined) {
            const book = externalBook(biff5.externalBooks, sheet.book, sheet.book);
            externalSheet(book, sheet.sheet);
            cacheTarget = { book, sheet: sheet.sheet };
          }
        }
        referencesChanged = true;
        continue;
      case BiffId.XCT:
        if (biff5 === undefined) {
          break;
        }
        continue;
      case BiffId.CRN:
        if (biff5 === undefined || cacheTarget === undefined) {
          break;
        }
        readCrn(cursor, strings, cachedSheet(cacheTarget.book, cacheTarget.sheet));
        continue;
      case BiffId.ExternName: {
        const entry = externTable.at(-1);
        if (biff5 === undefined || entry === undefined) {
          break;
        }
        cursor.u16();
        cursor.skip(4);
        entry.names.push(strings.counted(cursor, 1));
        referencesChanged = true;
        continue;
      }
      case BiffId.DV: {
        const validation = readValidation(cursor, contextNow(), options.date1904, at);
        if (validation === undefined) {
          sheet.lost.push(
            `${sheetName}: a data validation whose formula this reader cannot decode`
          );
        } else {
          sheet.validations.push(validation);
        }
        continue;
      }
      default:
        break;
    }
    const unmodelledName = UNMODELLED.get(record.id);
    if (unmodelledName !== undefined) {
      unmodelled.add(unmodelledName);
      continue;
    }
    if (!IGNORED.has(record.id)) {
      sheet.unknownRecords.set(record.id, (sheet.unknownRecords.get(record.id) ?? 0) + 1);
    }
  }
  throw new XlsParseError(where, "the sheet's substream has no EOF record");

  function finish(): XlsReadSheet {
    if (pending.length > 0) {
      flush();
    }
    for (const note of biff5Notes) {
      sheet.notes.push({
        row: note.row,
        col: note.col,
        author: "",
        text: biff5!.text.decode(concatUint8Arrays(note.parts)),
        runs: [],
        size: BIFF5_NOTE_SIZE
      });
    }
    if (blankRuns !== undefined) {
      sheet.styledBlanks = blankRuns.ranges();
    }
    if (frozen && pane !== undefined) {
      sheet.view = {
        frozen: { columns: pane.x, rows: pane.y, topLeft: address(pane.topRow, pane.leftCol) }
      };
    } else if (pane !== undefined && (pane.x !== 0 || pane.y !== 0)) {
      sheet.view = { split: { x: pane.x, y: pane.y, topLeft: address(pane.topRow, pane.leftCol) } };
    }
    const view: Record<string, unknown> = { ...sheet.view };
    if (
      pane !== undefined &&
      (sheet.view?.frozen !== undefined || sheet.view?.split !== undefined)
    ) {
      view.activePane = (["bottomRight", "topRight", "bottomLeft", "topLeft"] as const)[
        pane.active & 0x03
      ];
    }
    if ((windowFlags & 0x02) === 0 && windowFlags !== 0) {
      view.showGridLines = false;
    }
    if ((windowFlags & 0x04) === 0 && windowFlags !== 0) {
      view.showRowColHeaders = false;
    }
    if ((windowFlags & 0x10) === 0 && windowFlags !== 0) {
      view.showZeros = false;
    }
    if ((windowFlags & 0x01) !== 0) {
      view.showFormulas = true;
    }
    if ((windowFlags & 0x80) === 0 && windowFlags !== 0) {
      view.showOutlineSymbols = false;
    }
    if ((windowFlags & 0x40) !== 0) {
      view.rightToLeft = true;
    }
    if ((windowFlags & 0x200) !== 0) {
      view.tabSelected = true;
    }
    if (zoom !== undefined && zoom !== 100) {
      view.zoomScale = zoom;
    }
    // A sheet with no `Pane` has only the top-left pane (3).
    const activeCell = selections.get(pane === undefined ? 3 : pane.active & 0x03);
    if (activeCell !== undefined && activeCell !== "A1") {
      view.activeCell = activeCell;
    }
    sheet.view = Object.keys(view).length === 0 ? undefined : (view as XlsReadView);
    if (protect) {
      sheet.protection = {
        objects: objectProtect,
        scenarios: scenarioProtect,
        ...(enhancedProtection === undefined ? {} : { allowed: enhancedProtection }),
        password: protectPassword
      };
    }
    if (wsBool !== undefined) {
      if ((wsBool & 0x0100) !== 0) {
        sheet.fitToPage = true;
      }
      sheet.outlineProperties = {
        ...((wsBool & 0x40) === 0 ? { summaryBelow: false as const } : {}),
        ...((wsBool & 0x80) === 0 ? { summaryRight: false as const } : {})
      };
    }
    if (hCenter || vCenter || printGrid || printHeadings) {
      sheet.pageSetup = {
        ...sheet.pageSetup,
        ...(hCenter ? { horizontalCentered: true } : {}),
        ...(vCenter ? { verticalCentered: true } : {}),
        ...(printGrid ? { showGridLines: true } : {}),
        ...(printHeadings ? { showRowColHeaders: true } : {})
      };
    }
    // Excel covers every column it was not told about with a `ColInfo` of the standard width, the default format and
    // no flags: a record restating the defaults, which an XLSX of the same sheet has no `<col>` for.
    if (standardWidth !== undefined) {
      const kept = sheet.columns.filter(
        column =>
          column.width !== standardWidth ||
          column.xf !== DEFAULT_CELL_XF ||
          column.hidden ||
          column.customWidth ||
          column.bestFit ||
          column.outlineLevel !== 0 ||
          column.collapsed
      );
      sheet.columns.splice(0, sheet.columns.length, ...kept);
    }
    if (headerFooterDrawing.length > 0) {
      sheet.headerPictures = readHeaderFooterPictures(concatUint8Arrays(headerFooterDrawing));
    }
    if (drawing.length > 0) {
      const joined = concatUint8Arrays(drawing);
      sheet.pictures = readDrawingPictures(joined);
      const anchors = readDrawingObjectAnchors(joined);
      for (const note of sheet.notes) {
        const index = note.objectId === undefined ? -1 : objectIds.indexOf(note.objectId);
        const anchor = index < 0 ? undefined : anchors[index];
        if (anchor !== undefined) {
          note.anchor = anchor;
        }
      }
      for (const index of filterArrowObjects) {
        const anchor = anchors[index];
        if (anchor !== undefined) {
          filterArrows.push({ row: anchor.row1, col: anchor.col1 });
        }
      }
    }
    if (
      filterArrows.length > 0 &&
      filterArrows.every(arrow => arrow.row === filterArrows[0]!.row)
    ) {
      const columns = filterArrows.map(arrow => arrow.col);
      sheet.filterArrowRange = encodeRange(
        { r: filterArrows[0]!.row, c: Math.min(...columns) },
        { r: filterArrows[0]!.row, c: Math.max(...columns) }
      );
    }
    if (biff5 !== undefined) {
      for (const reason of biff5PictureLosses) {
        sheet.lost.push(`${sheetName}: ${reason}, which the model's images cannot hold`);
      }
      const unread = pictureObjects - sheet.biff5Pictures.length - biff5PictureLosses.length;
      if (unread > 0) {
        sheet.lost.push(`${sheetName}: ${unread} picture(s) with no image data`);
      }
    } else if (pictureObjects > sheet.pictures.length) {
      sheet.lost.push(
        `${sheetName}: ${pictureObjects - sheet.pictures.length} picture(s) whose drawing could not be read`
      );
    }
    if (activeXControls > 0) {
      sheet.lost.push(
        `${sheetName}: ${activeXControls} ActiveX control(s), which the model does not hold`
      );
    }
    sheet.conditionalFormats = conditionalFormats.finish();
    for (const block of sheet.conditionalFormats) {
      for (const item of block.lost) {
        sheet.lost.push(`${sheetName}: conditional formatting on ${block.ref}: ${item}`);
      }
    }
    if (filterCriteria > 0) {
      sheet.lost.push(
        `${sheetName}: ${filterCriteria} autofilter column criteria (the model keeps only the filter's range)`
      );
    }
    for (const name of unmodelled) {
      sheet.lost.push(`${sheetName}: ${name}`);
    }
    if (lostObjects > 0) {
      sheet.lost.push(
        `${sheetName}: ${lostObjects} drawing object(s) (pictures, shapes or controls)`
      );
    }
    if (lostCharts > 0) {
      sheet.lost.push(`${sheetName}: ${lostCharts} embedded chart(s)`);
    }
    return sheet;
  }
}

/** An `RString` ([MS-XLS] 2.4.218): an `XLUnicodeString`, then 16-bit runs of 16-bit positions and fonts. */
function readRichString8(cursor: BiffCursor): {
  text: string;
  runs: [number, number][];
} {
  const text = readXlUnicodeString(cursor, 2);
  const count = cursor.remaining() >= 2 ? cursor.u16() : 0;
  const runs: [number, number][] = [];
  for (let index = 0; index < count; index++) {
    runs.push([cursor.u16(), cursor.u16()]);
  }
  return { text, runs };
}

/**
 * BIFF5's `RString`: a byte string, then an 8-bit count of runs of an 8-bit position and an 8-bit font. A position is
 * a byte offset into the string, which is turned into a character one: Excel 16 writes `日本` then a bold `語abc` in
 * code page 932 as runs at 4 and 9 (`excel-dbcs-biff5.xls`).
 */
function readRichString5(
  cursor: BiffCursor,
  text: CodePageText
): { text: string; runs: [number, number][] } {
  const bytes = cursor.bytes(cursor.u16());
  const decoded = text.decode(bytes);
  const count = cursor.remaining() >= 1 ? cursor.u8() : 0;
  const runs: [number, number][] = [];
  for (let index = 0; index < count && cursor.remaining() >= 2; index++) {
    const position = cursor.u8();
    const font = cursor.u8();
    runs.push([text.decode(bytes.subarray(0, position)).length, font]);
  }
  return { text: decoded, runs };
}

/** The limit error the XLSX and XLSB readers throw for the same option. */
function limitError(kind: "row" | "column", allowed: number): ExcelLimitExceededError {
  return new ExcelLimitExceededError(kind, allowed, {
    limit: kind === "row" ? "maxRows" : "maxCols"
  });
}

/**
 * Whether a combo box's `FtLbsData` ([MS-XLS] 2.5.146) names it an autofilter or validation drop-down (`lct` 3 or 6),
 * and which. The cursor stands after `FtCmo`'s object id.
 */
function dropDownKind(cursor: BiffCursor): "filter" | "validation" | undefined {
  cursor.skip(cursor.remaining() >= 14 ? 14 : cursor.remaining());
  while (cursor.remaining() >= 4) {
    const ft = cursor.u16();
    const size = cursor.u16();
    if (ft === 0x13) {
      const formulaSize = cursor.u16();
      cursor.skip(formulaSize);
      if (cursor.remaining() < 6) {
        return undefined;
      }
      cursor.skip(4);
      const lct = cursor.u16() >>> 8;
      return lct === 3 ? "filter" : lct === 6 ? "validation" : undefined;
    }
    if (ft === 0x00 || size > cursor.remaining()) {
      return undefined;
    }
    cursor.skip(size);
  }
  return undefined;
}

/**
 * A BIFF5 `Obj` record's 34-byte header, leaving the cursor after it: a count, the type, the id, flags, the anchor
 * (sixteen bytes: column, offset, row, offset, then the bottom-right the same way), a macro size, an unused word, the
 * name's length and another unused word. [MS-XLS] documents only
 * BIFF8's record; this is LibreOffice's (`XclImpDrawObjBase::ReadObj5`).
 */
/**
 * Whether the picture `Obj` the cursor is in, just past its `FtCmo` id, is an ActiveX control: its `FtPioGrbit`
 * ([MS-XLS] 2.5.157) has `fCtl` (0x0010) set.
 */
function isActiveXControl(cursor: BiffCursor): boolean {
  // The rest of `FtCmo`: its flags and twelve unused bytes. Then the subrecords, each `ft`, `cb` and the data.
  if (cursor.remaining() < 14) {
    return false;
  }
  cursor.skip(14);
  while (cursor.remaining() >= 4) {
    const ft = cursor.u16();
    const cb = cursor.u16();
    if (ft === 0x0008 && cb >= 2 && cursor.remaining() >= 2) {
      return (cursor.u16() & 0x0010) !== 0;
    }
    if (ft === 0x0000 || cb > cursor.remaining()) {
      return false;
    }
    cursor.skip(cb);
  }
  return false;
}

/**
 * The box Excel 16 gives a BIFF5 note, which has no shape of its own: 104 by 69 of Excel's pixels, on every note of the
 * BIFF5 fixtures whatever its text or cell (Excel for Mac, whose pixels are points, states it as `104pt` × `69pt`). In
 * the model's points at 96 dpi, so that the anchor written for it is those 104 × 69 pixels again.
 */
const BIFF5_NOTE_SIZE = { width: 78, height: 51.75 } as const;

function readBiff5ObjectHeader(cursor: BiffCursor): {
  type: number;
  flags: number;
  nameLength: number;
  /** The cells the object spans, its offsets in 1/1024 of a column and 1/256 of a row, as BIFF8's client anchor. */
  anchor: NoteAnchor;
} {
  cursor.u32();
  const type = cursor.u16();
  cursor.u16();
  const flags = cursor.u16();
  const [col1, dx1, row1, dy1, col2, dx2, row2, dy2] = Array.from({ length: 8 }, () =>
    cursor.u16()
  );
  cursor.skip(2 + 2);
  const nameLength = cursor.u16();
  cursor.skip(2);
  return { type, flags, nameLength, anchor: { col1, dx1, row1, dy1, col2, dx2, row2, dy2 } };
}

/**
 * Whether a BIFF5 drop-down — the cursor after its {@link readBiff5ObjectHeader} — is the arrow Excel draws for an
 * autofilter column: a drop-down of the "simple" style (`2` in the low bits of its style flags), a button with no text
 * area, as LibreOffice tells one (`XclImpDropDownObj::ReadFullLbsData`). The style follows the frame (10 bytes), the
 * scroll data (20), 46 bytes of placement and font, the name (a counted byte string, padded to an even offset), and
 * the macro, the linked cell and the source range, each a length and the bytes; then four words of list data.
 */
function isBiff5FilterArrow(cursor: BiffCursor, nameLength: number): boolean {
  try {
    cursor.skip(10 + 20 + 46);
    if (nameLength > 0) {
      cursor.skip(cursor.u8());
      if ((cursor.offset() & 1) !== 0) {
        cursor.skip(1);
      }
    }
    const counted = () => cursor.skip(cursor.u16());
    counted(); // macro
    counted(); // linked cell
    counted(); // source range
    cursor.skip(8); // entries, selection, list flags, edit object
    return (cursor.u16() & 0x03) === 2;
  } catch (error) {
    if (error instanceof XlsParseError) {
      return false;
    }
    throw error;
  }
}

/** Skip a nested substream — an embedded chart — through its `EOF`, nested ones included. */
function skipSubstream(records: Iterator<BiffRecord>, where: string): void {
  let depth = 1;
  for (let next = records.next(); next.done !== true; next = records.next()) {
    if (next.value.id === BiffId.Bof) {
      depth++;
    } else if (next.value.id === BiffId.Eof) {
      depth--;
      if (depth === 0) {
        return;
      }
    }
  }
  throw new XlsParseError(where, "an embedded substream has no EOF record");
}

/** A `Formula` record ([MS-XLS] 2.4.127): the cached value, then the expression. */
function readFormulaCell(
  cursor: BiffCursor,
  at: string,
  context: XlsFormulaContext,
  options: XlsSheetReadOptions,
  sheet: XlsReadSheet,
  sheetName: string,
  address: (row: number, col: number) => string
): XlsReadCell {
  const row = cursor.u16();
  const col = cursor.u16();
  const xf = cursor.u16();
  const result = cursor.bytes(8);
  cursor.u16();
  cursor.u32();
  const length = cursor.u16();
  const rgce = cursor.bytes(length);
  const extra = cursor.bytes(cursor.remaining());

  const cell: XlsReadCell = { row, col, xf, value: null };
  if (result[6] === 0xff && result[7] === 0xff) {
    switch (result[0]) {
      case 0x00:
        // A string, in the `String` record that follows.
        cell.value = "";
        break;
      case 0x01:
        cell.value = result[2] !== 0;
        break;
      case 0x02: {
        const text = errorTextOf(result[2]);
        if (text !== undefined) {
          cell.value = text;
          cell.isError = true;
        }
        break;
      }
      default:
        cell.value = "";
        break;
    }
  } else {
    cell.value = new DataView(result.buffer, result.byteOffset, 8).getFloat64(0, true);
  }

  if (options.formulas === "cached") {
    // The expression of a shared or array follower is its master's, so only one entry per formula is reported.
    if (!(rgce[0] === 0x01 && rgce.length >= 5)) {
      sheet.cachedOnlyFormulas.push(address(row, col));
    } else {
      const masterRow = rgce[1] | (rgce[2] << 8);
      const masterCol = rgce[3] | (rgce[4] << 8);
      if (masterRow === row && masterCol === col) {
        sheet.cachedOnlyFormulas.push(address(row, col));
      }
    }
    return cell;
  }
  try {
    const decoded = decodeCellFormula(rgce, extra, context, at);
    if (decoded.kind === "text") {
      cell.formula = decoded.text;
    } else if (decoded.kind === "exp") {
      cell.master = { row: decoded.row, col: decoded.col };
    } else {
      sheet.lost.push(
        `${sheetName}!${address(row, col)}: cell of a what-if data table (its cached value is kept)`
      );
    }
  } catch (error) {
    if (!isUndecodable(error)) {
      throw error;
    }
    sheet.undecodedFormulas.push(address(row, col));
  }
  return cell;
}

/**
 * A `DV` record: flags, the four strings, two `DVParsedFormula`s and the ranges.
 *
 * The formulas are decoded relative to the top-left of the bounding box of all the ranges, which is where Excel
 * measures a validation's relative references from — the same anchor the XLSB reader uses. An explicit list
 * (`fStrLookup`) is a single `PtgStr` whose items are separated by NUL, and becomes the quoted, comma-separated list
 * the model and XLSX use.
 */
function readValidation(
  cursor: BiffCursor,
  context: XlsFormulaContext,
  date1904: boolean,
  at: string
): { ranges: string[]; rule: DataValidationRule } | undefined {
  const flags = cursor.u32();
  const type = validationTypeOf(flags);
  const strings = [0, 1, 2, 3].map(() => {
    const text = readXlUnicodeString(cursor, 2);
    // An empty string is stored as a single NUL ([MS-XLS] 2.4.81).
    return text === "\u0000" ? "" : text;
  });
  const [promptTitle, errorTitle, prompt, error] = strings;
  const readFormula = (): Uint8Array => {
    const length = cursor.u16();
    cursor.u16();
    return cursor.bytes(length);
  };
  const first = readFormula();
  const second = readFormula();
  const count = cursor.u16();
  const ranges: string[] = [];
  let top = Infinity;
  let left = Infinity;
  for (let index = 0; index < count; index++) {
    const firstRow = cursor.u16();
    const lastRow = cursor.u16();
    const firstCol = cursor.u16();
    const lastCol = cursor.u16();
    top = Math.min(top, firstRow);
    left = Math.min(left, firstCol);
    ranges.push(encodeRange({ r: firstRow, c: firstCol }, { r: lastRow, c: lastCol }));
  }
  if (type === undefined || ranges.length === 0) {
    return undefined;
  }
  const formulaContext: XlsFormulaContext = {
    ...context,
    origin: { row: top, col: left },
    role: type === "list" ? "list" : "validation"
  };
  let texts: string[];
  try {
    texts = (validationTakesTwo(flags) ? [first, second] : [first])
      .filter(rgce => rgce.length > 0)
      .map(rgce => decodeFormula(rgce, new Uint8Array(0), formulaContext, `${at} formula`));
  } catch (cause) {
    if (isUndecodable(cause)) {
      return undefined;
    }
    throw cause;
  }
  if (type === "list" && (flags & 0x80) !== 0 && texts[0] !== undefined) {
    texts[0] = texts[0].replaceAll("\u0000", ",");
  }
  // An empty string is stored as a single NUL, read above as "" — the record's way of leaving a text out.
  const text = (value: string | undefined) => (value === "" ? undefined : value);
  const rule = validationRuleFromFlags(
    flags,
    {
      errorTitle: text(errorTitle),
      error: text(error),
      promptTitle: text(promptTitle),
      prompt: text(prompt)
    },
    texts,
    date1904
  );
  if (rule === undefined) {
    return undefined;
  }
  return { ranges, rule };
}

/** Trailing NUL terminators, which a hyperlink's strings and paths carry. */
// oxlint-disable-next-line no-control-regex -- the terminator is the character being matched.
const TRAILING_NULS = /\u0000+$/;

/**
 * An `HLink` record ([MS-XLS] 2.4.140) and the `Hyperlink Object` inside it ([MS-OSHARED] 2.3.7.1): a URL, a file
 * path, or a location in this workbook; a tooltip arrives in its own `HLinkTooltip` record and is attached by the
 * caller.
 */
function readHyperlink(cursor: BiffCursor): XlsReadHyperlink | undefined {
  const firstRow = cursor.u16();
  const lastRow = cursor.u16();
  const firstCol = cursor.u16();
  const lastCol = cursor.u16();
  cursor.skip(16);
  const link = readHyperlinkObject(cursor);
  if (link === undefined) {
    return undefined;
  }
  return { ref: encodeRange({ r: firstRow, c: firstCol }, { r: lastRow, c: lastCol }), ...link };
}
