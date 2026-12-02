/**
 * A worksheet substream ([MS-XLS] 2.1.7.20.5): its cells, formulas, rows, columns, merges, views, validations, notes,
 * hyperlinks, conditional formatting, autofilter, headers and pictures, read into plain records the workbook reader
 * applies through the model's own setters.
 *
 * Everything the model cannot hold is named in `lost` rather than skipped: an embedded chart (a nested `BOF`), a
 * drawing object other than a note, a picture or a filter's drop-down, an autofilter's column criteria, a data table.
 */

import { StyledBlankRuns, type StyledBlankRange } from "@excel/core/styled-blanks";
import { ExcelLimitExceededError, XlsParseError } from "@excel/errors";
import type { Color, DataValidationRule } from "@excel/types";
import { encodeCell, encodeRange } from "@excel/utils/address";
import { FILE_MONIKER, HyperlinkFlag, URL_MONIKER } from "@excel/xls/biff/hyperlink";
import type { NoteAnchor } from "@excel/xls/biff/note-geometry";
import {
  BiffCursor,
  type BiffRecord,
  type BiffString,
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
  XlsConditionalFormatReader,
  type XlsReadConditionalFormat
} from "@excel/xls/read/conditional-formatting";
import {
  readDrawingObjectAnchors,
  readDrawingPictures,
  type XlsReadPicture
} from "@excel/xls/read/drawing";
import { paletteColor } from "@excel/xls/read/styles";
import { decodeRk } from "@excel/xlsb/binary";
import {
  validationRuleFromFlags,
  validationTakesTwo,
  validationTypeOf
} from "@excel/xlsb/data-validation";
import { errorTextOf } from "@excel/xlsb/error-values";
import { concatUint8Arrays, uint8ArrayEquals } from "@utils/binary";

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
  /** The `Obj` id the note's shape has, to find its anchor once the drawing is read. */
  readonly objectId: number;
}

export interface XlsReadView {
  readonly frozen?: { readonly columns: number; readonly rows: number; readonly topLeft: string };
  readonly split?: { readonly x: number; readonly y: number; readonly topLeft: string };
  readonly activePane?: "bottomRight" | "topRight" | "bottomLeft" | "topLeft";
  readonly showGridLines?: false;
  readonly showRowColHeaders?: false;
  readonly showZeros?: false;
  readonly rightToLeft?: true;
  readonly tabSelected?: true;
  readonly zoomScale?: number;
  /** The active cell of the active pane's `Selection`, when it is not A1. */
  readonly activeCell?: string;
}

/** What one worksheet substream holds. */
export interface XlsReadSheet {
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
  /** The sheet has an autofilter (`AutoFilterInfo`); its range is the sheet's `_FilterDatabase` name. */
  autoFilter?: true;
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
  BiffId.CalcCount,
  BiffId.CalcMode,
  BiffId.Precision,
  BiffId.RefMode,
  BiffId.Delta,
  BiffId.Iteration,
  BiffId.Uncalced,
  BiffId.Guts,
  BiffId.GridSet,
  BiffId.PrintRowCol,
  BiffId.Pls,
  BiffId.PhoneticInfo,
  BiffId.Continue,
  BiffId.SheetExt,
  BiffId.PLV,
  BiffId.CalcSaveRecalc,
  BiffId.DVal,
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
  let pictureObjects = 0;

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
      countCell(row);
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
        push({ row, col, xf, value: readXlUnicodeString(cursor, 2) });
        continue;
      }
      case BiffId.RString: {
        const row = cursor.u16();
        const col = cursor.u16();
        const xf = cursor.u16();
        const text = readXlUnicodeString(cursor, 2);
        const count = cursor.remaining() >= 2 ? cursor.u16() : 0;
        const runs: [number, number][] = [];
        for (let index = 0; index < count; index++) {
          runs.push([cursor.u16(), cursor.u16()]);
        }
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
        lastFormula = readFormulaCell(cursor, at, context, options, sheet, sheetName, address);
        push(lastFormula);
        continue;
      }
      case BiffId.String: {
        if (lastFormula !== undefined) {
          lastFormula.value = readXlUnicodeString(cursor, 2);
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
              ...context,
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
          const tinted = (base: Partial<Color>): Partial<Color> =>
            tint === 0 ? base : { ...base, tint: Math.round(tint * 1e6) / 1e6 };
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
        const text = readXlUnicodeString(cursor, 2);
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
          const min = cursor.u16();
          const max = cursor.u16();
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
          pictureObjects++;
        } else if (type === 0x14 && isGeneratedDropDown(cursor)) {
          // The arrow Excel draws for an autofilter column or a list validation: part of that feature, not an object.
          pendingNoteObject = undefined;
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
      case BiffId.DV: {
        const validation = readValidation(cursor, context, options.date1904, at);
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
    if (drawing.length > 0) {
      const joined = concatUint8Arrays(drawing);
      sheet.pictures = readDrawingPictures(joined);
      const anchors = readDrawingObjectAnchors(joined);
      for (const note of sheet.notes) {
        const index = objectIds.indexOf(note.objectId);
        const anchor = index < 0 ? undefined : anchors[index];
        if (anchor !== undefined) {
          note.anchor = anchor;
        }
      }
    }
    if (pictureObjects > sheet.pictures.length) {
      sheet.lost.push(
        `${sheetName}: ${pictureObjects - sheet.pictures.length} picture(s) whose drawing could not be read`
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

/** The limit error the XLSX and XLSB readers throw for the same option. */
function limitError(kind: "row" | "column", allowed: number): ExcelLimitExceededError {
  return new ExcelLimitExceededError(kind, allowed, {
    limit: kind === "row" ? "maxRows" : "maxCols"
  });
}

/**
 * Whether a combo box's `FtLbsData` ([MS-XLS] 2.5.146) names it an autofilter or validation drop-down (`lct` 3 or 6).
 * The cursor stands after `FtCmo`'s object id.
 */
function isGeneratedDropDown(cursor: BiffCursor): boolean {
  cursor.skip(cursor.remaining() >= 14 ? 14 : cursor.remaining());
  while (cursor.remaining() >= 4) {
    const ft = cursor.u16();
    const size = cursor.u16();
    if (ft === 0x13) {
      const formulaSize = cursor.u16();
      cursor.skip(formulaSize);
      if (cursor.remaining() < 6) {
        return false;
      }
      cursor.skip(4);
      const lct = cursor.u16() >>> 8;
      return lct === 3 || lct === 6;
    }
    if (ft === 0x00 || size > cursor.remaining()) {
      return false;
    }
    cursor.skip(size);
  }
  return false;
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
  cursor.u32();
  const flags = cursor.u32();
  const hyperlinkString = (): string => {
    const length = cursor.u32();
    const text = cursor.chars(length, true);
    return text.replace(TRAILING_NULS, "");
  };
  let display: string | undefined;
  if ((flags & HyperlinkFlag.HasDisplayName) !== 0) {
    display = hyperlinkString();
  }
  if ((flags & HyperlinkFlag.HasFrameName) !== 0) {
    hyperlinkString();
  }
  let target: string | undefined;
  if ((flags & HyperlinkFlag.HasMoniker) !== 0) {
    if ((flags & HyperlinkFlag.MonikerSavedAsStr) !== 0) {
      target = hyperlinkString();
    } else {
      const clsid = cursor.bytes(16);
      if (uint8ArrayEquals(clsid, URL_MONIKER)) {
        const size = cursor.u32();
        const bytes = cursor.bytes(size);
        let text = "";
        for (let index = 0; index + 1 < bytes.length; index += 2) {
          const code = bytes[index] | (bytes[index + 1] << 8);
          if (code === 0) {
            break;
          }
          text += String.fromCharCode(code);
        }
        target = text;
      } else if (uint8ArrayEquals(clsid, FILE_MONIKER)) {
        const up = cursor.u16();
        const ansiLength = cursor.u32();
        const ansi = cursor.bytes(ansiLength);
        cursor.skip(24);
        const unicodeSize = cursor.u32();
        let path: string;
        if (unicodeSize > 0) {
          const byteCount = cursor.u32();
          cursor.u16();
          path = cursor.chars(byteCount / 2, true);
        } else {
          path = String.fromCharCode(...ansi).replace(TRAILING_NULS, "");
        }
        // The moniker keeps only the `..` count; the separator follows the rest of the path, so a Windows
        // `..\rel\doc.xls` comes back as written rather than as `../rel\doc.xls`.
        target = `${(path.includes("\\") && !path.includes("/") ? "..\\" : "../").repeat(up)}${path}`;
      } else {
        return undefined;
      }
    }
  }
  let location: string | undefined;
  if ((flags & HyperlinkFlag.HasLocationStr) !== 0) {
    location = hyperlinkString();
  }
  if (target === "") {
    target = undefined;
  }
  if (location === "") {
    location = undefined;
  }
  if (target === undefined && location === undefined) {
    return undefined;
  }
  const ref = encodeRange({ r: firstRow, c: firstCol }, { r: lastRow, c: lastCol });
  return {
    ref,
    ...(target === undefined ? {} : { target }),
    ...(location === undefined ? {} : { location }),
    ...(display === undefined ? {} : { display })
  };
}
