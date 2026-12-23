/**
 * Reading Excel 2003 XML ("XML Spreadsheet 2003", SpreadsheetML — `<?mso-application progid="Excel.Sheet"?>`,
 * namespace `urn:schemas-microsoft-com:office:spreadsheet`) into a workbook.
 *
 * What is read, element by element (namespaces are resolved, so the prefixes a producer chose do not matter):
 *
 * - `o:DocumentProperties` — `Author`, `LastAuthor`, `Created`, `LastSaved`, `Title`, `Subject`, `Keywords`,
 *   `Description`, `Category`, `Manager`, `Company`.
 * - `x:ExcelWorkbook/x:ActiveSheet` — the active tab; window geometry is passed over.
 * - `Styles/Style` — `Font`, `Interior` (with `Pattern` and `PatternColor`), `Alignment`, `Borders/Border`,
 *   `NumberFormat` (named formats such as `Short Date`, `Fixed`, `Percent`, `Currency`, `@`), `Protection`, and
 *   `ss:Parent` chains. The `Default` style is the base every other style starts from.
 * - `Names/NamedRange` — at workbook level and inside a `Worksheet` (sheet scope), `ss:RefersTo` converted from R1C1,
 *   `ss:Hidden`.
 * - `Worksheet` — `ss:Name`; `Table` with `ss:DefaultColumnWidth` / `ss:DefaultRowHeight` (points) and `ss:StyleID`;
 *   `Column` (`ss:Index`, `ss:Span`, `ss:Width` in points, `ss:Hidden`, `ss:StyleID`); `Row` (`ss:Index`, `ss:Span`,
 *   `ss:Height`, `ss:Hidden`, `ss:StyleID`); `Cell` (`ss:Index`, `ss:MergeAcross`, `ss:MergeDown`, `ss:StyleID` —
 *   falling back to the row's, then the column's, then the table's — `ss:Formula` and `ss:ArrayRange` in R1C1,
 *   `ss:HRef`/`ss:HRefScreenTip`); `Data` of type `Number`, `String`, `DateTime`, `Boolean`, `Error`; rich text in
 *   `ss:Data` (`html:B`, `I`, `U`, `S`, `Sup`, `Sub`, `Font` with `html:Face`/`html:Color`/`html:Size`); `Comment`
 *   with `ss:Author`.
 * - `x:WorksheetOptions` — `Visible` (`SheetHidden`, `SheetVeryHidden`), `FreezePanes`/`FrozenNoSplit` with
 *   `SplitHorizontal`/`SplitVertical` and `TopRowBottomPane`/`LeftColumnRightPane` (a split that is not frozen is in
 *   twentieths of a point), `TabColorIndex`, `DoNotDisplayGridlines`, `DisplayRightToLeft`, `Zoom`; `Selected` and
 *   the rest of the window settings are passed over. `PageSetup` (`Layout` orientation, centring and first page
 *   number, `Header`/`Footer` with their margins, `PageMargins`), `FitToPage` and `Print` (`FitWidth`/`FitHeight`,
 *   `Gridlines`, `RowColHeadings`, `BlackAndWhite`, `DraftQuality`, `LeftToRight`, `CommentsLayout`, `PrintErrors`,
 *   and — only with `ValidPrinterInfo`, as Excel reads them — `PaperSizeIndex`, `Scale`, the resolutions and `NumberofCopies`); a
 *   print setting the model cannot hold is listed in `lost`. A sheet's margins default to Excel 2003's
 *   (0.75" sides, 1" top and bottom, 0.5" header and footer), which is what Excel opens such a sheet with.
 * - `x:DataValidation` — `Range` (R1C1, comma-separated), `Type`, `Qualifier`, `Value`, `Min`, `Max`,
 *   `CellRangeList`, `UseBlank`, `InputTitle`/`InputMessage`/`InputHide`, `ErrorTitle`/`ErrorMessage`/
 *   `ErrorStyle`/`ErrorHide`.
 * - `x:AutoFilter` — `x:Range`, converted from R1C1; its criteria are reported lost. A filter with no criteria is
 *   applied as Excel applies it on opening: its rows are shown and its range grows over the rows of values below it.
 * - Column widths are in points; they are counted in the `Default` style's font's digit width (at 96 dpi, the unit of
 *   this library and of Excel for Windows), and that font becomes the workbook's Normal font.
 *
 * Anything else is counted in `unknownElements`. Content that would have changed what the workbook shows or computes
 * — conditional formatting, a pivot table, an autofilter's criteria, sorting — is also listed in `lost`.
 */

import type { DefinedNameModel } from "@excel/core/defined-names";
import { linkFromDestination } from "@excel/core/hyperlink";
import { applyPrintName, type PrintSetup, splitPrintAreaInput } from "@excel/core/print-names";
import {
  finishSheetHoldings,
  holdCells,
  holdNewCell,
  holdRows,
  holdsCell,
  startWorksheetHoldings
} from "@excel/core/read-holdings";
import { attachHyperlink } from "@excel/core/sheet-hyperlinks";
import { getWorksheets, type WorkbookData } from "@excel/core/workbook-core";
import { addWorksheet, createWorkbook, setDefaultFont } from "@excel/core/workbook.browser";
import { mergeRange } from "@excel/core/worksheet";
import {
  mergeCellCount,
  setColumnFormatAsRead,
  setRowFormatAsRead,
  type WorksheetData
} from "@excel/core/worksheet-core";
import { ExcelUnsupportedFeatureError, XlsParseError } from "@excel/errors";
import { getValue, setNote, setStyle, setValue } from "@excel/surface/cell";
import { setHidden as setColumnHidden, setWidth as setColumnWidth } from "@excel/surface/column";
import { add as addValidation } from "@excel/surface/data-validation";
import { setModel as setDefinedNames } from "@excel/surface/defined-names";
import {
  setHeight as setRowHeight,
  isHidden as isRowHidden,
  setHidden as setRowHidden
} from "@excel/surface/row";
import { freeze, setAutoFilter } from "@excel/surface/worksheet";
import type {
  Alignment,
  BorderStyle,
  Borders,
  CellValue,
  DataValidationOperator,
  DataValidationRule,
  FillPatterns,
  Font,
  PageSetupCellComments,
  PageSetupErrors,
  Style,
  WorksheetState
} from "@excel/types";
import { decodeCol, encodeCol } from "@excel/utils/address";
import { numberFormatOfStyle } from "@excel/utils/inherited-format";
import { assignNumFmtId, showsDate } from "@excel/utils/num-fmt-id";
import { MAX_ROW_HEIGHT } from "@excel/utils/row-height";
import { decodeTextWorkbook, xmlDeclaredEncoding } from "@excel/xls/text/charset";
import { parseCssColor } from "@excel/xls/text/html/css";
import { resolveNamedFormat } from "@excel/xls/text/number-formats";
import type {
  TextReadReport,
  TextWorkbookReadDiagnostics,
  TextWorkbookReadInput
} from "@excel/xls/text/read-common";
import {
  checkGrid,
  checkMergedCells,
  ERROR_TEXTS,
  MAX_SHEET_COLS,
  MAX_SHEET_ROWS,
  countUnknown,
  createReport,
  finishReport,
  reportDropped
} from "@excel/xls/text/read-common";
import { r1c1ToA1 } from "@excel/xls/text/spreadsheetml/r1c1";
import { getMaxDigitWidth } from "@utils/text-measure";
import { pixelToCharWidth, pointsToPixel } from "@utils/units";
import { excelToDateIfInRange } from "@utils/utils";
import { parseXml } from "@xml/dom";
import type { XmlElement } from "@xml/types";

const NS = {
  ss: "urn:schemas-microsoft-com:office:spreadsheet",
  x: "urn:schemas-microsoft-com:office:excel",
  o: "urn:schemas-microsoft-com:office:office",
  html: "http://www.w3.org/TR/REC-html40"
} as const;
type NsKey = keyof typeof NS | "";

/** An element with its namespace resolved: `key` is `ss`, `x`, `o`, `html` or `""` for any other. */
interface Node {
  readonly ns: NsKey;
  readonly local: string;
  /** Attributes by `ns:local` with the same keys (`ss:Name`, `x:Family`, `:Name` for an unprefixed one). */
  readonly attrs: ReadonlyMap<string, string>;
  readonly children: readonly (Node | string)[];
}

/** A SpreadsheetML file read into a scratch workbook, not yet applied. */
export interface ParsedSpreadsheetMl {
  /** The workbook the file was read into, for `adoptWorkbookContents` to hand its contents to the caller's. */
  readonly workbook: WorkbookData;
  readonly diagnostics: TextWorkbookReadDiagnostics;
}

/** Read SpreadsheetML bytes into a workbook of its own. */
export function parseSpreadsheetMl(
  bytes: Uint8Array,
  options: TextWorkbookReadInput = {}
): ParsedSpreadsheetMl {
  const report = createReport();
  const decoded = decodeTextWorkbook(bytes, xmlDeclaredEncoding);
  report.encoding = decoded.encoding;
  if (decoded.unknownLabel !== undefined) {
    report.lost.push(
      `encoding ${JSON.stringify(decoded.unknownLabel)} is not supported: read as ${decoded.encoding}`
    );
  }
  if (decoded.malformed) {
    reportDropped(
      report,
      "the file declares UTF-8 but holds bytes that are not UTF-8: each was read as U+FFFD"
    );
  }
  // The declaration names the encoding the bytes were in; the text is already decoded, so it is dropped rather than
  // given to a parser that might act on it.
  const text = decoded.text.replace(/^\s*<\?xml[^>]*\?>/, "");
  let document: ReturnType<typeof parseXml>;
  try {
    document = parseXml(text, { invalidCharHandling: "replace", xmlns: true });
  } catch (error) {
    // Reported as this module's error, as a damaged BIFF8 stream is; the XML parser's error is the cause.
    throw new XlsParseError(
      "SpreadsheetML",
      `not well-formed XML: ${error instanceof Error ? error.message : String(error)}`,
      { cause: error }
    );
  }
  const root = resolve(document.root, new Map());
  if (root.local !== "Workbook") {
    throw new ExcelUnsupportedFeatureError(
      "Read SpreadsheetML",
      `the root element is <${root.local}>, not <Workbook>`
    );
  }
  const scratch = createWorkbook();
  const reader = new Reader(scratch, report, options);
  reader.read(root);
  const diagnostics = finishReport(report, scratch);
  return { workbook: scratch, diagnostics };
}

/** The element with its namespaces resolved: the parser gives the element's URI; attributes are resolved here. */
function resolve(element: XmlElement, scope: ReadonlyMap<string, string>): Node {
  let local = scope;
  for (const [prefix, uri] of Object.entries(element.ns ?? {})) {
    if (local === scope) {
      local = new Map(scope);
    }
    (local as Map<string, string>).set(prefix, uri);
  }
  const ns = nsKey(element.uri);
  const attrs = new Map<string, string>();
  for (const [qname, value] of Object.entries(element.attributes)) {
    if (qname === "xmlns" || qname.startsWith("xmlns:")) {
      continue;
    }
    const colon = qname.indexOf(":");
    // An unprefixed attribute has no namespace; it is read as belonging to its element's.
    const attrNs = colon < 0 ? ns : nsKey(local.get(qname.slice(0, colon)));
    attrs.set(`${attrNs}:${colon < 0 ? qname : qname.slice(colon + 1)}`, value);
  }
  const children: (Node | string)[] = [];
  for (const child of element.children) {
    if (child.type === "element") {
      children.push(resolve(child, local));
    } else if (child.type === "text" || child.type === "cdata") {
      children.push(child.value);
    }
  }
  return { ns, local: element.local ?? element.name, attrs, children };
}

function nsKey(uri: string | undefined): NsKey {
  return (Object.keys(NS) as (keyof typeof NS)[]).find(k => NS[k] === uri) ?? "";
}

function elements(node: Node): Node[] {
  return node.children.filter((child): child is Node => typeof child !== "string");
}

function child(node: Node, local: string): Node | undefined {
  return elements(node).find(element => element.local === local);
}

function textOf(node: Node): string {
  return node.children.map(c => (typeof c === "string" ? c : textOf(c))).join("");
}

function ss(node: Node, name: string): string | undefined {
  return node.attrs.get(`ss:${name}`);
}

function flag(value: string | undefined): boolean {
  return value === "1" || value?.toLowerCase() === "true";
}

function int(value: string | undefined): number | undefined {
  if (value === undefined) {
    return undefined;
  }
  const n = Number.parseInt(value, 10);
  return Number.isNaN(n) ? undefined : n;
}

function num(value: string | undefined): number | undefined {
  if (value === undefined || value.trim() === "") {
    return undefined;
  }
  const n = Number(value);
  return Number.isFinite(n) ? n : undefined;
}

/**
 * Open an autofilter that has no criteria the way Excel does: a filter that filters nothing is applied on opening, so
 * every row of its range below the header row is shown whatever `ss:Hidden` it carries, and the range grows down over
 * the rows directly below it that hold a value in its columns, which are shown too. Returns the range Excel ends with.
 *
 * Verified with Excel 16 for Mac: `<AutoFilter x:Range="R2C1:R4C1">` over hidden rows 1–3 and 5, with values in rows
 * 1–5, opens with rows 3–5 shown, rows 1–2 hidden and the filter on `A2:A5`; with rows 5–6 empty, a hidden row 7
 * stays hidden and the filter stays on `A2:A4`.
 */
function applyEmptyAutoFilter(ws: WorksheetData, ref: string): string {
  const match = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ref);
  if (!match) {
    return ref;
  }
  const left = decodeCol(match[1]!);
  const right = decodeCol(match[3] ?? match[1]!);
  const top = Number(match[2]);
  let bottom = Number(match[4] ?? match[2]);
  const holdsValue = (row: number): boolean => {
    for (let col = left; col <= right; col++) {
      if ((getValue(ws, { row, col: col + 1 }) ?? null) !== null) {
        return true;
      }
    }
    return false;
  };
  while (bottom < MAX_SHEET_ROWS && holdsValue(bottom + 1)) {
    bottom++;
  }
  for (let r = top + 1; r <= bottom; r++) {
    if (isRowHidden(ws, r)) {
      setRowHidden(ws, r, false);
    }
  }
  return `${match[1]}${top}:${match[3] ?? match[1]}${bottom}`;
}

/**
 * Points to the column-width unit: characters of the workbook's default font's maximum digit width. The width is
 * the same distance on the page whatever the font, so the number of characters it holds is the font's — 120 points
 * is 22.86 characters of Arial 10 (a 7-pixel digit) but 17.78 of Arial 12 (9 pixels).
 */
function pointsToWidth(points: number, digitWidth: number): number {
  return Math.min(255, pixelToCharWidth(pointsToPixel(points), digitWidth));
}

const PATTERNS: Readonly<Record<string, FillPatterns>> = {
  Solid: "solid",
  Gray75: "darkGray",
  Gray50: "mediumGray",
  Gray25: "lightGray",
  Gray125: "gray125",
  Gray0625: "gray0625",
  HorzStripe: "darkHorizontal",
  VertStripe: "darkVertical",
  ReverseDiagStripe: "darkDown",
  DiagStripe: "darkUp",
  DiagCross: "darkGrid",
  ThickDiagCross: "darkTrellis",
  ThinHorzStripe: "lightHorizontal",
  ThinVertStripe: "lightVertical",
  ThinReverseDiagStripe: "lightDown",
  ThinDiagStripe: "lightUp",
  ThinHorzCross: "lightGrid",
  ThinDiagCross: "lightTrellis"
};

const HORIZONTAL: Readonly<Record<string, Alignment["horizontal"]>> = {
  Automatic: "general",
  General: "general",
  Left: "left",
  Center: "center",
  Right: "right",
  Fill: "fill",
  Justify: "justify",
  CenterAcrossSelection: "centerContinuous",
  Distributed: "distributed",
  JustifyDistributed: "distributed"
};

const VERTICAL: Readonly<Record<string, Alignment["vertical"]>> = {
  Top: "top",
  Center: "middle",
  Bottom: "bottom",
  Justify: "justify",
  Distributed: "distributed",
  JustifyDistributed: "distributed"
};

const UNDERLINE: Readonly<Record<string, Font["underline"]>> = {
  // A single underline is `true` in the model, as the XLSX reader gives it.
  Single: true,
  Double: "double",
  SingleAccounting: "singleAccounting",
  DoubleAccounting: "doubleAccounting"
};

const VALIDATION_TYPES: Readonly<Record<string, DataValidationRule["type"]>> = {
  Any: "any",
  Whole: "whole",
  Decimal: "decimal",
  List: "list",
  Date: "date",
  Time: "custom",
  TextLength: "textLength",
  Custom: "custom"
};

const QUALIFIERS: Readonly<Record<string, DataValidationOperator>> = {
  Between: "between",
  NotBetween: "notBetween",
  Equal: "equal",
  NotEqual: "notEqual",
  Greater: "greaterThan",
  Less: "lessThan",
  GreaterOrEqual: "greaterThanOrEqual",
  LessOrEqual: "lessThanOrEqual"
};

/** Excel's built-in defined names (ECMA-376 §18.2.6), which SpreadsheetML writes without their `_xlnm.` prefix. */
const BUILTIN_NAMES: ReadonlySet<string> = new Set([
  "_FilterDatabase",
  "Print_Area",
  "Print_Titles",
  "Criteria",
  "Extract",
  "Consolidate_Area",
  "Database",
  "Sheet_Title"
]);

/** A worksheet element whose content is understood well enough to know that dropping it changes the sheet. */
const LOST_WORKSHEET_ELEMENTS: Readonly<Record<string, string>> = {
  ConditionalFormatting: "conditional formatting",
  PivotTable: "pivot table",
  Sorting: "sort state",
  QueryTable: "query table"
};

const PRINTER_SETTINGS: Readonly<
  Record<string, "paperSize" | "scale" | "horizontalDpi" | "verticalDpi" | "copies">
> = {
  PaperSizeIndex: "paperSize",
  Scale: "scale",
  HorizontalResolution: "horizontalDpi",
  VerticalResolution: "verticalDpi",
  NumberofCopies: "copies"
};

const COMMENTS_LAYOUTS: Readonly<Record<string, PageSetupCellComments>> = {
  SheetEnd: "atEnd",
  InPlace: "asDisplayed"
};

const PRINT_ERRORS: Readonly<Record<string, PageSetupErrors>> = {
  Displayed: "displayed",
  Blank: "blank",
  Dash: "dash",
  NA: "NA"
};

/**
 * The margins Excel gives a SpreadsheetML sheet that states none — Excel 2003's, not the XLSX defaults: Excel 16
 * opens every sheet of such a file with left and right 0.75", top and bottom 1", header and footer 0.5".
 */
const SPREADSHEETML_MARGINS = {
  left: 0.75,
  right: 0.75,
  top: 1,
  bottom: 1,
  header: 0.5,
  footer: 0.5
};

/** A read of one workbook: the scratch workbook, its styles and its report. */
class Reader {
  private readonly styles = new Map<string, Node>();
  private readonly resolved = new Map<string, Partial<Style>>();
  private readonly names: DefinedNameModel[] = [];
  /** The default font's maximum digit width in pixels, which column widths are counted in. */
  private digitWidth = getMaxDigitWidth();

  constructor(
    private readonly wb: WorkbookData,
    private readonly report: TextReadReport,
    private readonly options: TextWorkbookReadInput
  ) {}

  read(root: Node): void {
    const sheets = elements(root).filter(e => e.local === "Worksheet");
    let activeTab: number | undefined;
    for (const element of elements(root)) {
      switch (element.local) {
        case "DocumentProperties":
          this.readProperties(element);
          break;
        case "Styles":
          for (const style of elements(element)) {
            const id = ss(style, "ID");
            if (style.local === "Style" && id !== undefined) {
              this.styles.set(id, style);
            }
          }
          break;
        case "ExcelWorkbook":
          activeTab = int(textOrUndefined(child(element, "ActiveSheet")));
          break;
        case "Names":
          break;
        case "Worksheet":
          break;
        case "CustomDocumentProperties":
        case "OfficeDocumentSettings":
          countUnknown(this.report, element.local);
          break;
        default:
          countUnknown(this.report, element.local);
      }
    }
    this.readDefaultFont();
    sheets.forEach((sheet, index) => this.readWorksheet(sheet, index));
    for (const names of elements(root).filter(e => e.local === "Names")) {
      this.readNames(names, undefined);
    }
    sheets.forEach((sheet, index) => {
      for (const names of elements(sheet).filter(e => e.local === "Names")) {
        this.readNames(names, index);
      }
    });
    if (this.names.length > 0) {
      setDefinedNames(this.wb._definedNames, this.names);
    }
    if (activeTab !== undefined && activeTab < sheets.length) {
      this.wb.views = [{ activeTab }];
    }
  }

  private readProperties(element: Node): void {
    for (const property of elements(element)) {
      const value = textOf(property).trim();
      switch (property.local) {
        case "Author":
          this.wb.creator = value;
          break;
        case "LastAuthor":
          this.wb.lastModifiedBy = value;
          break;
        case "Created":
        case "LastSaved":
        case "LastPrinted": {
          const date = new Date(value);
          if (!Number.isNaN(date.getTime())) {
            if (property.local === "Created") {
              this.wb.created = date;
            } else if (property.local === "LastSaved") {
              this.wb.modified = date;
            } else {
              this.wb.lastPrinted = date;
            }
          }
          break;
        }
        case "Title":
          this.wb.title = value;
          break;
        case "Subject":
          this.wb.subject = value;
          break;
        case "Keywords":
          this.wb.keywords = value;
          break;
        case "Description":
          this.wb.description = value;
          break;
        case "Category":
          this.wb.category = value;
          break;
        case "Manager":
          this.wb.manager = value;
          break;
        case "Company":
          this.wb.company = value;
          break;
        case "Version":
        case "Revision":
        case "TotalTime":
          break;
        default:
          countUnknown(this.report, `DocumentProperties/${property.local}`);
      }
    }
  }

  private readNames(names: Node, localSheetId: number | undefined): void {
    for (const range of elements(names)) {
      const name = ss(range, "Name");
      const refersTo = ss(range, "RefersTo");
      if (range.local !== "NamedRange" || name === undefined || refersTo === undefined) {
        countUnknown(this.report, `Names/${range.local}`);
        continue;
      }
      const expression = this.formula(refersTo.replace(/^=/, ""), 1, 1, `name ${name}`);
      const references = splitPrintAreaInput(expression);
      // A print area or print titles is its sheet's page setup, as the XLSX reader gives it, not a name. Excel writes
      // them inside the sheet's `Names`; one at workbook level applies to the sheet its references name.
      if (name === "Print_Area" || name === "Print_Titles") {
        const sheetId = localSheetId ?? this.sheetOf(references);
        const worksheet = sheetId === undefined ? undefined : getWorksheets(this.wb)[sheetId];
        if (worksheet !== undefined) {
          const setup = (worksheet.pageSetup ?? {}) as PrintSetup;
          applyPrintName(
            setup,
            `_xlnm.${name}`,
            name === "Print_Area"
              ? references.map(ref => {
                  const body = ref.slice(ref.lastIndexOf("!") + 1).replaceAll("$", "");
                  return body.includes(":") ? body : `${body}:${body}`;
                })
              : references
          );
          worksheet.pageSetup = setup as never;
          continue;
        }
      }
      const isReference = references.every(ref =>
        /^(?:'(?:[^']|'')+'|[^'!()"]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/.test(ref)
      );
      this.names.push({
        // SpreadsheetML writes Excel's built-in names bare; the model, as an XLSX read gives it, has them `_xlnm.`.
        name: BUILTIN_NAMES.has(name) ? `_xlnm.${name}` : name,
        ...(isReference ? { ranges: references } : { ranges: [], formulaExpression: expression }),
        ...(localSheetId === undefined ? {} : { localSheetId }),
        ...(flag(ss(range, "Hidden")) ? { hidden: true } : {})
      });
    }
  }

  /** The index of the one sheet every reference names, or `undefined`. */
  private sheetOf(references: readonly string[]): number | undefined {
    const names = new Set(
      references.map(ref => {
        const bang = ref.lastIndexOf("!");
        return bang < 0
          ? ""
          : ref
              .slice(0, bang)
              .replace(/^'(.*)'$/, "$1")
              .replaceAll("''", "'");
      })
    );
    if (names.size !== 1 || names.has("")) {
      return undefined;
    }
    const [sheetName] = names;
    const index = getWorksheets(this.wb).findIndex(ws => ws._name === sheetName);
    return index < 0 ? undefined : index;
  }

  /** An R1C1 formula in A1, relative to (`row`, `col`); a reference outside the grid is reported. */
  private formula(
    text: string,
    row: number,
    col: number,
    where: string,
    sheet?: { readonly id: number; readonly name: string }
  ): string {
    return r1c1ToA1(text, row, col, reference =>
      reportDropped(
        this.report,
        `${where}: reference ${reference} is outside the grid, read as #REF!`,
        sheet
      )
    );
  }

  /**
   * The `Default` style's font is the workbook's Normal font, as Excel opens it: it is what an XLSX's first font
   * becomes, and what column widths are measured against.
   */
  private readDefaultFont(): void {
    const font = this.styles.has("Default") ? this.style("Default")?.font : undefined;
    if (font === undefined || (font.name === undefined && font.size === undefined)) {
      return;
    }
    setDefaultFont(this.wb, font);
    this.digitWidth = getMaxDigitWidth({
      ...(font.name === undefined ? {} : { name: font.name }),
      ...(font.size === undefined ? {} : { size: font.size })
    });
  }

  /** A style by id, with its `Parent` chain and the `Default` style beneath it. */
  private style(id: string | undefined): Partial<Style> | undefined {
    if (id === undefined) {
      return undefined;
    }
    const cached = this.resolved.get(id);
    if (cached !== undefined) {
      return cached;
    }
    const chain: Node[] = [];
    const seen = new Set<string>();
    let at: string | undefined = id;
    while (at !== undefined && !seen.has(at)) {
      seen.add(at);
      const node = this.styles.get(at);
      if (node === undefined) {
        if (at === id) {
          this.report.lost.push(`style ${JSON.stringify(id)} is not defined`);
        }
        break;
      }
      chain.unshift(node);
      at = ss(node, "Parent");
    }
    const base = this.styles.get("Default");
    if (base !== undefined && chain[0] !== base) {
      chain.unshift(base);
    }
    const style: Partial<Style> = {};
    for (const node of chain) {
      applyStyleNode(style, node, this.report);
    }
    // Excel states the defaults — every `Alignment` it writes says `Vertical="Bottom"`, its `Default` style has empty
    // `Borders` and `Protection` — which the model, as an XLSX read gives it, holds as nothing at all.
    if (style.alignment?.vertical === "bottom") {
      delete style.alignment.vertical;
    }
    for (const key of ["alignment", "border", "protection"] as const) {
      if (style[key] !== undefined && Object.keys(style[key]).length === 0) {
        delete style[key];
      }
    }
    this.resolved.set(id, style);
    return style;
  }

  private readWorksheet(sheet: Node, index: number): void {
    const name = ss(sheet, "Name") ?? `Sheet${index + 1}`;
    const ws = addWorksheet(this.wb, name);
    ws.pageSetup.margins = { ...SPREADSHEETML_MARGINS };
    const table = child(sheet, "Table");
    if (table !== undefined) {
      this.readTable(ws, table);
    }
    for (const element of elements(sheet)) {
      switch (element.local) {
        case "Table":
        case "Names":
          break;
        case "WorksheetOptions":
          this.readOptions(ws, element);
          break;
        case "DataValidation":
          this.readValidation(ws, element);
          break;
        case "AutoFilter": {
          const range = element.attrs.get("x:Range");
          const criteria = elements(element).length > 0;
          if (range !== undefined) {
            const ref = this.formula(range, 1, 1, `${name}: autofilter`, {
              id: ws.id,
              name
            }).replace(/\$/g, "");
            setAutoFilter(ws, criteria ? ref : applyEmptyAutoFilter(ws, ref));
          }
          if (criteria) {
            reportDropped(this.report, `${name}: autofilter criteria`, { id: ws.id, name });
          }
          break;
        }
        default: {
          const lost = LOST_WORKSHEET_ELEMENTS[element.local];
          if (lost !== undefined) {
            reportDropped(this.report, `${name}: ${lost}`, { id: ws.id, name });
          }
          countUnknown(this.report, element.local);
        }
      }
    }
    if (flag(ss(sheet, "Protected"))) {
      reportDropped(this.report, `${name}: sheet protection`, { id: ws.id, name });
    }
  }

  private readTable(ws: WorksheetData, table: Node): void {
    const sheetName = ws._name;
    const defaultWidth = num(ss(table, "DefaultColumnWidth"));
    if (defaultWidth !== undefined) {
      ws.properties.defaultColWidth = pointsToWidth(defaultWidth, this.digitWidth);
    }
    const defaultHeight = num(ss(table, "DefaultRowHeight"));
    if (defaultHeight !== undefined) {
      ws.properties.defaultRowHeight = defaultHeight;
    }
    const tableStyle = ss(table, "StyleID");
    const columnStyles = new Map<number, string>();
    /** For each column, the last row a `MergeDown` above covers it to (0: none). */
    const mergedTo = new Int32Array(MAX_SHEET_COLS + 1);
    /** The cells this sheet's merges have made so far, held to `MAX_MERGED_CELLS`. */
    let mergedCells = 0;
    const holdings = startWorksheetHoldings(ws as WorksheetData, this.options);
    let col = 0;
    let row = 0;
    let columnNumber = 0;
    let rowNumber = 0;
    for (const element of elements(table)) {
      if (element.local === "Column") {
        columnNumber++;
        const at = `${sheetName}: Table/Column[${columnNumber}]`;
        col = position(element, "Index", col, MAX_SHEET_COLS, at);
        const span = extent(element, "Span", col, MAX_SHEET_COLS, at);
        checkGrid(1, col + span);
        const width = num(ss(element, "Width"));
        const hidden = flag(ss(element, "Hidden"));
        const styleId = ss(element, "StyleID");
        const style = styleId === undefined ? undefined : (this.style(styleId) ?? {});
        if (width !== undefined || hidden || styleId !== undefined) {
          for (let c = col; c <= col + span; c++) {
            if (width !== undefined) {
              setColumnWidth(ws, c, pointsToWidth(width, this.digitWidth));
            }
            if (hidden) {
              setColumnHidden(ws, c, true);
            }
            if (styleId !== undefined) {
              columnStyles.set(c, styleId);
              setColumnFormatAsRead(ws as WorksheetData, c, style!);
            }
          }
        }
        col += span;
      } else if (element.local === "Row") {
        rowNumber++;
        const rowAt = `${sheetName}: Table/Row[${rowNumber}]`;
        row = position(element, "Index", row, MAX_SHEET_ROWS, rowAt);
        const span = extent(element, "Span", row, MAX_SHEET_ROWS, rowAt);
        checkGrid(row + span, 1);
        const height = num(ss(element, "Height"));
        const hidden = flag(ss(element, "Hidden"));
        const rowStyle = ss(element, "StyleID");
        const style = rowStyle === undefined ? undefined : (this.style(rowStyle) ?? {});
        if (height !== undefined || hidden || rowStyle !== undefined) {
          holdRows(holdings, row, row + span);
          for (let r = row; r <= row + span; r++) {
            if (height !== undefined) {
              setRowHeight(ws, r, Math.min(MAX_ROW_HEIGHT, height));
            }
            if (hidden) {
              setRowHidden(ws, r, true);
            }
            if (rowStyle !== undefined) {
              setRowFormatAsRead(ws as WorksheetData, r, style!);
            }
          }
        }
        let c = 0;
        let cellNumber = 0;
        for (const cell of elements(element)) {
          if (cell.local !== "Cell") {
            countUnknown(this.report, `Row/${cell.local}`);
            continue;
          }
          cellNumber++;
          const at = `${rowAt}/Cell[${cellNumber}] (row ${row})`;
          c = position(cell, "Index", c, MAX_SHEET_COLS, at);
          const across = extent(cell, "MergeAcross", c, MAX_SHEET_COLS, at);
          const down = extent(cell, "MergeDown", row, MAX_SHEET_ROWS, at);
          checkGrid(row + down, c + across);
          // A cell where a merge above still covers the column is a file Excel refuses to open.
          for (let k = c; k <= c + across; k++) {
            if (mergedTo[k]! >= row) {
              throw new XlsParseError(
                at,
                `the cell at ${encodeCol(k - 1)}${row} lies inside a range merged down from a row above`
              );
            }
          }
          if (down > 0) {
            mergedTo.fill(row + down, c, c + across + 1);
          }
          const styleId = ss(cell, "StyleID") ?? rowStyle ?? columnStyles.get(c) ?? tableStyle;
          const had = holdsCell(ws, row, c);
          this.readCell(ws, sheetName, cell, row, c, styleId);
          if (!had && holdsCell(ws, row, c)) {
            holdNewCell(holdings, row);
          }
          if (across > 0 || down > 0) {
            holdCells(holdings, row, c, row + down, c + across);
            // Merged as it is read, before the rows below it are: a row format read later applies over the merge's
            // cells, as it always has. So each merge is counted as it is made, not all of them first as a page's are.
            const range = { top: row, left: c, bottom: row + down, right: c + across };
            mergedCells += mergeCellCount(ws as WorksheetData, range);
            checkMergedCells(mergedCells);
            mergeRange(ws as WorksheetData, range);
          }
          c += across;
        }
        row += span;
      } else {
        countUnknown(this.report, `Table/${element.local}`);
      }
    }
    finishSheetHoldings(holdings);
  }

  private readCell(
    ws: WorksheetData,
    sheetName: string,
    cell: Node,
    row: number,
    col: number,
    styleId: string | undefined
  ): void {
    const where = `${sheetName}!${encodeCol(col - 1)}${row}`;
    let value: CellValue = null;
    const data = elements(cell).find(e => e.local === "Data");
    const style = this.style(styleId);
    if (data !== undefined) {
      value = this.readData(data, where);
      // A `Number` its style shows as a date or a time is a `Date`, as every other reader gives it — Excel writes a
      // date as `DateTime`, but another producer may write the serial, and the cell is the same cell.
      const { code, builtInId } = numberFormatOfStyle(style);
      if (typeof value === "number" && showsDate(code, builtInId)) {
        value = excelToDateIfInRange(value);
      }
    }
    const formula = ss(cell, "Formula");
    const arrayRange = ss(cell, "ArrayRange");
    if (formula !== undefined && formula.trim() !== "") {
      const sheet = { id: ws.id, name: sheetName };
      const expression = this.formula(formula.trim().replace(/^=/, ""), row, col, where, sheet);
      const result =
        value === null ||
        (typeof value === "object" && !(value instanceof Date) && !("error" in value))
          ? undefined
          : (value as number);
      if (arrayRange !== undefined) {
        const ref = this.formula(arrayRange, row, col, where, sheet);
        value = {
          formula: expression,
          shareType: "array",
          ref: ref.includes(":") ? ref : `${ref}:${ref}`,
          ...(result === undefined ? {} : { result })
        };
      } else {
        value = result === undefined ? { formula: expression } : { formula: expression, result };
      }
    }
    const href = ss(cell, "HRef");
    const linked = href !== undefined && href.trim() !== "";
    // A linked cell with no data shows its destination, as Excel shows it.
    if (linked && value === null) {
      value = href;
    }
    if (value !== null) {
      setValue(ws, { row, col }, value);
    }
    if (style !== undefined && Object.keys(style).length > 0) {
      setStyle(ws, { row, col }, style);
    }
    if (linked) {
      // Beside the value, whatever it is — see `core/hyperlink.ts`; text carries it as `{ text, hyperlink }`.
      const tip = ss(cell, "HRefScreenTip");
      attachHyperlink(ws, {
        ref: `${encodeCol(col - 1)}${row}`,
        ...linkFromDestination(href),
        ...(tip === undefined || tip === "" ? {} : { tooltip: tip })
      });
    }
    for (const element of elements(cell)) {
      if (element.local === "Comment") {
        const author = ss(element, "Author");
        const text = textOf(element).trim();
        setNote(ws, { row, col }, text, author === undefined ? undefined : { author });
      } else if (
        element.local !== "Data" &&
        element.local !== "NamedCell" &&
        element.local !== "PhoneticText"
      ) {
        countUnknown(this.report, `Cell/${element.local}`);
      }
    }
  }

  private readData(data: Node, where: string): CellValue {
    const type = ss(data, "Type");
    const text = textOf(data);
    switch (type) {
      case "Number": {
        const n = num(text);
        if (n === undefined) {
          this.report.lost.push(`${where}: number ${JSON.stringify(text)} is not a number`);
          return text;
        }
        return n;
      }
      case "DateTime": {
        const match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?/.exec(
          text.trim()
        );
        if (!match) {
          this.report.lost.push(`${where}: date ${JSON.stringify(text)} is not a date`);
          return text;
        }
        const ms = match[7] === undefined ? 0 : Math.round(Number(`0.${match[7]}`) * 1000);
        return new Date(
          Date.UTC(
            +match[1]!,
            +match[2]! - 1,
            +match[3]!,
            +(match[4] ?? 0),
            +(match[5] ?? 0),
            +(match[6] ?? 0),
            ms
          )
        );
      }
      case "Boolean":
        return flag(text.trim());
      case "Error": {
        const code = text.trim().toUpperCase();
        if (ERROR_TEXTS.has(code)) {
          return { error: code as "#N/A" };
        }
        this.report.lost.push(`${where}: error ${JSON.stringify(text)} is not an error value`);
        return text;
      }
      default: {
        if (type !== "String" && type !== undefined) {
          this.report.lost.push(`${where}: data type ${JSON.stringify(type)} read as text`);
        }
        const runs = richRuns(data, {});
        const fonts = runs.map(run => JSON.stringify(run.font));
        if (runs.length > 1 && fonts.some(font => font !== fonts[0])) {
          return {
            richText: runs.map(run =>
              Object.keys(run.font).length > 0
                ? { text: run.text, font: run.font }
                : { text: run.text }
            )
          };
        }
        return text;
      }
    }
  }

  private readOptions(ws: WorksheetData, options: Node): void {
    let frozen = false;
    let splitH: number | undefined;
    let splitV: number | undefined;
    let topRow: number | undefined;
    let leftCol: number | undefined;
    for (const element of elements(options)) {
      const value = textOf(element).trim();
      switch (element.local) {
        case "Visible": {
          const states: Record<string, WorksheetState> = {
            SheetHidden: "hidden",
            SheetVeryHidden: "veryHidden",
            SheetVisible: "visible"
          };
          ws.state = states[value] ?? "visible";
          break;
        }
        case "FreezePanes":
        case "FrozenNoSplit":
          frozen = true;
          break;
        case "SplitHorizontal":
          splitH = num(value);
          break;
        case "SplitVertical":
          splitV = num(value);
          break;
        case "TopRowBottomPane":
          topRow = int(value);
          break;
        case "LeftColumnRightPane":
          leftCol = int(value);
          break;
        case "TabColorIndex": {
          const index = int(value);
          if (index !== undefined) {
            ws.properties.tabColor = { indexed: index };
          }
          break;
        }
        case "DoNotDisplayGridlines":
          this.view(ws).showGridLines = false;
          break;
        case "DisplayRightToLeft":
          this.view(ws).rightToLeft = true;
          break;
        case "Zoom": {
          const zoom = int(value);
          if (zoom !== undefined && zoom >= 10 && zoom <= 400) {
            this.view(ws).zoomScale = zoom;
          }
          break;
        }
        case "PageSetup":
          this.readPageSetup(ws, element);
          break;
        case "Print":
          this.readPrint(ws, element);
          break;
        case "FitToPage":
          ws.pageSetup.fitToPage = true;
          break;
        case "Selected":
        case "Panes":
        case "ActivePane":
        case "ProtectObjects":
        case "ProtectScenarios":
        case "PageLayoutZoom":
        case "Unsynced":
        case "DisplayPageBreak":
        case "AllowSort":
        case "AllowFilter":
          break;
        default:
          countUnknown(this.report, `WorksheetOptions/${element.local}`);
      }
    }
    if (frozen && (splitH !== undefined || splitV !== undefined)) {
      const view = ws.views[0] ?? {};
      freeze(ws, { rows: splitH ?? 0, columns: splitV ?? 0 });
      if (ws.views[0] !== undefined) {
        Object.assign(ws.views[0], { ...view, ...ws.views[0] });
      }
    } else if (splitH !== undefined || splitV !== undefined) {
      // A split that is not frozen is positioned in twentieths of a point, which is the unit `xSplit`/`ySplit` take.
      Object.assign(this.view(ws), {
        state: "split",
        ...(splitV === undefined ? {} : { xSplit: splitV }),
        ...(splitH === undefined ? {} : { ySplit: splitH }),
        topLeftCell: `${encodeCol(leftCol ?? 0)}${(topRow ?? 0) + 1}`
      });
    }
  }

  /** `PageSetup`: `Layout` (orientation, centring, first page number), `Header`/`Footer` and `PageMargins`. */
  private readPageSetup(ws: WorksheetData, pageSetup: Node): void {
    const setup = ws.pageSetup;
    for (const element of elements(pageSetup)) {
      const attr = (name: string): string | undefined => element.attrs.get(`x:${name}`);
      switch (element.local) {
        case "Layout": {
          const orientation = attr("Orientation")?.toLowerCase();
          if (orientation === "landscape" || orientation === "portrait") {
            setup.orientation = orientation;
          }
          if (flag(attr("CenterHorizontal"))) {
            setup.horizontalCentered = true;
          }
          if (flag(attr("CenterVertical"))) {
            setup.verticalCentered = true;
          }
          const first = int(attr("StartPageNumber"));
          if (first !== undefined) {
            setup.firstPageNumber = first;
            setup.useFirstPageNumber = true;
          }
          break;
        }
        case "Header":
        case "Footer": {
          const header = element.local === "Header";
          const margin = num(attr("Margin"));
          if (margin !== undefined) {
            setup.margins[header ? "header" : "footer"] = margin;
          }
          const data = attr("Data");
          if (data !== undefined && data !== "") {
            ws.headerFooter[header ? "oddHeader" : "oddFooter"] = data;
          }
          break;
        }
        case "PageMargins":
          for (const side of ["Top", "Bottom", "Left", "Right"] as const) {
            const margin = num(attr(side));
            if (margin !== undefined) {
              setup.margins[side.toLowerCase() as "top"] = margin;
            }
          }
          break;
        default:
          this.report.lost.push(`${ws._name}: page setup ${element.local}`);
          countUnknown(this.report, `PageSetup/${element.local}`);
      }
    }
  }

  /**
   * `Print`. The printer's own settings — paper size, scale, resolution — count only with `ValidPrinterInfo`, as
   * Excel reads them: Excel 16 opens a `Print` without it with none of them, whatever they say.
   */
  private readPrint(ws: WorksheetData, print: Node): void {
    const setup = ws.pageSetup;
    const valid = child(print, "ValidPrinterInfo") !== undefined;
    for (const element of elements(print)) {
      const value = textOf(element).trim();
      switch (element.local) {
        case "ValidPrinterInfo":
          break;
        case "FitWidth":
        case "FitHeight": {
          const pages = int(value);
          if (pages !== undefined && pages >= 0) {
            setup[element.local === "FitWidth" ? "fitToWidth" : "fitToHeight"] = pages;
          }
          break;
        }
        case "PaperSizeIndex":
        case "Scale":
        case "HorizontalResolution":
        case "VerticalResolution":
        case "NumberofCopies": {
          const n = int(value);
          if (valid && n !== undefined && n > 0) {
            const key = PRINTER_SETTINGS[element.local]!;
            setup[key] = n;
          }
          break;
        }
        case "Gridlines":
          setup.showGridLines = true;
          break;
        case "RowColHeadings":
          setup.showRowColHeaders = true;
          break;
        case "BlackAndWhite":
          setup.blackAndWhite = true;
          break;
        case "DraftQuality":
          setup.draft = true;
          break;
        case "LeftToRight":
          setup.pageOrder = "overThenDown";
          break;
        case "CommentsLayout": {
          const layout = COMMENTS_LAYOUTS[value];
          if (layout === undefined) {
            this.report.lost.push(`${ws._name}: print comments layout ${JSON.stringify(value)}`);
          } else {
            setup.cellComments = layout;
          }
          break;
        }
        case "PrintErrors": {
          const errors = PRINT_ERRORS[value];
          if (errors === undefined) {
            this.report.lost.push(`${ws._name}: print errors ${JSON.stringify(value)}`);
          } else {
            setup.errors = errors;
          }
          break;
        }
        default:
          // Reported but not remembered as dropped — a printer preference, not workbook content, is not worth
          // refusing every later write over.
          this.report.lost.push(`${ws._name}: print setting ${element.local}`);
          countUnknown(this.report, `Print/${element.local}`);
      }
    }
  }

  private view(ws: WorksheetData): WorksheetData["views"][number] {
    if (ws.views.length === 0) {
      ws.views.push({ state: "normal" } as WorksheetData["views"][number]);
    }
    return ws.views[0]!;
  }

  private readValidation(ws: WorksheetData, element: Node): void {
    const get = (local: string): string | undefined => {
      const node = child(element, local);
      return node === undefined ? undefined : textOf(node);
    };
    const range = get("Range");
    if (range === undefined) {
      this.report.lost.push(`${ws._name}: data validation with no range`);
      return;
    }
    const refs = range
      .split(",")
      .map(ref =>
        this.formula(ref.trim(), 1, 1, `${ws._name}: data validation`, {
          id: ws.id,
          name: ws._name
        }).replace(/\$/g, "")
      )
      .filter(Boolean);
    const anchor = /^([A-Z]+)(\d+)/.exec(refs[0] ?? "");
    const anchorRow = anchor ? Number(anchor[2]) : 1;
    const anchorCol = anchor ? decodeCol(anchor[1]!) + 1 : 1;
    const formulaAt = (text: string | undefined): string | number | undefined => {
      if (text === undefined) {
        return undefined;
      }
      const trimmed = text.trim();
      const n = num(trimmed);
      if (n !== undefined) {
        return n;
      }
      return this.formula(
        trimmed.replace(/^=/, ""),
        anchorRow,
        anchorCol,
        `${ws._name}: data validation`,
        { id: ws.id, name: ws._name }
      );
    };
    const typeName = get("Type") ?? (get("CellRangeList") === undefined ? "Any" : "List");
    const type = VALIDATION_TYPES[typeName.trim()];
    if (type === undefined) {
      reportDropped(
        this.report,
        `${ws._name}!${refs.join(",")}: data validation type ${JSON.stringify(typeName)}`,
        { id: ws.id, name: ws._name }
      );
      return;
    }
    if (typeName.trim() === "Time") {
      this.report.lost.push(`${ws._name}!${refs.join(",")}: time data validation read as custom`);
    }
    const base = {
      ...(flag(get("UseBlank") ?? "1") || get("UseBlank") === undefined
        ? { allowBlank: true }
        : {}),
      ...(get("InputTitle") === undefined ? {} : { promptTitle: get("InputTitle")! }),
      ...(get("InputMessage") === undefined ? {} : { prompt: get("InputMessage")! }),
      showInputMessage: child(element, "InputHide") === undefined,
      ...(get("ErrorTitle") === undefined ? {} : { errorTitle: get("ErrorTitle")! }),
      ...(get("ErrorMessage") === undefined ? {} : { error: get("ErrorMessage")! }),
      ...(get("ErrorStyle") === undefined
        ? {}
        : {
            errorStyle:
              get("ErrorStyle") === "Warn"
                ? "warning"
                : get("ErrorStyle") === "Info"
                  ? "information"
                  : "stop"
          }),
      showErrorMessage: child(element, "ErrorHide") === undefined
    };
    let rule: DataValidationRule;
    if (type === "any") {
      rule = { type: "any", ...base };
    } else if (type === "list") {
      // Excel writes `<CellRangeList/>` empty beside a `Value` that holds the list, so an empty one names nothing.
      const rangeList = get("CellRangeList");
      const list = rangeList === undefined || rangeList.trim() === "" ? get("Value") : rangeList;
      const value = list === undefined ? "" : list.trim();
      // A literal list is quoted text; a reference or a name is converted.
      const formula = value.startsWith('"') ? value : String(formulaAt(value) ?? "");
      rule = { type, formulae: [formula], ...base };
    } else {
      const qualifier = get("Qualifier");
      const operator = qualifier === undefined ? undefined : QUALIFIERS[qualifier.trim()];
      const min = formulaAt(get("Min"));
      const max = formulaAt(get("Max"));
      const single = formulaAt(get("Value"));
      const formulae = (min !== undefined || max !== undefined ? [min, max] : [single]).filter(
        (f): f is string | number => f !== undefined
      );
      rule = {
        type,
        formulae,
        ...(operator === undefined
          ? min !== undefined
            ? { operator: "between" as const }
            : {}
          : { operator }),
        ...base
      };
    }
    for (const ref of refs) {
      addValidation(ws, ref, rule);
    }
  }
}

/**
 * A 1-based `ss:Index` (or the next position after `previous`): it must be past `previous` — Excel refuses a file
 * whose rows, columns or cells go backwards or repeat — and inside the grid.
 */
function position(node: Node, name: string, previous: number, max: number, at: string): number {
  const written = ss(node, name);
  if (written === undefined) {
    if (previous + 1 > max) {
      throw new XlsParseError(
        at,
        `past the last ${max === MAX_SHEET_ROWS ? "row" : "column"} (${max})`
      );
    }
    return previous + 1;
  }
  const n = Number(written.trim());
  if (!Number.isInteger(n) || n < 1 || n > max) {
    throw new XlsParseError(at, `ss:${name}="${written}" is not a position from 1 to ${max}`);
  }
  if (n <= previous) {
    throw new XlsParseError(
      at,
      `ss:${name}="${written}" is not after the previous one (${previous})`
    );
  }
  return n;
}

/** A count of further rows or columns (`ss:Span`, `ss:MergeAcross`, `ss:MergeDown`), which must stay in the grid. */
function extent(node: Node, name: string, from: number, max: number, at: string): number {
  const written = ss(node, name);
  if (written === undefined) {
    return 0;
  }
  const n = Number(written.trim());
  if (!Number.isInteger(n) || n < 0 || from + n > max) {
    throw new XlsParseError(
      at,
      `ss:${name}="${written}" does not stay within the grid (${max}) from ${from}`
    );
  }
  return n;
}

function textOrUndefined(node: Node | undefined): string | undefined {
  return node === undefined ? undefined : textOf(node).trim();
}

interface RichRun {
  readonly text: string;
  readonly font: Partial<Font>;
}

function richRuns(node: Node, font: Partial<Font>): RichRun[] {
  const runs: RichRun[] = [];
  for (const c of node.children) {
    if (typeof c === "string") {
      if (c.length > 0) {
        runs.push({ text: c, font });
      }
      continue;
    }
    const next: Partial<Font> = { ...font };
    switch (c.local) {
      case "B":
        next.bold = true;
        break;
      case "I":
        next.italic = true;
        break;
      case "U":
        next.underline = true;
        break;
      case "S":
        next.strike = true;
        break;
      case "Sup":
        next.vertAlign = "superscript";
        break;
      case "Sub":
        next.vertAlign = "subscript";
        break;
      case "Font": {
        const face = c.attrs.get("html:Face");
        const color = parseCssColor(c.attrs.get("html:Color"));
        const size = num(c.attrs.get("html:Size"));
        if (face !== undefined) {
          next.name = face;
        }
        if (color !== undefined) {
          next.color = { argb: color };
        }
        if (size !== undefined) {
          next.size = size;
        }
        break;
      }
    }
    runs.push(...richRuns(c, next));
  }
  return runs;
}

function applyStyleNode(style: Partial<Style>, node: Node, report: TextReadReport): void {
  for (const facet of elements(node)) {
    switch (facet.local) {
      case "Font": {
        const font: Partial<Font> = { ...style.font };
        const name = ss(facet, "FontName");
        if (name !== undefined) {
          font.name = name;
        }
        const size = num(ss(facet, "Size"));
        if (size !== undefined) {
          font.size = size;
        }
        const color = parseCssColor(ss(facet, "Color"));
        if (color !== undefined) {
          font.color = { argb: color };
        }
        if (ss(facet, "Bold") !== undefined) {
          font.bold = flag(ss(facet, "Bold"));
        }
        if (ss(facet, "Italic") !== undefined) {
          font.italic = flag(ss(facet, "Italic"));
        }
        if (ss(facet, "StrikeThrough") !== undefined) {
          font.strike = flag(ss(facet, "StrikeThrough"));
        }
        if (ss(facet, "Outline") !== undefined) {
          font.outline = flag(ss(facet, "Outline"));
        }
        if (ss(facet, "Shadow") !== undefined) {
          font.shadow = flag(ss(facet, "Shadow"));
        }
        const underline = ss(facet, "Underline");
        if (underline !== undefined) {
          font.underline = UNDERLINE[underline] ?? "none";
        }
        const vertical = ss(facet, "VerticalAlign");
        if (vertical === "Superscript" || vertical === "Subscript") {
          font.vertAlign = vertical === "Superscript" ? "superscript" : "subscript";
        }
        const family = facet.attrs.get("x:Family");
        const families: Record<string, number> = {
          Roman: 1,
          Swiss: 2,
          Modern: 3,
          Script: 4,
          Decorative: 5
        };
        if (family !== undefined && families[family] !== undefined) {
          font.family = families[family];
        }
        const charset = int(facet.attrs.get("x:CharSet"));
        if (charset !== undefined) {
          font.charset = charset;
        }
        style.font = font;
        break;
      }
      case "Interior": {
        const color = parseCssColor(ss(facet, "Color"));
        const patternName = ss(facet, "Pattern") ?? (color === undefined ? undefined : "Solid");
        if (patternName === undefined) {
          break;
        }
        if (patternName === "None") {
          delete style.fill;
          break;
        }
        const pattern = PATTERNS[patternName];
        if (pattern === undefined) {
          countUnknown(report, `Interior/@Pattern=${patternName}`);
          break;
        }
        const patternColor = parseCssColor(ss(facet, "PatternColor"));
        style.fill =
          pattern === "solid"
            ? {
                type: "pattern",
                pattern,
                ...(color === undefined ? {} : { fgColor: { argb: color } })
              }
            : {
                type: "pattern",
                pattern,
                fgColor: { argb: patternColor ?? "FF000000" },
                ...(color === undefined ? {} : { bgColor: { argb: color } })
              };
        break;
      }
      case "Alignment": {
        const alignment: Partial<Alignment> = { ...style.alignment };
        const horizontal = HORIZONTAL[ss(facet, "Horizontal") ?? ""];
        if (horizontal !== undefined) {
          alignment.horizontal = horizontal;
        }
        const vertical = VERTICAL[ss(facet, "Vertical") ?? ""];
        if (vertical !== undefined) {
          alignment.vertical = vertical;
        }
        if (ss(facet, "WrapText") !== undefined) {
          alignment.wrapText = flag(ss(facet, "WrapText"));
        }
        if (ss(facet, "ShrinkToFit") !== undefined) {
          alignment.shrinkToFit = flag(ss(facet, "ShrinkToFit"));
        }
        const indent = int(ss(facet, "Indent"));
        if (indent !== undefined) {
          alignment.indent = indent;
        }
        const rotate = int(ss(facet, "Rotate"));
        if (flag(ss(facet, "VerticalText"))) {
          alignment.textRotation = "vertical";
        } else if (rotate !== undefined && rotate >= -90 && rotate <= 90) {
          alignment.textRotation = rotate >= 0 ? rotate : 90 - rotate;
        }
        const order = ss(facet, "ReadingOrder");
        if (order === "RightToLeft") {
          alignment.readingOrder = "rtl";
        } else if (order === "LeftToRight") {
          alignment.readingOrder = "ltr";
        }
        style.alignment = alignment;
        break;
      }
      case "Borders": {
        const borders: Partial<Borders> = { ...style.border };
        for (const border of elements(facet)) {
          const position = ss(border, "Position");
          const line = borderStyle(ss(border, "LineStyle"), int(ss(border, "Weight")) ?? 0);
          const color = parseCssColor(ss(border, "Color"));
          const value =
            line === undefined
              ? undefined
              : { style: line, ...(color === undefined ? {} : { color: { argb: color } }) };
          const side = { Left: "left", Top: "top", Right: "right", Bottom: "bottom" }[
            position ?? ""
          ] as "left" | "top" | "right" | "bottom" | undefined;
          if (side !== undefined) {
            if (value === undefined) {
              delete borders[side];
            } else {
              borders[side] = value;
            }
          } else if (position === "DiagonalLeft" || position === "DiagonalRight") {
            if (value !== undefined) {
              borders.diagonal = {
                ...borders.diagonal,
                ...value,
                ...(position === "DiagonalLeft" ? { down: true } : { up: true })
              };
            }
          }
        }
        style.border = borders;
        break;
      }
      case "NumberFormat": {
        const format = ss(facet, "Format");
        if (format !== undefined) {
          const resolved = resolveNamedFormat(format);
          // A style's own format replaces the one its parent gave it, whichever form either is in.
          delete style.numFmt;
          delete style.numFmtId;
          if (typeof resolved === "number") {
            assignNumFmtId(style, resolved);
          } else if (resolved !== undefined) {
            style.numFmt = resolved;
          }
        }
        break;
      }
      case "Protection": {
        const locked = ss(facet, "Protected");
        const hidden = facet.attrs.get("x:HideFormula");
        style.protection = {
          ...style.protection,
          ...(locked === undefined ? {} : { locked: flag(locked) }),
          ...(hidden === undefined ? {} : { hidden: flag(hidden) })
        };
        break;
      }
      default:
        countUnknown(report, `Style/${facet.local}`);
    }
  }
}

function borderStyle(line: string | undefined, weight: number): BorderStyle | undefined {
  switch (line) {
    case "Continuous":
      return weight <= 0 ? "hair" : weight === 1 ? "thin" : weight === 2 ? "medium" : "thick";
    case "Dash":
      return weight >= 2 ? "mediumDashed" : "dashed";
    case "Dot":
      return weight <= 0 ? "hair" : "dotted";
    case "DashDot":
      return weight >= 2 ? "mediumDashDot" : "dashDot";
    case "DashDotDot":
      return weight >= 2 ? "mediumDashDotDot" : "dashDotDot";
    case "SlantDashDot":
      return "slantDashDot";
    case "Double":
      return "double";
    default:
      return undefined;
  }
}
