/**
 * Reading an HTML file — what a bank, an ERP or Excel's own "Web Page" export saves as `.xls` — into a workbook, the
 * way Excel opens one: every table on the page laid out on one sheet ({@link layoutPage}), each cell typed and styled.
 *
 * ## How a cell's value is typed
 *
 * Excel's own export says what each cell is, and that is believed first:
 *
 * 1. `x:str` — text: the attribute's value when it has one, else the cell's text.
 * 2. `x:err` — an error value (`#N/A`, `#DIV/0!`, …).
 * 3. `x:bool` — a boolean, from the attribute (`TRUE`/`FALSE`) or else the text.
 * 4. `x:num` — a number: the attribute's value when it is a number (Excel writes the unrounded value there and the
 *    formatted one as text), else the text read through the cell's number format.
 * 5. `x:fmla` — a formula (`=SUM(A1:A3)`), with the value from 1–4 as its cached result.
 *
 * Without those, the cell's number format decides, then the text alone, as Excel reads typed input — in the
 * conventions the file states, never in a guessed locale (`value-typing.ts` has the rules and the reasons):
 *
 * 6. `mso-number-format: "\@"` (or `@`) — text, whatever it looks like.
 * 7. A date or time format — the text read as a date in that format's field order (`d/m/yyyy` reads `03/04/2024` as
 *    3 April), or as ISO `yyyy-mm-dd`; a time format reads `hh:mm[:ss]`. Text that does not read stays text.
 * 8. Any other number format — the text read as a number in the column's decimal convention.
 * 9. No format — `=…` that parses as a formula becomes one (Excel recalculates it; `=FOO(` stays text); a number
 *    with grouping, currency, a sign, parentheses, a trailing minus, a percent or an exponent, with the format Excel
 *    gives it (`#,##0.00`, `"$"#,##0_)…`, `0.00%`, `0.00E+00`); an ISO, `yyyy/mm/dd`, `5-Nov-2026` or day-and-month
 *    date, or a time of day; `TRUE`/`FALSE` in any case. The decimal convention is `.` unless the page's Excel island
 *    (`x:DecimalSeparator`), its `lang`, or the column's own values say `,`. A day-and-month date takes its order from
 *    the page's `lang`, then from the column; a column that cannot be ordered keeps those dates as text, reported in
 *    `lost`. An integer with a leading zero (`007`) or more than fifteen significant digits stays text.
 * 10. Everything else is text. A cell whose text is empty, or only non-breaking spaces, has no value.
 *
 * A cell whose runs differ in font becomes rich text and is not typed. A link (`<a href>`, other than `#…` and
 * `javascript:`) links the cell and leaves its value alone: a text cell reads back as `{ text, hyperlink }`, a formula
 * as a formula with a hyperlink, and a number, date, boolean or error keeps its value with the link held beside it
 * (`Hyperlink.find`).
 *
 * An `x:str` value that starts with `'` is Excel's quote prefix, not part of the text: Excel opens
 * `x:str="'007"` as the text `007` (verified with Excel 16 for Mac).
 *
 * ## Styles
 *
 * From inline and class CSS and presentational attributes (see `style.ts`): `font-weight`, `font-style`,
 * `text-decoration` underline/line-through, `color`, `font-size`, `font-family`, `background(-color)`, `text-align`,
 * `vertical-align`, `border(-side)` (and `<table border>`), `white-space`; a cell with a line break wraps. `width` on
 * `col`/`colgroup`/a one-column cell sets the column width, `height` on a row its height.
 *
 * ## Bounds
 *
 * Every table cell is checked against Excel's grid as it is placed, before its slots are taken, and every placement
 * again once the page is laid out, with the cells its merges cover held to a budget — so a page of huge spans fails at
 * the first span rather than after the grid has been allocated. `maxRows`/`maxCols` count what the sheet holds, as in
 * every reader (`core/read-holdings`): each cell is counted as it is written and each merge before it is made. They are
 * written into a scratch workbook, so a refusal leaves the caller's as it was.
 */

import type { RangeData } from "@excel/core/range";
import {
  finishSheetHoldings,
  holdCells,
  holdNewCell,
  holdRows,
  holdsCell,
  startWorksheetHoldings
} from "@excel/core/read-holdings";
import { attachHyperlink } from "@excel/core/sheet-hyperlinks";
import type { WorkbookData } from "@excel/core/workbook-core";
import { addWorksheet, createWorkbook } from "@excel/core/workbook.browser";
import { mergeRange } from "@excel/core/worksheet";
import { mergeCellCount, type WorksheetData } from "@excel/core/worksheet-core";
import { setStyle, setValue } from "@excel/surface/cell";
import { setWidth as setColumnWidth } from "@excel/surface/column";
import { setHeight as setRowHeight } from "@excel/surface/row";
import type { CellValue, Font, Style } from "@excel/types";
import { encodeCol } from "@excel/utils/address";
import { assignNumFmtId } from "@excel/utils/num-fmt-id";
import { MAX_ROW_HEIGHT } from "@excel/utils/row-height";
import { decodeTextWorkbook, xmlDeclaredEncoding } from "@excel/xls/text/charset";
import { parseStyleSheet } from "@excel/xls/text/html/css";
import type { PlacedContent, Placement } from "@excel/xls/text/html/layout";
import { layoutPage, textOf } from "@excel/xls/text/html/layout";
import { findPart, readMhtml } from "@excel/xls/text/html/mhtml";
import { cellStyleOf, fontOf, numFmtOf } from "@excel/xls/text/html/style";
import { tokenizeHtml } from "@excel/xls/text/html/tokenizer";
import type { HtmlElement } from "@excel/xls/text/html/tree";
import { parseHtml } from "@excel/xls/text/html/tree";
import type {
  DayMonthOrder,
  DecimalConvention,
  PageConventions
} from "@excel/xls/text/html/value-typing";
import {
  dayMonthEvidence,
  dayMonthValue,
  DECIMAL_COMMA,
  DECIMAL_POINT,
  decimalEvidence,
  pageConventions,
  parseDateText,
  parseNumberText
} from "@excel/xls/text/html/value-typing";
import {
  hasDatePart,
  isDateTimeFormat,
  isTextFormat,
  parseFormattedDate,
  type TextFormat
} from "@excel/xls/text/number-formats";
import { asciiView, isMhtml } from "@excel/xls/text/prefix";
import type {
  TextReadReport,
  TextWorkbookReadDiagnostics,
  TextWorkbookReadInput
} from "@excel/xls/text/read-common";
import {
  checkGrid,
  checkMergedCells,
  ERROR_TEXTS,
  createReport,
  finishReport,
  reportDropped
} from "@excel/xls/text/read-common";
import { parse as parseFormula } from "@formula/syntax/parser";
import { tokenize as tokenizeFormula } from "@formula/syntax/tokenizer";
import { decodeCharacterReferences } from "@utils/html-entities";
import { pixelToCharWidth, pointsToPixel } from "@utils/units";
import { excelToDateIfInRange } from "@utils/utils";

/** An HTML file read into a scratch workbook, not yet applied. */
export interface ParsedHtmlWorkbook {
  /** The workbook the file was read into, for `adoptWorkbookContents` to hand its contents to the caller's. */
  readonly workbook: WorkbookData;
  readonly diagnostics: TextWorkbookReadDiagnostics;
}

/** Read HTML bytes into a workbook of its own. An MHTML message is read one sheet per page its frameset names. */
export function parseHtmlWorkbook(
  bytes: Uint8Array,
  options: TextWorkbookReadInput = {}
): ParsedHtmlWorkbook {
  const report = createReport();
  const scratch = createWorkbook();
  const parts = isMhtml(asciiView(bytes.subarray(0, 4096))) ? readMhtml(bytes) : undefined;
  const main = parts?.find(part => /^text\/html\b/i.test(part.contentType));
  if (parts === undefined || main === undefined) {
    readPage(
      scratch,
      options.sheetName ?? "Sheet1",
      decodePage(bytes, report),
      [],
      options,
      report,
      true
    );
    const diagnostics = finishReport(report, scratch);
    return { workbook: scratch, diagnostics };
  }
  const frameset = decodePage(main.body, report);
  // Excel's frameset lists the sheets' pages as `<link id="shLink" href>` and their names in a script array.
  const links = [
    ...frameset.matchAll(/<link\s+id\s*=\s*"?shLink"?\s+href\s*=\s*"?([^"\s>]+)/gi)
  ].map(match => match[1]!);
  const names = new Map(
    [...frameset.matchAll(/c_rgszSh\[(\d+)\]\s*=\s*"((?:[^"\\]|\\.)*)"/g)].map(match => [
      Number(match[1]),
      match[2]!.replace(/\\(.)/g, "$1")
    ])
  );
  const islandNames = islandSheetNames(frameset);
  const pages =
    links.length === 0
      ? [{ name: options.sheetName ?? "Sheet1", part: main }]
      : links.map((href, index) => ({
          name: names.get(index) ?? islandNames[index] ?? `Sheet${index + 1}`,
          part: findPart(parts, main, href)
        }));
  for (const { name, part } of pages) {
    if (part === undefined) {
      reportDropped(report, `${name}: the sheet's page is not in the file`);
      continue;
    }
    const text = part === main ? frameset : decodePage(part.body, report);
    const css = [...text.matchAll(/<link\s[^>]*rel\s*=\s*"?stylesheet"?[^>]*>/gi)].flatMap(
      match => {
        const href = /href\s*=\s*"?([^"\s>]+)/i.exec(match[0])?.[1];
        const sheet = href === undefined ? undefined : findPart(parts, part, href);
        return sheet === undefined ? [] : [decodePage(sheet.body, report)];
      }
    );
    readPage(scratch, name, text, css, options, report, links.length === 0);
  }
  const diagnostics = finishReport(report, scratch);
  return { workbook: scratch, diagnostics };
}

/** The reports a page has already been decoded for. */
const decodedReports = new WeakSet<TextReadReport>();

/** A page's bytes as text, in the charset it declares. The first page decoded names the workbook's encoding. */
function decodePage(bytes: Uint8Array, report: TextReadReport): string {
  const decoded = decodeTextWorkbook(bytes, declaredHtmlCharset);
  if (!decodedReports.has(report)) {
    decodedReports.add(report);
    report.encoding = decoded.encoding;
  }
  if (decoded.unknownLabel !== undefined) {
    report.lost.push(
      `encoding ${JSON.stringify(decoded.unknownLabel)} is not supported: read as ${decoded.encoding}`
    );
  }
  if (decoded.malformed) {
    reportDropped(
      report,
      "the page declares UTF-8 but holds bytes that are not UTF-8: each was read as U+FFFD"
    );
  }
  return decoded.text;
}

/**
 * Lay out one page's tables on a new sheet of `scratch`, named `sheetName` unless the page's Excel island names it
 * (`<x:ExcelWorksheet><x:Name>`), as Excel names it. The page's `<title>` is the workbook's title, not a sheet name:
 * Excel 16 names a sheet with a title and no island after the file.
 */
function readPage(
  scratch: WorkbookData,
  sheetName: string,
  text: string,
  linkedCss: readonly string[],
  options: TextWorkbookReadInput,
  report: TextReadReport,
  namedByIsland: boolean
): void {
  const root = parseHtml(text);
  const styleTexts: string[] = [...linkedCss];
  let title: string | undefined;
  let lang: string | undefined;
  const pending: HtmlElement[] = [root];
  while (pending.length > 0) {
    const element = pending.pop()!;
    if (element.tag === "style") {
      styleTexts.push(textOf(element));
    } else if (element.tag === "title" && title === undefined) {
      title = textOf(element).replace(/\s+/g, " ").trim();
    } else if (element.tag === "html" || element.tag === "body") {
      lang ??= element.attributes.get("lang") || element.attributes.get("xml:lang") || undefined;
    } else if (
      element.tag === "meta" &&
      element.attributes.get("http-equiv")?.trim().toLowerCase() === "content-language"
    ) {
      lang ??= element.attributes.get("content")?.split(",")[0] || undefined;
    }
    for (let i = element.children.length - 1; i >= 0; i--) {
      const child = element.children[i]!;
      if (typeof child !== "string") {
        pending.push(child);
      }
    }
  }
  const region = layoutPage(root, parseStyleSheet(styleTexts));
  for (const placement of region.placements) {
    checkGrid(placement.row + placement.rowSpan, placement.col + placement.colSpan);
  }

  if (title && !scratch.title) {
    scratch.title = title;
  }
  const name = (namedByIsland ? islandSheetNames(text)[0] : undefined) || sheetName;
  const ws = addWorksheet(scratch, name);
  const conventions = pageConventions(
    lang,
    islandValue(text, "DecimalSeparator"),
    islandValue(text, "ThousandsSeparator")
  );
  const columns = columnTypings(region.placements, conventions);
  const holdings = startWorksheetHoldings(ws, options);
  const merges: RangeData[] = [];
  for (const placement of region.placements) {
    const row = placement.row + 1;
    const col = placement.col + 1;
    const where = `${name}!${encodeCol(placement.col)}${row}`;
    if (placement.lost !== undefined) {
      reportDropped(report, `${where}: ${placement.lost}`, { id: ws.id, name });
    }
    const column = columns.get(placement.col)!;
    const had = holdsCell(ws, row, col);
    writeCell(ws, row, col, placement.content, {
      ...column,
      ambiguousDate: () => column.ambiguousRows.push(row)
    });
    if (!had && holdsCell(ws, row, col)) {
      holdNewCell(holdings, row);
    }
    if (placement.rowSpan > 1 || placement.colSpan > 1) {
      const bottom = row + placement.rowSpan - 1;
      const right = col + placement.colSpan - 1;
      holdCells(holdings, row, col, bottom, right);
      merges.push({ top: row, left: col, bottom, right });
    }
  }
  // Every merge's cells are counted before any is built: merge by merge, a page of many merges each within the budget
  // built all it allowed — seconds of work, and the memory — before the one past it was refused. Counted after every
  // cell is written and merged after, which changes nothing: a page has no row or column format, no cell lies inside
  // another's merge, and making one merge's cells changes no other's count, since each makes cells only in its range.
  let mergedCells = 0;
  for (const range of merges) {
    mergedCells += mergeCellCount(ws, range);
    checkMergedCells(mergedCells);
  }
  for (const range of merges) {
    mergeRange(ws, range);
  }
  for (const [col, { ambiguousRows }] of columns) {
    if (ambiguousRows.length > 0) {
      const letter = encodeCol(col);
      const first = ambiguousRows[0]!;
      const last = ambiguousRows[ambiguousRows.length - 1]!;
      const range = first === last ? `${letter}${first}` : `${letter}${first}:${letter}${last}`;
      report.lost.push(`${name}!${range}: dates with ambiguous day/month order kept as text`);
    }
  }
  for (const [row, height] of region.rowHeights) {
    holdRows(holdings, row + 1, row + 1);
    setRowHeight(ws, row + 1, Math.min(MAX_ROW_HEIGHT, height));
  }
  finishSheetHoldings(holdings);
  for (const [col, width] of region.colWidths) {
    setColumnWidth(ws, col + 1, Math.min(255, pixelToCharWidth(pointsToPixel(width), 7)));
  }
}

/**
 * Each column's conventions for its unmarked cells: the page's where it states them, else what the column's own
 * values show — a decimal comma when some read only with one and none only with a decimal point, a day-and-month order
 * when the values that read in only one order all read in the same one.
 */
function columnTypings(
  placements: readonly Placement[],
  conventions: PageConventions
): Map<number, ColumnState> {
  const evidence = new Map<number, { point: number; comma: number; dmy: number; mdy: number }>();
  for (const { col, content } of placements) {
    let seen = evidence.get(col);
    if (seen === undefined) {
      seen = { point: 0, comma: 0, dmy: 0, mdy: 0 };
      evidence.set(col, seen);
    }
    const numFmt = numFmtOf(content.style);
    if (!isUnmarked(content.cell, numFmt) || isDateTimeFormat(numFmt)) {
      continue;
    }
    const trimmed = trimCellText(content.runs.map(run => run.text).join(""));
    if (trimmed === "") {
      continue;
    }
    const decimal = decimalEvidence(trimmed);
    if (decimal !== undefined) {
      seen[decimal]++;
    }
    const date = numFmt === undefined ? parseDateText(trimmed) : undefined;
    if (date?.kind === "dayMonth") {
      const order = dayMonthEvidence(date);
      if (order !== "either") {
        seen[order]++;
      }
    }
  }
  const columns = new Map<number, ColumnState>();
  for (const [col, seen] of evidence) {
    const numbers =
      conventions.numbers ?? (seen.comma > 0 && seen.point === 0 ? DECIMAL_COMMA : DECIMAL_POINT);
    const dateOrder =
      conventions.dateOrder ??
      (seen.dmy > 0 && seen.mdy === 0 ? "dmy" : seen.mdy > 0 && seen.dmy === 0 ? "mdy" : undefined);
    columns.set(col, {
      numbers,
      ...(dateOrder === undefined ? {} : { dateOrder }),
      ambiguousRows: []
    });
  }
  return columns;
}

/** The sheet names a page's Excel island lists (`<x:ExcelWorksheet><x:Name>…`), in order. */
function islandSheetNames(text: string): string[] {
  return [...text.matchAll(/<x:ExcelWorksheet\b[^>]*>\s*<x:Name\b[^>]*>([^<]*)<\/x:Name>/gi)].map(
    match => decodeCharacterReferences(match[1]!, false).trim()
  );
}

/** The text of an Excel island setting (`<x:DecimalSeparator>,</x:DecimalSeparator>`). */
function islandValue(text: string, name: string): string | undefined {
  const match = new RegExp(`<x:${name}\\b[^>]*>([^<]*)</x:${name}>`, "i").exec(text);
  return match === null ? undefined : decodeCharacterReferences(match[1]!, false);
}

/** Start tags that end the part of a page a charset declaration may be in. */
const PAST_HEAD = new Set(["body", "table", "tr", "td", "th", "thead", "tbody", "frameset"]);

/**
 * `<meta charset>`, `<meta http-equiv="Content-Type" content="…; charset=…">`, or an XHTML `<?xml encoding?>`.
 *
 * The prefix is read with the page's own tokenizer, so a `<meta>` inside a comment, a `<script>` or a `<style>` is not
 * one, and the search ends where the head does — at `</head>`, `<body>` or the first table markup — as a declaration
 * after it does not apply to the bytes before it.
 */
export function declaredHtmlCharset(prefix: string): string | undefined {
  const xml = xmlDeclaredEncoding(prefix);
  if (xml !== undefined) {
    return xml;
  }
  let found: string | undefined;
  let done = false;
  tokenizeHtml(prefix, token => {
    if (done) {
      return;
    }
    if (token.type === "end" && token.name === "head") {
      done = true;
    } else if (token.type === "start") {
      if (PAST_HEAD.has(token.name)) {
        done = true;
      } else if (token.name === "meta") {
        const charset = token.attributes.get("charset")?.trim();
        const content = token.attributes.get("content");
        const equiv = token.attributes.get("http-equiv")?.trim().toLowerCase();
        const fromContent =
          equiv === "content-type" && content !== undefined
            ? /\bcharset\s*=\s*["']?\s*([^\s"';]+)/i.exec(content)?.[1]
            : undefined;
        found = charset || fromContent;
        done = found !== undefined;
      }
    }
  });
  return found;
}

function writeCell(
  ws: WorksheetData,
  row: number,
  col: number,
  content: PlacedContent,
  typing: ColumnTyping
): void {
  const style: Partial<Style> = cellStyleOf(content.style, content.tableBorder);
  const numFmt = numFmtOf(content.style);
  const text = content.runs.map(run => run.text).join("");
  const fonts = content.runs.map(run => fontOf(run.style));
  const uniform = fonts.every(font => sameFont(font, fonts[0]!));
  const font = fonts.length === 0 ? fontOf(content.style) : uniform ? fonts[0]! : undefined;
  if (font !== undefined && Object.keys(font).length > 0) {
    style.font = font;
  }
  let value: CellValue;
  let shownFormat = numFmt;
  if (!uniform) {
    value = {
      richText: content.runs.map((run, i) =>
        Object.keys(fonts[i]!).length > 0 ? { text: run.text, font: fonts[i]! } : { text: run.text }
      )
    };
  } else {
    const typed = typeValue(text, content.cell, numFmt, typing);
    value = typed.value;
    shownFormat = typed.numFmt ?? numFmt;
  }
  if (typeof shownFormat === "number") {
    // A built-in with no code of its own is named by its id, as an XLSX read names it — see `num-fmt-id.ts`.
    assignNumFmtId(style, shownFormat);
  } else if (shownFormat !== undefined) {
    style.numFmt = shownFormat;
  }
  if (text.includes("\n")) {
    style.alignment = { ...style.alignment, wrapText: true };
  }
  const hasStyle = Object.keys(style).length > 0;
  const href = content.href !== undefined && text.length > 0 ? content.href : undefined;
  if (value === null && !hasStyle && href === undefined) {
    return;
  }
  if (value !== null) {
    setValue(ws, { row, col }, value);
  }
  if (hasStyle) {
    setStyle(ws, { row, col }, style);
  }
  if (href !== undefined) {
    // Beside the value, whatever it is — see `core/hyperlink.ts`; a text cell carries it as `{ text, hyperlink }`.
    attachHyperlink(ws, { ref: `${encodeCol(col - 1)}${row}`, target: href });
  }
}

function sameFont(a: Partial<Font>, b: Partial<Font>): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

/** How a page's unmarked cells read in one column — see `value-typing.ts`. */
interface ColumnTyping {
  readonly numbers: DecimalConvention;
  readonly dateOrder?: DayMonthOrder;
  /** Called for a day-and-month date kept as text because its column's order is not known. */
  readonly ambiguousDate: () => void;
}

/** A column's typing while its page is read: its conventions and the rows whose dates they could not order. */
type ColumnState = Omit<ColumnTyping, "ambiguousDate"> & { readonly ambiguousRows: number[] };

/** A cell's value, with the number format its text gave it, if any — as {@link TypedText} has it. */
interface TypedCell {
  readonly value: CellValue;
  readonly numFmt?: TextFormat;
}

/**
 * The value of a cell from its text, its `x:` attributes and its number format — the rules in the module header.
 *
 * A number its format shows as a date or a time is a `Date`, as every other reader of this library gives it: a time
 * alone (`h:mm`) included, which this reader kept as the fraction of a day — so `14:30` read here as `0.604…` and as a
 * `Date` from the `.xlsx` Excel saved of the same page.
 */
function typeValue(
  text: string,
  cell: HtmlElement | undefined,
  numFmt: TextFormat | undefined,
  typing: ColumnTyping
): TypedCell {
  const typed = typeCellText(text, cell, numFmt, typing);
  const format = typed.numFmt ?? numFmt;
  if (!isDateTimeFormat(format)) {
    return typed;
  }
  const value = typed.value;
  if (typeof value === "number") {
    return { ...typed, value: excelToDateIfInRange(value) };
  }
  if (
    typeof value === "object" &&
    value !== null &&
    "formula" in value &&
    typeof value.result === "number"
  ) {
    return { ...typed, value: { ...value, result: excelToDateIfInRange(value.result) } };
  }
  return typed;
}

function typeCellText(
  text: string,
  cell: HtmlElement | undefined,
  numFmt: TextFormat | undefined,
  typing: ColumnTyping
): TypedCell {
  const attrs = cell?.attributes;
  const trimmed = trimCellText(text);
  let value: CellValue | undefined;
  const str = attrs?.get("x:str");
  const num = attrs?.get("x:num");
  const bool = attrs?.get("x:bool");
  const err = attrs?.get("x:err");
  if (str !== undefined) {
    // A leading `'` is the quote prefix Excel writes for text that would otherwise read as a number.
    value = str.length > 0 ? str.replace(/^'/, "") : text;
  } else if (err !== undefined) {
    const code = (err || trimmed).toUpperCase();
    value = ERROR_TEXTS.has(code) ? { error: code as "#N/A" } : text;
  } else if (bool !== undefined) {
    const word = (bool || trimmed).toUpperCase();
    value =
      word === "TRUE" || word === "1" ? true : word === "FALSE" || word === "0" ? false : text;
  } else if (num !== undefined) {
    const n = num.length > 0 ? Number(num) : Number.NaN;
    if (Number.isFinite(n) && num.trim() !== "") {
      value = n;
    } else {
      const parsed =
        parseByFormat(trimmed, numFmt, typing) ?? parseNumberText(trimmed, typing.numbers)?.value;
      value = parsed ?? (trimmed === "" ? null : text);
    }
  }
  const formula = attrs?.get("x:fmla");
  if (formula !== undefined && formula.trim().length > 0) {
    const expression = formula.trim().replace(/^=/, "");
    const result =
      value === undefined ? typeUnmarked(trimmed, text, numFmt, typing, false).value : value;
    return {
      value:
        result === null || result === undefined
          ? { formula: expression }
          : { formula: expression, result: result as number }
    };
  }
  if (value !== undefined) {
    return { value };
  }
  return typeUnmarked(trimmed, text, numFmt, typing, true);
}

function trimCellText(text: string): string {
  return text.replace(/^[\s\u00a0]+|[\s\u00a0]+$/g, "");
}

/** Whether a cell is typed from its text alone (no `x:` type, no text format), and so is evidence for its column. */
function isUnmarked(cell: HtmlElement | undefined, numFmt: TextFormat | undefined): boolean {
  const attrs = cell?.attributes;
  return (
    !isTextFormat(numFmt) &&
    !["x:str", "x:num", "x:bool", "x:err", "x:fmla"].some(name => attrs?.has(name))
  );
}

function typeUnmarked(
  trimmed: string,
  text: string,
  numFmt: TextFormat | undefined,
  typing: ColumnTyping,
  formulas: boolean
): TypedCell {
  if (trimmed === "") {
    return { value: null };
  }
  if (isTextFormat(numFmt)) {
    return { value: text };
  }
  // Excel reads `=…` as a formula, as if it had been typed, and recalculates it; text that is not a formula Excel
  // could enter (`=FOO(`) stays text.
  if (formulas && trimmed.length > 1 && trimmed.startsWith("=")) {
    const expression = trimmed.slice(1);
    try {
      parseFormula(tokenizeFormula(expression));
      return { value: { formula: expression } };
    } catch {
      return { value: text };
    }
  }
  const byFormat = parseByFormat(trimmed, numFmt, typing);
  if (byFormat !== undefined) {
    return { value: byFormat };
  }
  if (numFmt === undefined) {
    const number = parseNumberText(trimmed, typing.numbers);
    if (number !== undefined) {
      return number;
    }
    const date = parseDateText(trimmed);
    if (date?.kind === "date") {
      return date.typed;
    }
    if (date?.kind === "dayMonth") {
      const typed = dayMonthValue(date, typing.dateOrder ?? "same");
      if (typed !== undefined) {
        return typed;
      }
      if (typing.dateOrder === undefined) {
        typing.ambiguousDate();
      }
      return { value: text };
    }
    const upper = trimmed.toUpperCase();
    if (upper === "TRUE" || upper === "FALSE") {
      return { value: upper === "TRUE" };
    }
  }
  return { value: text };
}

function parseByFormat(
  text: string,
  numFmt: TextFormat | undefined,
  typing: ColumnTyping
): number | Date | undefined {
  if (numFmt === undefined || isTextFormat(numFmt)) {
    return undefined;
  }
  if (isDateTimeFormat(numFmt)) {
    const parsed = parseFormattedDate(text, numFmt);
    if (parsed instanceof Date && !hasDatePart(numFmt)) {
      return undefined;
    }
    return parsed;
  }
  return parseNumberText(text, typing.numbers)?.value;
}
