/**
 * Laying a parsed page out on a worksheet grid, the way Excel opens an HTML file.
 *
 * **The page flows down column A.** Each table is placed at the next free row, starting in column A; tables that
 * follow each other directly are stacked with no row between them, and text outside tables — a heading, a
 * paragraph, a line ended by `<br>` — takes a row of its own in column A. That is what Excel shows for a page with
 * two tables and a heading between them, and it is why a bank statement whose header block is a few `<p>` elements
 * opens with those lines above the table.
 *
 * **A table's grid** is the HTML table model's: cells fill the first free slot of their row, `colspan` (1–1000) and
 * `rowspan` (0–65534, 0 meaning "to the end of the row group") occupy the slots below and to the right, and a
 * spanned cell becomes a merged range. A `colspan` that would run into a slot a cell above already spans down into
 * is cut short at that slot, which is how a browser draws the overlap, and the cut is reported; a `rowspan` never
 * passes the end of its row group. The read's `maxRows`/`maxCols` and Excel's grid are checked for every cell
 * *before* its slots are taken, so a span that could not fit on a sheet fails at that cell rather than after the
 * grid has been built. Row groups are placed as a browser renders them: the first `thead` first, the
 * first `tfoot` last, everything else in source order. A `caption` takes the row above the table, merged across its
 * width.
 *
 * **A nested table** is expanded into the grid rather than flattened into text — what Excel does, and the only form
 * in which its numbers stay numbers. The cell holding it is given as many rows and columns as its content needs (its
 * own text above, then each nested table); the outer table's other rows and columns grow to match, and the outer
 * cells that share that row or column are merged across the extra space. Nesting deeper than
 * {@link MAX_TABLE_DEPTH} is read as text.
 *
 * **Text in a cell** is collapsed as a browser does: runs of spaces, tabs and newlines become one space, leading and
 * trailing space is dropped, `<br>` is a line break, and a block element (`p`, `div`, `li`, …) starts a new line.
 * `white-space: pre`/`pre-wrap` and `<pre>` keep the text as written; `pre-line` keeps newlines only. A non-breaking
 * space is kept as U+00A0, except that a cell holding nothing else is empty.
 *
 * Images, scripts, styles, forms (other than the selected option of a `select`), `<noscript>`, `<template>`, SVG,
 * MathML and Office's `<xml>` data islands are not content.
 */

import type { StyleSheet } from "@excel/xls/text/html/css";
import { parseCssLength } from "@excel/xls/text/html/css";
import type { ComputedStyle } from "@excel/xls/text/html/style";
import { computeStyle, whiteSpaceOf } from "@excel/xls/text/html/style";
import type { HtmlElement, HtmlNode } from "@excel/xls/text/html/tree";
import { checkGridLimits } from "@excel/xls/text/read-common";

/** How deep nested tables are expanded into the grid. */
const MAX_TABLE_DEPTH = 16;

/** A piece of a cell's text in one style. */
export interface TextRun {
  readonly text: string;
  readonly style: ComputedStyle;
}

/** One sheet cell's worth of content. */
export interface PlacedContent {
  readonly runs: readonly TextRun[];
  /** The style of the element the content belongs to: the cell, the caption, or the paragraph. */
  readonly style: ComputedStyle;
  /** The `td`/`th` it came from, whose `x:` attributes type its value. */
  readonly cell?: HtmlElement;
  readonly href?: string;
  /** Whether the table was drawn with `border` — every cell then has a thin border. */
  readonly tableBorder: boolean;
}

/** Content at a position of a region, 0-based. */
export interface Placement {
  readonly row: number;
  readonly col: number;
  readonly rowSpan: number;
  readonly colSpan: number;
  readonly content: PlacedContent;
  /** What the layout had to change about the cell, for the read's report. */
  readonly lost?: string;
}

/** A laid-out rectangle of the sheet. */
export interface Region {
  rows: number;
  cols: number;
  readonly placements: Placement[];
  /** Row heights in points, by 0-based row. */
  readonly rowHeights: Map<number, number>;
  /** Column widths in points, by 0-based column. */
  readonly colWidths: Map<number, number>;
}

const SKIPPED = new Set([
  "head",
  "script",
  "style",
  "title",
  "noscript",
  "template",
  "img",
  "input",
  "textarea",
  "button",
  "object",
  "embed",
  "iframe",
  "svg",
  "math",
  "xml",
  "map",
  "area",
  "audio",
  "video",
  "canvas",
  "meta",
  "link",
  "base"
]);

const BLOCKS = new Set([
  "address",
  "article",
  "aside",
  "blockquote",
  "center",
  "dd",
  "details",
  "dir",
  "div",
  "dl",
  "dt",
  "fieldset",
  "figcaption",
  "figure",
  "footer",
  "form",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "header",
  "hr",
  "li",
  "main",
  "menu",
  "nav",
  "ol",
  "p",
  "pre",
  "section",
  "summary",
  "ul",
  "body",
  "html",
  "caption",
  "table",
  "tr",
  "td",
  "th"
]);

/** The bounds a page is laid out within: the read's `maxRows`/`maxCols`. */
export interface LayoutLimits {
  readonly maxRows?: number;
  readonly maxCols?: number;
}

/**
 * Lay out the whole page.
 *
 * The walks here recurse once per element level, which the tree bounds (`MAX_TABLE_TREE_DEPTH`).
 *
 * @throws {ExcelLimitExceededError} when a table cell reaches past `limits` or Excel's grid.
 */
export function layoutPage(
  root: HtmlElement,
  sheet: StyleSheet,
  limits: LayoutLimits = {}
): Region {
  const region: Region = {
    rows: 0,
    cols: 0,
    placements: [],
    rowHeights: new Map(),
    colWidths: new Map()
  };
  const flow = new TextBuilder();
  let flowStyle: ComputedStyle = new Map();
  const flushLine = (forced: boolean): void => {
    const runs = flow.take();
    if (runs.length > 0) {
      region.placements.push({
        row: region.rows,
        col: 0,
        rowSpan: 1,
        colSpan: 1,
        content: { runs, style: flowStyle, tableBorder: false }
      });
      region.rows++;
      region.cols = Math.max(region.cols, 1);
    } else if (forced) {
      region.rows++;
    }
  };
  const walk = (element: HtmlElement, style: ComputedStyle): void => {
    for (const child of element.children) {
      if (typeof child === "string") {
        if (flow.isEmpty()) {
          flowStyle = style;
        }
        flow.text(child, style);
        continue;
      }
      if (SKIPPED.has(child.tag)) {
        continue;
      }
      const childStyle = computeStyle(child, style, sheet);
      if (child.tag === "table") {
        flushLine(false);
        const table = layoutTable(child, childStyle, sheet, 1, limits);
        mergeRegion(region, table, region.rows, 0);
        region.rows += table.rows;
        continue;
      }
      if (child.tag === "br") {
        flushLine(true);
        continue;
      }
      if (child.tag === "select") {
        flow.text(selectedOption(child), childStyle);
        continue;
      }
      const block = BLOCKS.has(child.tag);
      if (block) {
        flushLine(false);
      }
      walk(child, childStyle);
      if (block) {
        flushLine(false);
      }
    }
  };
  walk(root, new Map());
  flushLine(false);
  return region;
}

function mergeRegion(target: Region, source: Region, rowOffset: number, colOffset: number): void {
  for (const placement of source.placements) {
    target.placements.push({
      ...placement,
      row: placement.row + rowOffset,
      col: placement.col + colOffset
    });
  }
  for (const [row, height] of source.rowHeights) {
    target.rowHeights.set(row + rowOffset, height);
  }
  for (const [col, width] of source.colWidths) {
    const at = col + colOffset;
    target.colWidths.set(at, Math.max(target.colWidths.get(at) ?? 0, width));
  }
  target.cols = Math.max(target.cols, colOffset + source.cols);
}

interface LogicalCell {
  readonly row: number;
  readonly col: number;
  readonly rowSpan: number;
  readonly colSpan: number;
  /** Why the span is smaller than the cell asked for. */
  readonly lost?: string;
  readonly element: HtmlElement;
  readonly style: ComputedStyle;
  /** The cell's content: one text cell, or a stack of text cells and nested tables. */
  readonly segments: readonly Segment[];
  readonly height: number;
  readonly width: number;
}

type Segment =
  | { readonly kind: "text"; readonly content: PlacedContent }
  | { readonly kind: "table"; readonly region: Region };

interface RowEntry {
  readonly tr: HtmlElement;
  readonly style: ComputedStyle;
  /** The index of the first row after this row's group. */
  groupEnd: number;
}

function layoutTable(
  table: HtmlElement,
  tableStyle: ComputedStyle,
  sheet: StyleSheet,
  depth: number,
  limits: LayoutLimits
): Region {
  const borderAttribute = table.attributes.get("border");
  const tableBorder =
    borderAttribute !== undefined &&
    borderAttribute.trim() !== "0" &&
    borderAttribute.trim() !== "";
  let caption: HtmlElement | undefined;
  const columnWidths: (number | undefined)[] = [];
  let head: RowEntry[][] = [];
  const body: RowEntry[][] = [];
  let foot: RowEntry[][] = [];
  let directRows: RowEntry[] | undefined;
  let sawHead = false;
  let sawFoot = false;
  const addCols = (element: HtmlElement, fallbackWidth: number | undefined): void => {
    const span = clampInt(element.attributes.get("span"), 1, 1000, 1);
    const style = computeStyle(element, tableStyle, sheet);
    const width = widthOf(element, style) ?? fallbackWidth;
    for (let i = 0; i < span; i++) {
      columnWidths.push(width);
    }
  };
  for (const child of table.children) {
    if (typeof child === "string") {
      continue;
    }
    if (child.tag === "caption") {
      caption ??= child;
    } else if (child.tag === "colgroup") {
      const cols = child.children.filter(
        (c): c is HtmlElement => typeof c !== "string" && c.tag === "col"
      );
      const groupWidth = widthOf(child, computeStyle(child, tableStyle, sheet));
      if (cols.length === 0) {
        addCols(child, groupWidth);
      }
      for (const col of cols) {
        addCols(col, groupWidth);
      }
    } else if (child.tag === "col") {
      addCols(child, undefined);
    } else if (child.tag === "tr") {
      // Consecutive direct rows form one group.
      if (directRows === undefined) {
        directRows = [];
        body.push(directRows);
      }
      directRows.push({ tr: child, style: computeStyle(child, tableStyle, sheet), groupEnd: 0 });
      continue;
    } else if (child.tag === "thead" || child.tag === "tbody" || child.tag === "tfoot") {
      const groupStyle = computeStyle(child, tableStyle, sheet);
      const rows = child.children
        .filter((c): c is HtmlElement => typeof c !== "string" && c.tag === "tr")
        .map(tr => ({ tr, style: computeStyle(tr, groupStyle, sheet), groupEnd: 0 }));
      if (child.tag === "thead" && !sawHead) {
        head = [rows];
      } else if (child.tag === "tfoot" && !sawFoot) {
        foot = [rows];
      } else {
        body.push(rows);
      }
      sawHead ||= child.tag === "thead";
      sawFoot ||= child.tag === "tfoot";
      directRows = undefined;
    }
  }
  const rows: RowEntry[] = [];
  for (const group of [...head, ...body, ...foot]) {
    const end = rows.length + group.length;
    for (const entry of group) {
      entry.groupEnd = end;
      rows.push(entry);
    }
  }

  const occupied = new ColumnOccupancy();
  const cells: LogicalCell[] = [];
  let logicalCols = 0;
  let logicalRows = rows.length;
  rows.forEach((entry, r) => {
    let c = 0;
    for (const child of entry.tr.children) {
      if (typeof child === "string" || (child.tag !== "td" && child.tag !== "th")) {
        continue;
      }
      c = occupied.firstFree(r, c);
      const wantCols = clampInt(child.attributes.get("colspan"), 1, 1000, 1);
      const wantRows = clampInt(child.attributes.get("rowspan"), 0, 65534, 1);
      const groupRows = Math.max(1, entry.groupEnd - r);
      // `rowspan="0"` spans to the end of the row group, and no span passes it.
      const rowSpan = wantRows === 0 ? groupRows : Math.min(wantRows, groupRows);
      // A row or column at a logical index is at least that far down or across the sheet, so a cell that cannot fit
      // here cannot fit there; refusing now keeps a page of huge spans from being laid out at all.
      checkGridLimits(r + rowSpan, c + 1, limits);
      const colSpan = occupied.freeRun(r, c, wantCols);
      checkGridLimits(r + rowSpan, c + colSpan, limits);
      occupied.take(c, colSpan, r + rowSpan);
      const style = computeStyle(child, entry.style, sheet);
      const segments = cellSegments(child, style, sheet, depth, tableBorder, limits);
      let height = 0;
      let width = 1;
      for (const segment of segments) {
        if (segment.kind === "text") {
          height += 1;
        } else {
          height += segment.region.rows;
          width = Math.max(width, segment.region.cols);
        }
      }
      cells.push({
        row: r,
        col: c,
        rowSpan,
        colSpan,
        ...(colSpan < wantCols
          ? {
              lost: `colspan ${wantCols} cut to ${colSpan}, where a cell above spans down into the row`
            }
          : {}),
        element: child,
        style,
        segments,
        height: Math.max(1, height),
        width
      });
      c += colSpan;
      logicalCols = Math.max(logicalCols, c);
      logicalRows = Math.max(logicalRows, r + rowSpan);
    }
  });

  // Sheet rows and columns per logical row and column.
  const rowSize = new Array<number>(logicalRows).fill(1);
  const colSize = new Array<number>(logicalCols).fill(1);
  const sum = (sizes: number[], from: number, count: number): number => {
    let total = 0;
    for (let i = from; i < from + count; i++) {
      total += sizes[i]!;
    }
    return total;
  };
  for (const pass of [false, true]) {
    for (const cell of cells) {
      if (cell.rowSpan > 1 === pass) {
        const have = sum(rowSize, cell.row, cell.rowSpan);
        if (cell.height > have) {
          rowSize[cell.row + cell.rowSpan - 1]! += cell.height - have;
        }
      }
      if (cell.colSpan > 1 === pass) {
        const have = sum(colSize, cell.col, cell.colSpan);
        if (cell.width > have) {
          colSize[cell.col + cell.colSpan - 1]! += cell.width - have;
        }
      }
    }
  }
  const rowOffset = prefixSums(rowSize);
  const colOffset = prefixSums(colSize);
  const captionRows = caption === undefined ? 0 : 1;
  const region: Region = {
    rows: captionRows + rowOffset[logicalRows]!,
    cols: Math.max(colOffset[logicalCols]!, caption === undefined ? 0 : 1),
    placements: [],
    rowHeights: new Map(),
    colWidths: new Map()
  };
  if (caption !== undefined) {
    const style = computeStyle(caption, tableStyle, sheet);
    const builder = new TextBuilder();
    collectText(caption, style, sheet, builder, undefined);
    region.placements.push({
      row: 0,
      col: 0,
      rowSpan: 1,
      colSpan: Math.max(1, region.cols),
      content: { runs: builder.take(), style, tableBorder: false }
    });
  }
  for (const cell of cells) {
    const top = captionRows + rowOffset[cell.row]!;
    const left = colOffset[cell.col]!;
    const rowSpan = rowOffset[cell.row + cell.rowSpan]! - rowOffset[cell.row]!;
    const colSpan = colOffset[cell.col + cell.colSpan]! - colOffset[cell.col]!;
    const nested = cell.segments.some(segment => segment.kind === "table");
    if (!nested) {
      const segment = cell.segments[0];
      const content: PlacedContent =
        segment?.kind === "text"
          ? segment.content
          : { runs: [], style: cell.style, cell: cell.element, tableBorder };
      region.placements.push({
        row: top,
        col: left,
        rowSpan,
        colSpan,
        content,
        ...(cell.lost === undefined ? {} : { lost: cell.lost })
      });
      continue;
    }
    let at = top;
    let lost = cell.lost;
    for (const segment of cell.segments) {
      if (segment.kind === "text") {
        region.placements.push({
          row: at,
          col: left,
          rowSpan: 1,
          colSpan: 1,
          content: segment.content,
          ...(lost === undefined ? {} : { lost })
        });
        lost = undefined;
        at += 1;
      } else {
        mergeRegion(region, segment.region, at, left);
        at += segment.region.rows;
      }
    }
  }
  rows.forEach((entry, r) => {
    if (rowSize[r] !== 1) {
      return;
    }
    const height = heightOf(entry.tr, entry.style);
    if (height !== undefined) {
      region.rowHeights.set(captionRows + rowOffset[r]!, height);
    }
  });
  const widths = new Map<number, number>();
  columnWidths.forEach((width, c) => {
    if (width !== undefined && c < logicalCols) {
      widths.set(c, width);
    }
  });
  for (const cell of cells) {
    if (cell.colSpan === 1 && !widths.has(cell.col)) {
      const width = widthOf(cell.element, cell.style);
      if (width !== undefined) {
        widths.set(cell.col, width);
      }
    }
  }
  for (const [c, width] of widths) {
    if (colSize[c] === 1 && (region.colWidths.get(colOffset[c]!) ?? 0) < width) {
      region.colWidths.set(colOffset[c]!, width);
    }
  }
  return region;
}

function prefixSums(sizes: readonly number[]): number[] {
  const sums = [0];
  for (const size of sizes) {
    sums.push(sums[sums.length - 1]! + size);
  }
  return sums;
}

function clampInt(value: string | undefined, min: number, max: number, fallback: number): number {
  if (value === undefined) {
    return fallback;
  }
  const n = Number.parseInt(value, 10);
  if (Number.isNaN(n)) {
    return fallback;
  }
  return Math.max(min, Math.min(max, n));
}

function widthOf(element: HtmlElement, style: ComputedStyle): number | undefined {
  const width = parseCssLength(style.get("width") ?? element.attributes.get("width"));
  return width !== undefined && width > 0 ? width : undefined;
}

function heightOf(element: HtmlElement, style: ComputedStyle): number | undefined {
  const height = parseCssLength(style.get("height") ?? element.attributes.get("height"));
  return height !== undefined && height > 0 ? height : undefined;
}

function cellSegments(
  cell: HtmlElement,
  style: ComputedStyle,
  sheet: StyleSheet,
  depth: number,
  tableBorder: boolean,
  limits: LayoutLimits
): Segment[] {
  const segments: Segment[] = [];
  let builder = new TextBuilder();
  let href: string | undefined;
  const flush = (always: boolean): void => {
    const runs = builder.take();
    if (runs.length > 0 || always) {
      segments.push({
        kind: "text",
        content: {
          runs,
          style,
          cell,
          tableBorder,
          ...(href === undefined ? {} : { href })
        }
      });
    }
    builder = new TextBuilder();
    href = undefined;
  };
  const onTable =
    depth >= MAX_TABLE_DEPTH
      ? undefined
      : (table: HtmlElement, tableStyle: ComputedStyle): void => {
          flush(false);
          segments.push({
            kind: "table",
            region: layoutTable(table, tableStyle, sheet, depth + 1, limits)
          });
        };
  collectText(
    cell,
    style,
    sheet,
    {
      get builder() {
        return builder;
      },
      link: (url: string) => (href ??= url)
    },
    onTable
  );
  flush(segments.length === 0);
  return segments;
}

/** Where {@link collectText} writes, and how it reports a link. */
interface TextSink {
  readonly builder: TextBuilder;
  link?(url: string): void;
}

function collectText(
  element: HtmlElement,
  style: ComputedStyle,
  sheet: StyleSheet,
  sink: TextSink | TextBuilder,
  onTable: ((table: HtmlElement, style: ComputedStyle) => void) | undefined
): void {
  const target = (): TextBuilder => (sink instanceof TextBuilder ? sink : sink.builder);
  for (const child of element.children as readonly HtmlNode[]) {
    if (typeof child === "string") {
      target().text(child, style);
      continue;
    }
    if (SKIPPED.has(child.tag)) {
      continue;
    }
    const childStyle = computeStyle(child, style, sheet);
    if (child.tag === "br") {
      target().lineBreak(childStyle);
      continue;
    }
    if (child.tag === "select") {
      target().text(selectedOption(child), childStyle);
      continue;
    }
    if (child.tag === "table" && onTable !== undefined) {
      onTable(child, childStyle);
      continue;
    }
    if (child.tag === "a" && !(sink instanceof TextBuilder)) {
      const url = child.attributes.get("href")?.trim();
      if (
        url !== undefined &&
        url.length > 0 &&
        !url.startsWith("#") &&
        !/^javascript:/i.test(url)
      ) {
        sink.link?.(url);
      }
    }
    const block = BLOCKS.has(child.tag);
    if (block) {
      target().softBreak();
    }
    collectText(child, childStyle, sheet, sink, onTable);
    if (block) {
      target().softBreak();
    }
  }
}

function selectedOption(select: HtmlElement): string {
  const options: HtmlElement[] = [];
  const pending: HtmlNode[] = [...select.children].reverse();
  while (pending.length > 0) {
    const node = pending.pop()!;
    if (typeof node === "string") {
      continue;
    }
    if (node.tag === "option") {
      options.push(node);
    } else {
      for (let i = node.children.length - 1; i >= 0; i--) {
        pending.push(node.children[i]!);
      }
    }
  }
  const chosen = options.find(option => option.attributes.has("selected")) ?? options[0];
  return chosen === undefined ? "" : textOf(chosen);
}

/** The text of `element` and everything inside it, in document order. */
export function textOf(element: HtmlElement): string {
  let text = "";
  const pending: HtmlNode[] = [element];
  while (pending.length > 0) {
    const node = pending.pop()!;
    if (typeof node === "string") {
      text += node;
      continue;
    }
    for (let i = node.children.length - 1; i >= 0; i--) {
      pending.push(node.children[i]!);
    }
  }
  return text;
}

/**
 * Which columns of a table are taken, and until which row: `until[c]` is the first row at which column `c` is free
 * again. Cells are placed row by row, so a column's latest cell is the one that reaches lowest, and one number per
 * column says everything the HTML table model's slot grid would. Blocks of {@link BLOCK} columns keep the smallest
 * `until` of the block, so finding the next free column skips a run of taken ones without visiting each.
 */
class ColumnOccupancy {
  private static readonly BLOCK = 64;
  private until = new Int32Array(ColumnOccupancy.BLOCK);
  private blockMin = new Int32Array(1);

  /** The first column at or after `from` that is free in `row`. */
  firstFree(row: number, from: number): number {
    const block = ColumnOccupancy.BLOCK;
    let c = from;
    while (c < this.until.length) {
      if (c % block === 0 && this.blockMin[c / block]! > row) {
        c += block;
        continue;
      }
      if (this.until[c]! <= row) {
        return c;
      }
      c++;
    }
    return c;
  }

  /** How many of the `count` columns from `from` are free in `row` without a gap (at least one). */
  freeRun(row: number, from: number, count: number): number {
    let n = 1;
    while (n < count && (this.until[from + n] ?? 0) <= row) {
      n++;
    }
    return Math.max(1, Math.min(n, count));
  }

  /** Take `count` columns from `from` until (not including) row `until`. */
  take(from: number, count: number, until: number): void {
    const end = from + count;
    if (end > this.until.length) {
      const block = ColumnOccupancy.BLOCK;
      let size = this.until.length;
      while (size < end) {
        size *= 2;
      }
      const grown = new Int32Array(size);
      grown.set(this.until);
      this.until = grown;
      const blocks = new Int32Array(size / block);
      blocks.set(this.blockMin);
      this.blockMin = blocks;
    }
    this.until.fill(until, from, end);
    const block = ColumnOccupancy.BLOCK;
    for (let b = Math.floor(from / block); b * block < end; b++) {
      let min = Number.MAX_SAFE_INTEGER;
      for (let c = b * block; c < (b + 1) * block; c++) {
        min = Math.min(min, this.until[c]!);
      }
      this.blockMin[b] = min;
    }
  }
}

/** Accumulates runs of text with browser whitespace handling. */
class TextBuilder {
  private readonly runs: { text: string; style: ComputedStyle }[] = [];
  /** A line break requested by a block boundary, written only before more text. */
  private pendingBreak = false;

  isEmpty(): boolean {
    return this.runs.length === 0;
  }

  text(raw: string, style: ComputedStyle): void {
    const mode = whiteSpaceOf(style);
    let text = raw.replace(/\r\n?/g, "\n");
    if (mode === "normal" || mode === "nowrap") {
      text = text.replace(/[ \t\n\f]+/g, " ");
    } else if (mode === "pre-line") {
      text = text.replace(/[ \t\f]+/g, " ").replace(/ ?\n ?/g, "\n");
    }
    if (text.length === 0) {
      return;
    }
    if (mode !== "pre" && text.startsWith(" ")) {
      const last = this.lastChar();
      if (last === undefined || last === " " || last === "\n" || this.pendingBreak) {
        text = text.slice(1);
      }
    }
    if (text.length === 0) {
      return;
    }
    if (this.pendingBreak) {
      this.pendingBreak = false;
      if (this.runs.length > 0) {
        this.trimTrailingSpace();
        this.append("\n", style);
      }
    }
    this.append(text, style);
  }

  lineBreak(style: ComputedStyle): void {
    this.pendingBreak = false;
    this.trimTrailingSpace();
    this.append("\n", style);
  }

  softBreak(): void {
    const last = this.lastChar();
    if (last !== undefined && last !== "\n") {
      this.pendingBreak = true;
    }
  }

  /** The runs, trimmed; empty when the text is empty or only non-breaking spaces. */
  take(): TextRun[] {
    this.trimTrailingSpace();
    while (this.runs.length > 0 && /^\n*$/.test(this.runs[this.runs.length - 1]!.text)) {
      this.runs.pop();
      this.trimTrailingSpace();
    }
    while (this.runs.length > 0 && /^[\n ]*$/.test(this.runs[0]!.text)) {
      this.runs.shift();
    }
    if (this.runs.length > 0) {
      this.runs[0]!.text = this.runs[0]!.text.replace(/^\n+/, "");
    }
    const runs = this.runs.splice(0);
    this.pendingBreak = false;
    if (runs.every(run => /^[\s\u00a0]*$/.test(run.text))) {
      return [];
    }
    return runs;
  }

  private append(text: string, style: ComputedStyle): void {
    const last = this.runs[this.runs.length - 1];
    if (last !== undefined && last.style === style) {
      last.text += text;
    } else {
      this.runs.push({ text, style });
    }
  }

  private lastChar(): string | undefined {
    const last = this.runs[this.runs.length - 1];
    return last === undefined ? undefined : last.text[last.text.length - 1];
  }

  private trimTrailingSpace(): void {
    for (let i = this.runs.length - 1; i >= 0; i--) {
      const run = this.runs[i]!;
      run.text = run.text.replace(/ +$/, "");
      if (run.text.length > 0) {
        return;
      }
      this.runs.splice(i, 1);
    }
  }
}
