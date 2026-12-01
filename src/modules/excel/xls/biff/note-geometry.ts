/**
 * A note's box size, between the cell anchor a `.xls` stores (`OfficeArtClientAnchorSheet`, [MS-XLS] 2.5.193) and
 * the size in points the model holds (`NoteConfig.width` / `height`, VML's `width:…pt;height:…pt`).
 *
 * An anchor names the cells the box's corners sit in, with offsets in 1/1024 of the column's width and 1/256 of the
 * row's height — so turning it into a size needs the sheet's column widths and row heights, in pixels at Excel's
 * 96 dpi with a maximum digit width of 7 (Calibri 11).
 */

/** A shape anchor: zero-based cells, `dx` in 1/1024 of the column, `dy` in 1/256 of the row. */
export interface NoteAnchor {
  readonly col1: number;
  readonly dx1: number;
  readonly row1: number;
  readonly dy1: number;
  readonly col2: number;
  readonly dx2: number;
  readonly row2: number;
  readonly dy2: number;
}

/** A sheet's column widths and row heights, in pixels, by zero-based index. */
export interface SheetPixels {
  column(index: number): number;
  row(index: number): number;
}

const MAX_DIGIT_WIDTH = 7;
const POINTS_PER_PIXEL = 0.75;

/** A column width in characters (as `ColInfo` and XLSX `<col width>` hold it) in pixels. */
export function columnWidthPixels(width: number): number {
  return Math.max(0, Math.trunc(width * MAX_DIGIT_WIDTH + 0.5));
}

/** A row height in points in pixels. */
export function rowHeightPixels(points: number): number {
  return Math.round(points / POINTS_PER_PIXEL);
}

function edge(
  cell: number,
  offset: number,
  scale: number,
  size: (index: number) => number
): number {
  let at = 0;
  for (let index = 0; index < cell; index++) {
    at += size(index);
  }
  return at + (offset / scale) * size(cell);
}

/** The box an anchor spans, in points. */
export function anchorSizePoints(
  anchor: NoteAnchor,
  pixels: SheetPixels
): { width: number; height: number } {
  const column = (index: number): number => pixels.column(index);
  const row = (index: number): number => pixels.row(index);
  const width =
    edge(anchor.col2, anchor.dx2, 1024, column) - edge(anchor.col1, anchor.dx1, 1024, column);
  const height = edge(anchor.row2, anchor.dy2, 256, row) - edge(anchor.row1, anchor.dy1, 256, row);
  return {
    width: Math.round(Math.max(0, width) * POINTS_PER_PIXEL * 10) / 10,
    height: Math.round(Math.max(0, height) * POINTS_PER_PIXEL * 10) / 10
  };
}

/** Where a box of `length` pixels starting `offset` units into `cell` ends: its last cell and the offset in it. */
function advance(
  cell: number,
  offset: number,
  length: number,
  scale: number,
  limit: number,
  size: (index: number) => number
): { cell: number; offset: number } {
  let remaining = length + (offset / scale) * size(cell);
  let at = cell;
  while (at < limit && remaining > size(at)) {
    remaining -= size(at);
    at++;
  }
  const own = size(at);
  return {
    cell: at,
    offset: own === 0 ? 0 : Math.min(scale, Math.round((remaining / own) * scale))
  };
}

/** The anchor of a box `width` × `height` points whose top-left corner is at (`col1`, `dx1`, `row1`, `dy1`). */
export function anchorForSize(
  start: Pick<NoteAnchor, "col1" | "dx1" | "row1" | "dy1">,
  size: { readonly width: number; readonly height: number },
  pixels: SheetPixels,
  limits: { readonly columns: number; readonly rows: number }
): NoteAnchor {
  const right = advance(
    start.col1,
    start.dx1,
    size.width / POINTS_PER_PIXEL,
    1024,
    limits.columns - 1,
    index => pixels.column(index)
  );
  const bottom = advance(
    start.row1,
    start.dy1,
    size.height / POINTS_PER_PIXEL,
    256,
    limits.rows - 1,
    index => pixels.row(index)
  );
  return {
    ...start,
    col2: right.cell,
    dx2: right.offset,
    row2: bottom.cell,
    dy2: bottom.offset
  };
}
