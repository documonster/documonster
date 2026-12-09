/**
 * A note's box size, between the cell anchor a file stores — a `.xls`'s `OfficeArtClientAnchorSheet` ([MS-XLS]
 * 2.5.193), a VML shape's `x:Anchor` — and the size in points the model holds (`NoteConfig.width` / `height`).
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

/**
 * The anchor a `.xls` gives the box of a note the model has not placed or sized, as Excel 16 writes a new note's: a
 * column right of the cell and a row above it, two columns and four rows. `cell` is zero-based.
 */
export function xlsDefaultNoteAnchor(
  cell: { readonly row: number; readonly col: number },
  limits: { readonly columns: number; readonly rows: number }
): NoteAnchor {
  const row1 = Math.max(0, cell.row - 1);
  return {
    col1: Math.min(limits.columns - 1, cell.col + 1),
    dx1: 15,
    row1,
    dy1: 10,
    col2: Math.min(limits.columns - 1, cell.col + 3),
    dx2: 15,
    row2: Math.min(limits.rows - 1, row1 + 4),
    dy2: 4
  };
}

/** A sheet's column widths and row heights, in pixels, by zero-based index. */
export interface SheetPixels {
  column(index: number): number;
  row(index: number): number;
}

/** What of a worksheet model the pixels are measured from. */
export interface SheetSizes {
  readonly cols?: readonly {
    readonly min: number;
    readonly max: number;
    readonly width?: number;
    readonly hidden?: boolean;
  }[];
  readonly rows?: readonly { readonly number: number; readonly height?: number }[];
  readonly properties?: { readonly defaultColWidth?: number; readonly defaultRowHeight?: number };
}

/** A sheet's column widths and row heights in pixels, from its model. */
export function modelSheetPixels(worksheet: SheetSizes): SheetPixels {
  const columns = worksheet.cols ?? [];
  const defaultWidth = worksheet.properties?.defaultColWidth;
  const defaultColumn =
    typeof defaultWidth === "number" && defaultWidth > 0 ? columnWidthPixels(defaultWidth) : 64;
  const heights = new Map<number, number>();
  for (const row of worksheet.rows ?? []) {
    if (typeof row.height === "number") {
      heights.set(row.number - 1, row.height);
    }
  }
  const defaultRow = worksheet.properties?.defaultRowHeight ?? 15;
  return {
    column: index => {
      const column = columns.find(entry => entry.min <= index + 1 && index + 1 <= entry.max);
      return column === undefined || typeof column.width !== "number"
        ? defaultColumn
        : column.hidden
          ? 0
          : columnWidthPixels(column.width);
    },
    row: index => rowHeightPixels(heights.get(index) ?? defaultRow)
  };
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

/** EMU in a pixel at 96 dpi. */
const EMU_PER_PIXEL = 9525;

/**
 * A drawing anchor's corner as XLSX states it, a zero-based cell and EMU into it, with the same point as a fractional
 * cell (`col`, `row`), which is the form an image range is given in; the native fields are the ones kept.
 */
export interface NativeCorner {
  col: number;
  row: number;
  nativeCol: number;
  nativeColOff: number;
  nativeRow: number;
  nativeRowOff: number;
}

/**
 * A `.xls` object anchor's corners in EMU, as Excel places them: each offset in 1/1024 of its column or 1/256 of its
 * row, rounded to a whole pixel of it, which is how Excel draws an object and the precision it saves one at. A BIFF5
 * `Obj` anchor's bottom-right offset names the last pixel the object covers (`inclusiveEnd`), so its edge is one pixel
 * past: Excel 16 writes a picture ending at a cell's edge as 1005/1024 and 239/256 into the cell before, and reads it
 * back ending on the edge. Pixels are 96 dpi ones, as the note geometry's are, so the result is Excel for Windows'.
 *
 * Computed here rather than through the model's fractional cells, whose conversion to EMU does not measure the
 * column (see `core/anchor.ts`).
 */
export function anchorCorners(
  anchor: NoteAnchor,
  pixels: SheetPixels,
  options: { readonly inclusiveEnd: boolean }
): { tl: NativeCorner; br: NativeCorner } {
  const along = (
    cell: number,
    offset: number,
    scale: number,
    size: (index: number) => number,
    past: number
  ): [number, number, number] => {
    const length = size(cell);
    if (length <= 0) {
      return [cell, 0, cell];
    }
    const at = Math.round((offset * length) / scale) + past;
    return at >= length ? [cell + 1, 0, cell + 1] : [cell, at * EMU_PER_PIXEL, cell + at / length];
  };
  const column = (index: number): number => pixels.column(index);
  const row = (index: number): number => pixels.row(index);
  const corner = (
    col: number,
    dx: number,
    rowIndex: number,
    dy: number,
    past: number
  ): NativeCorner => {
    const [nativeCol, nativeColOff, fractionalCol] = along(col, dx, 1024, column, past);
    const [nativeRow, nativeRowOff, fractionalRow] = along(rowIndex, dy, 256, row, past);
    return {
      col: fractionalCol,
      row: fractionalRow,
      nativeCol,
      nativeColOff,
      nativeRow,
      nativeRowOff
    };
  };
  return {
    tl: corner(anchor.col1, anchor.dx1, anchor.row1, anchor.dy1, 0),
    br: corner(anchor.col2, anchor.dx2, anchor.row2, anchor.dy2, options.inclusiveEnd ? 1 : 0)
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

/** The columns and rows of an XLSX or XLSB sheet, which a note's box cannot reach past. */
export const OOXML_SHEET_LIMITS = { columns: 16_384, rows: 1_048_576 } as const;

/** The size the VML writer states for a note with none, in points (a legacy Excel note's). */
export const DEFAULT_NOTE_WIDTH_PT = 97.8;
export const DEFAULT_NOTE_HEIGHT_PT = 59.1;

/** The box size a note asks for, a missing side the default; `undefined` when it names neither. */
export function noteBoxSize(
  note:
    | {
        readonly width?: number;
        readonly height?: number;
      }
    | undefined
): { width: number; height: number } | undefined {
  const width = typeof note?.width === "number" ? note.width : undefined;
  const height = typeof note?.height === "number" ? note.height : undefined;
  return width === undefined && height === undefined
    ? undefined
    : { width: width ?? DEFAULT_NOTE_WIDTH_PT, height: height ?? DEFAULT_NOTE_HEIGHT_PT };
}

/** Where a note's box is, as `NoteConfig.left` / `top` hold it: its top-left corner, in points from the cell's. */
export interface NotePosition {
  readonly left: number;
  readonly top: number;
}

/** The position a note asks for, a missing side 0; `undefined` when it names neither, which is the default box. */
export function notePosition(
  note: { readonly left?: number; readonly top?: number } | undefined
): NotePosition | undefined {
  const left = typeof note?.left === "number" ? note.left : undefined;
  const top = typeof note?.top === "number" ? note.top : undefined;
  return left === undefined && top === undefined ? undefined : { left: left ?? 0, top: top ?? 0 };
}

/**
 * The cell and the pixel offset in it `length` pixels from the start of cell `from` — before it when negative —
 * no further than the sheet's first and last cells.
 */
function locate(
  from: number,
  length: number,
  limit: number,
  size: (index: number) => number
): { cell: number; offset: number } {
  let at = from;
  let remaining = length;
  while (remaining < 0 && at > 0) {
    at--;
    remaining += size(at);
  }
  while (remaining > 0 && at < limit && remaining >= size(at)) {
    remaining -= size(at);
    at++;
  }
  return { cell: at, offset: Math.max(0, Math.min(size(at), Math.round(remaining))) };
}

/** A position's top-left corner: the cell it is in and the pixels into it, from the note's cell, zero-based. */
export function notePositionCorner(
  cell: { readonly row: number; readonly col: number },
  position: NotePosition,
  pixels: SheetPixels,
  limits: { readonly columns: number; readonly rows: number }
): { col: number; dx: number; row: number; dy: number } {
  const x = locate(cell.col, position.left / POINTS_PER_PIXEL, limits.columns - 1, index =>
    pixels.column(index)
  );
  const y = locate(cell.row, position.top / POINTS_PER_PIXEL, limits.rows - 1, index =>
    pixels.row(index)
  );
  return { col: x.cell, dx: x.offset, row: y.cell, dy: y.offset };
}

/** Pixels from the start of cell `from` to the start of cell `to`: negative when `to` comes first. */
function distance(from: number, to: number, size: (index: number) => number): number {
  let length = 0;
  for (let index = Math.min(from, to); index < Math.max(from, to); index++) {
    length += size(index);
  }
  return to >= from ? length : -length;
}

/** Pixels as points, to a tenth. */
function toPoints(pixels: number): number {
  return Math.round(pixels * POINTS_PER_PIXEL * 10) / 10;
}

/** A VML `x:Anchor`'s eight numbers, or `undefined` for text that is not one. */
function parseVmlAnchor(text: string): number[] | undefined {
  const values = text.split(",").map(part => Number(part.trim()));
  return values.length === 8 && values.every(value => Number.isInteger(value) && value >= 0)
    ? values
    : undefined;
}

/** A corner (cell, pixels into it) as a position from the note's cell's top-left corner, in points. */
export function notePositionOf(
  cell: { readonly row: number; readonly col: number },
  corner: { readonly col: number; readonly dx: number; readonly row: number; readonly dy: number },
  pixels: SheetPixels
): NotePosition {
  return {
    left: toPoints(distance(cell.col, corner.col, index => pixels.column(index)) + corner.dx),
    top: toPoints(distance(cell.row, corner.row, index => pixels.row(index)) + corner.dy)
  };
}

/**
 * A note's VML `x:Anchor` ([MS-OI29500] / VML's `ClientData`): left column, its offset, top row, its offset, right
 * column, its offset, bottom row, its offset — cells zero-based, offsets in pixels. Excel places and sizes a note's box
 * by this alone, not by the shape's `width` / `height` style, so a size the model holds has to reach it.
 *
 * `cell` is the note's cell, zero-based. The box starts at `position` when the note has one, else where the writers
 * have always put it, one column right of the cell and a row above it; without a size it ends two columns and four
 * rows on, as before — or, placed, the default size on.
 */
export function noteVmlAnchor(
  cell: { readonly row: number; readonly col: number },
  size: { readonly width: number; readonly height: number } | undefined,
  pixels: SheetPixels,
  limits: { readonly columns: number; readonly rows: number },
  position?: NotePosition
): number[] {
  const corner =
    position === undefined ? undefined : notePositionCorner(cell, position, pixels, limits);
  const left = corner?.col ?? Math.min(limits.columns - 1, cell.col + 1);
  const top = corner?.row ?? Math.max(cell.row - 1, 0);
  const leftOffset = corner?.dx ?? 6;
  const topOffset = corner?.dy ?? 14;
  if (size === undefined && corner === undefined) {
    return [left, 6, top, 14, left + 2, 2, top + 4, 16];
  }
  const box = size ?? { width: DEFAULT_NOTE_WIDTH_PT, height: DEFAULT_NOTE_HEIGHT_PT };
  const end = (
    start: number,
    offset: number,
    length: number,
    limit: number,
    sizeOf: (index: number) => number
  ): [number, number] => {
    let remaining = length + offset;
    let at = start;
    while (at < limit && remaining > sizeOf(at)) {
      remaining -= sizeOf(at);
      at++;
    }
    return [at, Math.min(sizeOf(at), Math.round(remaining))];
  };
  const [right, rightOffset] = end(
    left,
    leftOffset,
    box.width / POINTS_PER_PIXEL,
    limits.columns - 1,
    index => pixels.column(index)
  );
  const [bottom, bottomOffset] = end(
    top,
    topOffset,
    box.height / POINTS_PER_PIXEL,
    limits.rows - 1,
    index => pixels.row(index)
  );
  return [left, leftOffset, top, topOffset, right, rightOffset, bottom, bottomOffset];
}

/**
 * The box size a note's VML `x:Anchor` spans, in points — what Excel draws, which the shape's `width` / `height` style
 * need not agree with (Excel for Mac writes the style in its own pixels, which are points). `undefined` for the default
 * box `noteVmlAnchor` writes for `cell`, which the model leaves unsized. A `stated` size (the style's) that this
 * library would write as the same anchor is kept as it is, since the anchor holds it only to the pixel. Text that is not
 * an anchor leaves `stated` in charge.
 */
export function vmlAnchorSizePoints(
  text: string,
  cell: { readonly row: number; readonly col: number },
  stated: { readonly width: number; readonly height: number } | undefined,
  pixels: SheetPixels
): { width: number; height: number } | undefined {
  const values = parseVmlAnchor(text);
  if (values === undefined) {
    return stated;
  }
  const same = (anchor: readonly number[]): boolean =>
    values.every((value, index) => value === anchor[index]);
  // Compared with the anchors this library writes for the box where the anchor puts it.
  const position = vmlAnchorPosition(text, cell, pixels);
  if (same(noteVmlAnchor(cell, undefined, pixels, OOXML_SHEET_LIMITS, position))) {
    return undefined;
  }
  if (
    stated !== undefined &&
    same(noteVmlAnchor(cell, stated, pixels, OOXML_SHEET_LIMITS, position))
  ) {
    return stated;
  }
  const [col1, dx1, row1, dy1, col2, dx2, row2, dy2] = values as [
    number,
    number,
    number,
    number,
    number,
    number,
    number,
    number
  ];
  return {
    width: toPoints(Math.max(0, distance(col1, col2, index => pixels.column(index)) + dx2 - dx1)),
    height: toPoints(Math.max(0, distance(row1, row2, index => pixels.row(index)) + dy2 - dy1))
  };
}

/**
 * Where a note's VML `x:Anchor` puts its box, as a position from the cell (`NoteConfig.left` / `top`, in points) —
 * `undefined` when it starts exactly where an unplaced note's box is written, which the model leaves unplaced. Any
 * other start is kept, Excel's own included: Excel puts a new note's box a few pixels from where this library does,
 * by the row's height, so reading those as unplaced would move the box when the file is written again, and could not
 * be told from a box placed in that cell on purpose. Text that is not an anchor gives `undefined` too.
 */
export function vmlAnchorPosition(
  text: string,
  cell: { readonly row: number; readonly col: number },
  pixels: SheetPixels
): NotePosition | undefined {
  const values = parseVmlAnchor(text);
  if (values === undefined) {
    return undefined;
  }
  const [col, dx, row, dy] = values as [number, number, number, number];
  const unplaced = noteVmlAnchor(cell, undefined, pixels, OOXML_SHEET_LIMITS);
  if (col === unplaced[0] && dx === unplaced[1] && row === unplaced[2] && dy === unplaced[3]) {
    return undefined;
  }
  return notePositionOf(cell, { col, dx, row, dy }, pixels);
}
