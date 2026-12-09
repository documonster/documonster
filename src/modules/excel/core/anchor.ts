import { columnIsCustomWidth } from "@excel/core/column";
import { checkAnchor } from "@excel/core/feature-handles";
import type { WorksheetData as Worksheet } from "@excel/core/worksheet-core";
import { colCache } from "@excel/utils/col-cache";
import { columnWidthPixels } from "@excel/utils/note-geometry";

/** The persisted OOXML anchor coordinates (native col/row plus EMU offsets). */
export interface AnchorModel {
  nativeCol: number;
  nativeRow: number;
  nativeColOff: number;
  nativeRowOff: number;
}

/**
 * What {@link anchorCreate} / {@link anchorAsInstance} accept: an `"A1"`
 * string, a persisted {@link AnchorModel}, or a plain 1-based col/row pair.
 */
export type AnchorInput = string | AnchorModel | { col: number; row: number };

/**
 * Plain-data drawing anchor (de-classed domain model).
 *
 * Carries the raw OOXML anchor coordinates plus an optional worksheet used to
 * resolve column width / row height when converting between the fractional
 * `col`/`row` representation and the native offset representation.
 */
export interface AnchorData {
  nativeCol: number;
  nativeRow: number;
  nativeColOff: number;
  nativeRowOff: number;
  worksheet?: Worksheet;
}

function isAnchorModel(value: AnchorInput): value is AnchorModel {
  return (
    typeof value === "object" &&
    "nativeCol" in value &&
    "nativeRow" in value &&
    "nativeColOff" in value &&
    "nativeRowOff" in value
  );
}

function isSimpleAddress(value: AnchorInput): value is { col: number; row: number } {
  return typeof value === "object" && "col" in value && "row" in value;
}

/** Structural guard: is `value` an {@link AnchorData} record? */
export function isAnchorData(value: unknown): value is AnchorData {
  return (
    typeof value === "object" &&
    value !== null &&
    "nativeCol" in value &&
    "nativeRow" in value &&
    "nativeColOff" in value &&
    "nativeRowOff" in value
  );
}

/** EMU in a pixel at 96 dpi, and in a point. */
const EMU_PER_PIXEL = 9525;
const EMU_PER_POINT = 12700;
/** A sheet's column when nothing sets one: Excel's 8.43 characters of Calibri 11, 64 pixels. */
const DEFAULT_COLUMN_PIXELS = 64;
/** A sheet's row when nothing sets one: 15 points. */
const DEFAULT_ROW_POINTS = 15;

/**
 * Width (EMU) of the anchor's native column, as Excel lays it out: its width in characters as pixels at 96 dpi (a
 * maximum digit width of 7, the conversion the note geometry uses), 0 when hidden; the sheet's default column where the
 * column sets no width of its own, and 64 pixels without a sheet. A fractional column position is a fraction of this
 * width, so it is what an XLSX `colOff` measures.
 */
export function anchorColWidth(a: AnchorData): number {
  checkAnchor(a);
  // Read `_columns` directly — `getColumn` extends the array as a side effect,
  // and this is a getter reached from read-only paths (`Anchor.col`, PDF export).
  const column = a.worksheet?._columns[a.nativeCol];
  if (column?.hidden === true) {
    return 0;
  }
  if (column !== undefined && columnIsCustomWidth(column)) {
    return columnWidthPixels(column.width!) * EMU_PER_PIXEL;
  }
  const sheetDefault = a.worksheet?.properties?.defaultColWidth;
  return (
    (typeof sheetDefault === "number" && sheetDefault > 0
      ? columnWidthPixels(sheetDefault)
      : DEFAULT_COLUMN_PIXELS) * EMU_PER_PIXEL
  );
}

/**
 * Height (EMU) of the anchor's native row: its height in points, 0 when hidden; the sheet's default row height where
 * the row sets none, and 15 points without a sheet.
 */
export function anchorRowHeight(a: AnchorData): number {
  checkAnchor(a);
  const row = a.worksheet?._rows[a.nativeRow];
  if (row?.hidden === true) {
    return 0;
  }
  const points = row?.height || a.worksheet?.properties?.defaultRowHeight || DEFAULT_ROW_POINTS;
  return Math.round(points * EMU_PER_POINT);
}

/** Fractional column position (native col + offset fraction). */
export function anchorCol(a: AnchorData): number {
  checkAnchor(a);
  const width = anchorColWidth(a);
  return a.nativeColOff === 0 || width === 0
    ? a.nativeCol
    : a.nativeCol + Math.min(width - 1, a.nativeColOff) / width;
}

/** Set the fractional column position, deriving native col + offset. */
export function anchorSetCol(a: AnchorData, v: number): void {
  checkAnchor(a);
  a.nativeCol = Math.floor(v);
  const fraction = v - a.nativeCol;
  a.nativeColOff = fraction === 0 ? 0 : Math.floor(fraction * anchorColWidth(a));
}

/** Fractional row position (native row + offset fraction). */
export function anchorRow(a: AnchorData): number {
  checkAnchor(a);
  const height = anchorRowHeight(a);
  return a.nativeRowOff === 0 || height === 0
    ? a.nativeRow
    : a.nativeRow + Math.min(height - 1, a.nativeRowOff) / height;
}

/** Set the fractional row position, deriving native row + offset. */
export function anchorSetRow(a: AnchorData, v: number): void {
  checkAnchor(a);
  a.nativeRow = Math.floor(v);
  const fraction = v - a.nativeRow;
  a.nativeRowOff = fraction === 0 ? 0 : Math.floor(fraction * anchorRowHeight(a));
}

/**
 * Create an anchor record from a worksheet + address input.
 *
 * `address` may be a string ("A1"), an {@link AnchorModel}, or a
 * `{ col, row }` simple address; `offset` is added to string/simple addresses.
 */
export function anchorCreate(
  worksheet?: Worksheet,
  address?: AnchorInput | null,
  offset: number = 0
): AnchorData {
  const a: AnchorData = {
    worksheet,
    nativeCol: 0,
    nativeColOff: 0,
    nativeRow: 0,
    nativeRowOff: 0
  };

  if (!address) {
    return a;
  }
  if (typeof address === "string") {
    // Upper-cased: the decoder reads upper-case column letters only, and `b2` is the cell `B2` to Excel.
    const decoded = colCache.decodeAddress(address.toUpperCase());
    a.nativeCol = decoded.col + offset;
    a.nativeRow = decoded.row + offset;
  } else if (isAnchorModel(address)) {
    a.nativeCol = address.nativeCol ?? 0;
    a.nativeColOff = address.nativeColOff ?? 0;
    a.nativeRow = address.nativeRow ?? 0;
    a.nativeRowOff = address.nativeRowOff ?? 0;
  } else if (isSimpleAddress(address)) {
    anchorSetCol(a, address.col + offset);
    anchorSetRow(a, address.row + offset);
  }
  return a;
}

/** Coerce an anchor model / existing anchor record into an {@link AnchorData}. */
export function anchorAsInstance(
  model: AnchorInput | AnchorData | null | undefined
): AnchorData | null {
  if (model == null) {
    return null;
  }
  if (isAnchorData(model)) {
    return model;
  }
  return anchorCreate(undefined, model);
}

/** Serialize an anchor to its persisted {@link AnchorModel}. */
export function anchorModel(a: AnchorData): AnchorModel {
  checkAnchor(a);
  return {
    nativeCol: a.nativeCol,
    nativeColOff: a.nativeColOff,
    nativeRow: a.nativeRow,
    nativeRowOff: a.nativeRowOff
  };
}

/** Apply a persisted {@link AnchorModel} onto an anchor record in place. */
export function anchorSetModel(a: AnchorData, value: AnchorModel): void {
  checkAnchor(a);
  a.nativeCol = value.nativeCol;
  a.nativeColOff = value.nativeColOff;
  a.nativeRow = value.nativeRow;
  a.nativeRowOff = value.nativeRowOff;
}

/** Clone an anchor record, optionally rebinding it to a different worksheet. */
export function anchorClone(a: AnchorData, worksheet?: Worksheet): AnchorData {
  checkAnchor(a);
  return anchorCreate(worksheet ?? a.worksheet, anchorModel(a));
}
