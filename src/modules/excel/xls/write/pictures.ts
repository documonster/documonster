/**
 * A sheet's pictures in an `.xls`: each image the workbook holds once in the drawing group's BLIP store
 * (`OfficeArtFBSE` and its BLIP, [MS-ODRAW] 2.2.32, 2.2.23–2.2.31), each placement a picture shape (`msosptPictureFrame`)
 * in the sheet's drawing, with the `Obj` an Excel picture has ([MS-XLS] 2.4.181).
 *
 * The records are Excel 16's: the same shape properties, `Obj` sub-records and BLIP layouts as the pictures of the
 * BIFF8 files it saves (`excel-features.xls`, `excel-metafiles.xls`), which the reader reads back to the model's
 * images. PNG, JPEG, TIFF and PICT are stored as they are; a BMP's bitmap without its file header; an EMF or a WMF as
 * Excel stores a metafile, DEFLATE-compressed behind an `OfficeArtMetafileHeader`; a GIF, which has no BLIP, as the
 * PNG of its first frame, as Excel saves one. A linked picture names its file (`pibName`) instead.
 */

import { zlibSync } from "@archive/compression/compress";
import { encodePng } from "@archive/png";
import type { WorkbookModel, WorkbookMedia } from "@excel/core/workbook-model";
import type { WorksheetModel } from "@excel/core/worksheet";
import { modelSheetPixels, type SheetPixels } from "@excel/utils/note-geometry";
import { BIFF8_MAX_COLUMNS, BIFF8_MAX_ROWS } from "@excel/xls/formula/ptg-encode";
import { escher, ftCmo, type DrawingGroup, type DrawingShape } from "@excel/xls/write/drawing";
import { hyperlinkObject, type LinkDestination } from "@excel/xls/write/hyperlinks";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { hash } from "@utils/crypto";
import { readFileBytes } from "@utils/fs";
import { decodeGif } from "@utils/gif";
import { base64ToUint8Array } from "@utils/utils.base";

/** What a placement of an image shows: a BLIP of the store, or the file a linked picture names. */
type PictureSource =
  | { readonly pib: number }
  | { readonly link: string }
  | { readonly reason: string };

/** The workbook's images as the drawing group holds them, by the `imageId` a placement names. */
export type XlsPictures = (imageId: string) => PictureSource;

const EMU_PER_PIXEL = 9525;
const EMU_PER_POINT = 12700;

/** A BLIP's record type, its instance (one UID) and the `OfficeArtFBSE` `btWin32` of the format. */
const BITMAP_BLIPS = {
  png: { type: 0xf01e, instance: 0x6e0, bt: 6 },
  jpeg: { type: 0xf01d, instance: 0x46a, bt: 5 },
  tiff: { type: 0xf029, instance: 0x6e4, bt: 17 },
  dib: { type: 0xf01f, instance: 0x7a8, bt: 7 }
} as const;
const METAFILE_BLIPS = {
  emf: { type: 0xf01a, instance: 0x3d4, bt: 2 },
  wmf: { type: 0xf01b, instance: 0x216, bt: 3 },
  pict: { type: 0xf01c, instance: 0x542, bt: 4 }
} as const;

/**
 * The workbook's images, put in the BLIP store of `drawings` as the sheets use them: one entry an image however many
 * placements show it, its reference count the number of them. `imagesOf` gives the images a sheet shows in the drawing
 * whose store this is — its placed pictures by default, its header's and footer's for theirs.
 */
export async function preparePictures(
  model: WorkbookModel,
  drawings: DrawingGroup,
  imagesOf: (worksheet: WorksheetModel) => readonly string[] = worksheet =>
    placedImages(worksheet).map(placement => placement.imageId)
): Promise<XlsPictures> {
  const uses = new Map<string, number>();
  for (const worksheet of model.worksheets ?? []) {
    for (const imageId of imagesOf(worksheet)) {
      uses.set(imageId, (uses.get(imageId) ?? 0) + 1);
    }
  }
  const sources = new Map<string, PictureSource>();
  for (const [imageId, count] of uses) {
    const medium = model.media?.[Number(imageId)];
    sources.set(
      imageId,
      medium === undefined
        ? { reason: "an image the workbook does not hold" }
        : await source(medium, count, drawings)
    );
  }
  return imageId => sources.get(imageId) ?? { reason: "an image the workbook does not hold" };
}

async function source(
  medium: WorkbookMedia,
  references: number,
  drawings: DrawingGroup
): Promise<PictureSource> {
  const bytes = await mediaBytes(medium);
  if (bytes === undefined) {
    return medium.link !== undefined && medium.link !== ""
      ? { link: medium.link }
      : { reason: "an image with no data" };
  }
  const blip = blipOf(medium.extension.toLowerCase(), bytes);
  if (blip === undefined) {
    return { reason: `an image in ${medium.extension} format, which an .xls cannot hold` };
  }
  const uid = hash("md5", blip.data);
  const record = escher(blip.kind.type, 0, blip.kind.instance, concatUint8Arrays([uid, blip.body]));
  const fbse = new BinaryWriter()
    .writeUint8(blip.kind.bt)
    .writeUint8(blip.kind.bt)
    .writeBytes(uid)
    .writeUint16(0x00ff)
    .writeUint32(record.length)
    .writeUint32(references)
    .writeUint32(0) // foDelay: the BLIP is in the record
    .writeUint8(0)
    .writeUint8(0) // cbName
    .writeUint8(0)
    .writeUint8(0)
    .toUint8Array();
  return {
    pib: drawings.addBlip(escher(0xf007, 2, blip.kind.bt, concatUint8Arrays([fbse, record])))
  };
}

/** An image's BLIP: its kind, the data its UID is taken over, and the record body after the UID. */
function blipOf(
  extension: string,
  bytes: Uint8Array
):
  | {
      kind: { type: number; instance: number; bt: number };
      data: Uint8Array;
      body: Uint8Array;
    }
  | undefined {
  const bitmap = (kind: { type: number; instance: number; bt: number }, data: Uint8Array) => ({
    kind,
    data,
    // The tag byte, then the file.
    body: concatUint8Arrays([Uint8Array.of(0xff), data])
  });
  switch (extension) {
    case "png":
      return bitmap(BITMAP_BLIPS.png, bytes);
    case "jpeg":
    case "jpg":
      return bitmap(BITMAP_BLIPS.jpeg, bytes);
    case "tif":
    case "tiff":
      return bitmap(BITMAP_BLIPS.tiff, bytes);
    case "bmp":
      // A DIB BLIP is the bitmap without its 14-byte `BITMAPFILEHEADER`.
      return bytes.length > 14 && bytes[0] === 0x42 && bytes[1] === 0x4d
        ? bitmap(BITMAP_BLIPS.dib, bytes.subarray(14))
        : undefined;
    case "gif": {
      const frame = decodeGif(bytes);
      return frame === undefined
        ? undefined
        : bitmap(BITMAP_BLIPS.png, encodePng(frame.rgba, frame.width, frame.height));
    }
    case "emf":
    case "wmf":
    case "pict": {
      const kind = METAFILE_BLIPS[extension];
      const size = metafileSize(extension, bytes);
      const saved = zlibSync(bytes);
      // `OfficeArtMetafileHeader`: the size, the bounds in points, the size in EMU, the saved size, DEFLATE, no filter.
      const header = new BinaryWriter()
        .writeUint32(bytes.length)
        .writeInt32(0)
        .writeInt32(0)
        .writeInt32(Math.round(size.widthPoints))
        .writeInt32(Math.round(size.heightPoints))
        .writeInt32(Math.round(size.widthPoints * EMU_PER_POINT))
        .writeInt32(Math.round(size.heightPoints * EMU_PER_POINT))
        .writeUint32(saved.length)
        .writeUint8(0x00)
        .writeUint8(0xfe)
        .toUint8Array();
      return { kind, data: bytes, body: concatUint8Arrays([header, saved]) };
    }
    default:
      return undefined;
  }
}

/** A metafile's size in points, from its own header; nothing when it does not say. */
function metafileSize(
  extension: "emf" | "wmf" | "pict",
  bytes: Uint8Array
): { widthPoints: number; heightPoints: number } {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (extension === "emf" && bytes.length >= 40 && view.getUint32(0, true) === 1) {
    // `rclFrame`, in hundredths of a millimetre.
    const toPoints = (value: number): number => (value / 2540) * 72;
    return {
      widthPoints: toPoints(view.getInt32(32, true) - view.getInt32(24, true)),
      heightPoints: toPoints(view.getInt32(36, true) - view.getInt32(28, true))
    };
  }
  if (extension === "wmf" && bytes.length >= 22 && view.getUint32(0, true) === 0x9ac6cdd7) {
    // The placeable header's bounding box, in units of which `inch` make an inch.
    const inch = view.getUint16(14, true) || 1440;
    return {
      widthPoints: ((view.getInt16(10, true) - view.getInt16(6, true)) / inch) * 72,
      heightPoints: ((view.getInt16(12, true) - view.getInt16(8, true)) / inch) * 72
    };
  }
  if (extension === "pict") {
    // The picture's size, then its frame — top, left, bottom, right, in points, big-endian — then the version opcode
    // (`0x11`): in a `.pict` file after a 512-byte header, in a BLIP without it.
    const start = bytes[10] === 0x11 || (bytes[10] === 0x00 && bytes[11] === 0x11) ? 0 : 512;
    if (bytes.length >= start + 10) {
      return {
        widthPoints: view.getInt16(start + 8, false) - view.getInt16(start + 4, false),
        heightPoints: view.getInt16(start + 6, false) - view.getInt16(start + 2, false)
      };
    }
  }
  return { widthPoints: 0, heightPoints: 0 };
}

export async function mediaBytes(medium: WorkbookMedia): Promise<Uint8Array | undefined> {
  if (medium.buffer !== undefined) {
    return medium.buffer;
  }
  if (medium.base64 !== undefined) {
    return base64ToUint8Array(medium.base64.slice(medium.base64.indexOf(",") + 1));
  }
  if (medium.filename !== undefined) {
    return readFileBytes(medium.filename);
  }
  return undefined;
}

/** A worksheet's placed pictures, as its model holds them. */
interface PlacedImage {
  readonly imageId: string;
  readonly range?: {
    readonly tl?: Corner;
    readonly br?: Corner;
    readonly ext?: { readonly width?: number; readonly height?: number };
    readonly editAs?: string;
    readonly pos?: { readonly x: number; readonly y: number };
    readonly hyperlinks?: PlacedImage["hyperlinks"];
  };
  readonly hyperlinks?: { readonly hyperlink?: string; readonly tooltip?: string };
}

interface Corner {
  readonly nativeCol?: number;
  readonly nativeColOff?: number;
  readonly nativeRow?: number;
  readonly nativeRowOff?: number;
}

function placedImages(worksheet: WorksheetModel): PlacedImage[] {
  return ((worksheet.media ?? []) as unknown as ({ type?: string } & PlacedImage)[]).filter(
    image => image.type === "image"
  );
}

/**
 * The picture shapes of a sheet, in the order of its placements. A placement whose image cannot be written, or which
 * reaches past an `.xls` sheet's edge, is reported through `lose` and left out.
 */
export function preparePictureShapes(
  worksheet: WorksheetModel,
  pictures: XlsPictures,
  lose: (item: string) => void
): DrawingShape[] {
  const placements = placedImages(worksheet);
  if (placements.length === 0) {
    return [];
  }
  const pixels = modelSheetPixels(worksheet);
  const shapes: DrawingShape[] = [];
  placements.forEach((placement, index) => {
    const picture = pictures(placement.imageId);
    if ("reason" in picture) {
      lose(`picture ${index + 1}: ${picture.reason}`);
      return;
    }
    const anchor = shapeAnchor(placement, pixels);
    if (anchor === undefined) {
      lose(`picture ${index + 1}: placed beyond the edge of an .xls sheet`);
      return;
    }
    shapes.push({
      shapeType: 75,
      properties: pictureProperties(
        picture,
        `Picture ${shapes.length + 1}`,
        placement.hyperlinks ?? placement.range?.hyperlinks
      ),
      anchor,
      obj: id =>
        concatUint8Arrays([
          ftCmo(0x08, id, 0x6011), // fLocked | fPrint | fAutoFill | fAutoLine, as Excel writes a picture
          // `FtCf`: no particular clipboard format. `FtPioGrbit`: none of the flags. `FtEnd`.
          new BinaryWriter().writeUint16(0x0007).writeUint16(2).writeUint16(0xffff).toUint8Array(),
          new BinaryWriter().writeUint16(0x0008).writeUint16(2).writeUint16(0).toUint8Array(),
          new BinaryWriter().writeUint16(0).writeUint16(0).toUint8Array()
        ])
    });
  });
  return shapes;
}

/**
 * The shape's `OfficeArtFOPT`, Excel's eight properties for a picture — with `pibName` for a linked one — and for a
 * picture with a hyperlink, `pihlShape` and the button flags Excel sets with it, and the screen tip in an
 * `OfficeArtTertiaryFOPT`.
 */
function pictureProperties(
  source: { pib: number } | { link: string },
  name: string,
  hyperlinks: PlacedImage["hyperlinks"]
): Uint8Array {
  const target = hyperlinks?.hyperlink;
  const linked = target !== undefined && target !== "";
  const utf16 = (text: string): Uint8Array => {
    const out = new BinaryWriter();
    for (const character of text) {
      out.writeUint16(character.charCodeAt(0));
    }
    return out.writeUint16(0).toUint8Array();
  };
  const simple: [number, number][] = [
    [0x007f, 0x01fb0080], // the protection flags Excel sets
    [0x013f, 0x00060000], // the picture flags
    [0x01bf, linked ? 0x00110001 : 0x00100000], // no fill; clickable over all of it when it is a link
    [0x01ff, 0x00080000], // no line
    [0x033f, 0x00180010], // the shape flags
    [0x03bf, linked ? 0x000a0008 : 0x00020000] // the group flags; a button when it is a link
  ];
  const complex: [number, Uint8Array][] = [[0x0380, utf16(name)]];
  if (linked) {
    complex.push([0x0382, hyperlinkObject(linkDestination(target), undefined)]);
  }
  if ("pib" in source) {
    simple.push([0x4104, source.pib]);
  } else {
    // `pibFlags`: a file, not saved with the workbook, linked — as Excel writes a linked picture.
    simple.push([0x0106, 0x0d]);
    complex.push([0x0105, utf16(source.link)]);
  }
  const entries = [
    ...simple.map(([id, value]) => ({ id, value, data: undefined as Uint8Array | undefined })),
    ...complex.map(([id, data]) => ({ id: id | 0x8000, value: data.length, data }))
  ].sort((left, right) => (left.id & 0x3fff) - (right.id & 0x3fff));
  const body = new BinaryWriter();
  for (const entry of entries) {
    body.writeUint16(entry.id).writeUint32(entry.value >>> 0);
  }
  for (const entry of entries) {
    if (entry.data !== undefined) {
      body.writeBytes(entry.data);
    }
  }
  const primary = escher(0xf00b, 3, entries.length, body.toUint8Array());
  const tooltip = hyperlinks?.tooltip;
  if (!linked || tooltip === undefined || tooltip === "") {
    return primary;
  }
  // `wzTooltip`, complex, in the tertiary property table, as Excel keeps it.
  const tip = utf16(tooltip);
  const tertiary = new BinaryWriter().writeUint16(0x838d).writeUint32(tip.length).writeBytes(tip);
  return concatUint8Arrays([primary, escher(0xf122, 3, 1, tertiary.toUint8Array())]);
}

/**
 * Where a picture's hyperlink goes: `#` and a place in this workbook; a URL, whose own `#fragment` stays part of it;
 * or a file, with a place in it after `#`.
 */
function linkDestination(hyperlink: string): LinkDestination {
  if (hyperlink.startsWith("#")) {
    return { location: hyperlink.slice(1) };
  }
  const hash = hyperlink.indexOf("#");
  if (/^[a-z][a-z0-9+.-]*:/i.test(hyperlink) && !/^[a-z]:[\\/]/i.test(hyperlink)) {
    return { resource: hyperlink };
  }
  return hash < 0
    ? { resource: hyperlink }
    : { resource: hyperlink.slice(0, hash), location: hyperlink.slice(hash + 1) };
}

/**
 * A placement's `OfficeArtClientAnchorSheet`: its corners' cells, with the EMU offsets as 1/1024 of the column's and
 * 1/256 of the row's width in pixels, and `fMove` / `fSize` for how it moves with its cells (`oneCell` moves but is
 * not resized, `absolute` does neither) — as the reader reads them back.
 */
function shapeAnchor(
  placement: PlacedImage,
  pixels: SheetPixels
): DrawingShape["anchor"] | undefined {
  const range = placement.range;
  if (range === undefined) {
    return undefined;
  }
  const flags = range.editAs === "absolute" ? 0x03 : range.editAs === "oneCell" ? 0x02 : 0x00;
  const column = (index: number): number => pixels.column(index);
  const row = (index: number): number => pixels.row(index);
  // An absolute position is in pixels from the sheet's corner.
  const tl: CellPoint =
    range.pos !== undefined
      ? point(
          along(0, range.pos.x, 1024, column, BIFF8_MAX_COLUMNS),
          along(0, range.pos.y, 256, row, BIFF8_MAX_ROWS)
        )
      : fromCorner(range.tl, pixels);
  let br: CellPoint;
  if (range.br !== undefined && range.pos === undefined) {
    br = fromCorner(range.br, pixels);
  } else if (range.ext?.width !== undefined && range.ext.height !== undefined) {
    // The extent is in pixels, from the top-left corner.
    br = point(
      along(
        tl.col,
        (tl.dx / 1024) * column(tl.col) + range.ext.width,
        1024,
        column,
        BIFF8_MAX_COLUMNS
      ),
      along(tl.row, (tl.dy / 256) * row(tl.row) + range.ext.height, 256, row, BIFF8_MAX_ROWS)
    );
  } else {
    return undefined;
  }
  if (br.col >= BIFF8_MAX_COLUMNS || br.row >= BIFF8_MAX_ROWS) {
    return undefined;
  }
  return {
    flags,
    col1: tl.col,
    dx1: tl.dx,
    row1: tl.row,
    dy1: tl.dy,
    col2: br.col,
    dx2: br.dx,
    row2: br.row,
    dy2: br.dy
  };
}

/** A point on the sheet: zero-based cells, offsets in 1/1024 of the column and 1/256 of the row. */
interface CellPoint {
  readonly col: number;
  readonly dx: number;
  readonly row: number;
  readonly dy: number;
}

function point(
  x: { cell: number; offset: number },
  y: { cell: number; offset: number }
): CellPoint {
  return { col: x.cell, dx: x.offset, row: y.cell, dy: y.offset };
}

function fromCorner(corner: Corner | undefined, pixels: SheetPixels): CellPoint {
  const col = corner?.nativeCol ?? 0;
  const row = corner?.nativeRow ?? 0;
  const fraction = (offset: number, size: number, scale: number): number =>
    size <= 0 ? 0 : Math.min(scale - 1, Math.max(0, Math.round((offset / size) * scale)));
  return {
    col,
    dx: fraction((corner?.nativeColOff ?? 0) / EMU_PER_PIXEL, pixels.column(col), 1024),
    row,
    dy: fraction((corner?.nativeRowOff ?? 0) / EMU_PER_PIXEL, pixels.row(row), 256)
  };
}

/** The cell `length` pixels from the start of cell `from` ends in, and the offset in it in 1/`scale` of the cell. */
function along(
  from: number,
  length: number,
  scale: number,
  size: (index: number) => number,
  limit: number
): { cell: number; offset: number } {
  let remaining = length;
  let at = from;
  while (at < limit - 1 && remaining >= size(at)) {
    remaining -= size(at);
    at++;
  }
  const own = size(at);
  return {
    cell: at,
    offset: own <= 0 ? 0 : Math.min(scale - 1, Math.round((remaining / own) * scale))
  };
}
