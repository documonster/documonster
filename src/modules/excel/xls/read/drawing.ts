/**
 * Pictures ([MS-ODRAW] OfficeArt, as [MS-XLS] 2.4.168 `MsoDrawingGroup` and 2.4.169 `MsoDrawing` carry it): the
 * workbook's BLIP store, and the picture shapes of a sheet's drawing with their cell anchors. A header's or footer's
 * pictures are a second OfficeArt drawing beside it, in `HFPicture` records, with a BLIP store of their own.
 *
 * A sheet's drawing is one OfficeArt stream cut into `MsoDrawing` records, with an `Obj` (and for a note a `TxO`)
 * between the pieces; the pieces are joined before the stream is walked. Only pictures are read — a shape, a text box
 * or a control has no counterpart in the model's images and is reported by the sheet reader.
 */

import { unzlibSync } from "@archive/compression/compress";
import type { NoteAnchor } from "@excel/utils/note-geometry";
import { BiffCursor } from "@excel/xls/biff/reader";
import { dibToPng } from "@excel/xls/read/dib";
import { readHyperlinkObject, type XlsHyperlinkObject } from "@excel/xls/read/hyperlink-object";
import { concatUint8Arrays } from "@utils/binary";

/** One picture of the BLIP store, by its 1-based position. */
export interface XlsBlip {
  /** The extension its part is named with: one the model's images take, or a metafile's or a TIFF's, as XLSX keeps. */
  readonly extension: "png" | "jpeg" | "emf" | "wmf" | "pict" | "tiff";
  readonly data: Uint8Array;
}

/** A picture shape: the BLIP it shows and the cells its corners sit in, as fractional zero-based columns and rows. */
export interface XlsReadPicture {
  /** The 1-based BLIP it shows; 0 for a picture that is only a link. */
  readonly blip: number;
  /** The file or URL a linked picture shows (`pibName`, with `pibFlags`' `msoblipflagLinkToFile`). */
  readonly link?: string;
  /** Where a click on it goes (`pihlShape`), and its screen tip (`wzTooltip`). */
  readonly hyperlink?: XlsHyperlinkObject & { readonly tooltip?: string };
  /** The cells its corners sit in, with offsets in 1/1024 of a column and 1/256 of a row. */
  readonly anchor: NoteAnchor;
  readonly editAs?: "oneCell" | "absolute";
}

interface OfficeArtRecord {
  readonly instance: number;
  readonly type: number;
  readonly start: number;
  readonly end: number;
}

function* children(bytes: Uint8Array, start: number, end: number): Generator<OfficeArtRecord> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = start;
  while (at + 8 <= end) {
    const verInst = view.getUint16(at, true);
    const type = view.getUint16(at + 2, true);
    const length = view.getUint32(at + 4, true);
    const bodyEnd = Math.min(end, at + 8 + length);
    yield { instance: verInst >>> 4, type, start: at + 8, end: bodyEnd };
    at = bodyEnd;
  }
}

/**
 * BLIP record types with the instances that carry a second 16-byte UID ([MS-ODRAW] 2.2.23–2.2.31). A bitmap BLIP's
 * UIDs are followed by a tag byte and the file; a metafile's by an `OfficeArtMetafileHeader` and the file, usually
 * DEFLATE-compressed. A DIB is a bitmap without a file header, which the model holds as a PNG.
 */
const BITMAP_BLIPS: ReadonlyMap<
  number,
  { extension: XlsBlip["extension"] | "dib"; twoUids: number }
> = new Map([
  [0xf01d, { extension: "jpeg", twoUids: 0x46b }],
  [0xf02a, { extension: "jpeg", twoUids: 0x6e3 }],
  [0xf01e, { extension: "png", twoUids: 0x6e1 }],
  [0xf029, { extension: "tiff", twoUids: 0x6e5 }],
  [0xf01f, { extension: "dib", twoUids: 0x7a9 }]
]);
const METAFILE_BLIPS: ReadonlyMap<number, { extension: XlsBlip["extension"]; twoUids: number }> =
  new Map([
    [0xf01a, { extension: "emf", twoUids: 0x3d5 }],
    [0xf01b, { extension: "wmf", twoUids: 0x217 }],
    [0xf01c, { extension: "pict", twoUids: 0x543 }]
  ]);

/** `OfficeArtMetafileHeader` ([MS-ODRAW] 2.2.31): 34 bytes; `compression` 0 is DEFLATE, 0xFE none. */
const METAFILE_HEADER = 34;
const COMPRESSION_NONE = 0xfe;

/**
 * The BLIP store of the workbook's `MsoDrawingGroup` records, joined. An entry this reader cannot hand to the model —
 * one kept outside the stream, or one whose data does not decode — is `undefined` in its place, so the 1-based indexes
 * the shapes use stay right.
 */
export function readBlipStore(group: Uint8Array): (XlsBlip | undefined)[] {
  const blips: (XlsBlip | undefined)[] = [];
  for (const container of children(group, 0, group.length)) {
    if (container.type !== 0xf000) {
      continue;
    }
    for (const store of children(group, container.start, container.end)) {
      if (store.type !== 0xf001) {
        continue;
      }
      for (const entry of children(group, store.start, store.end)) {
        if (entry.type !== 0xf007) {
          blips.push(undefined);
          continue;
        }
        // `OfficeArtFBSE`: 36 bytes, then the name (`cbName` bytes), then the BLIP itself.
        const nameLength = group[entry.start + 33];
        const blipStart = entry.start + 36 + nameLength;
        const [blip] = children(group, blipStart, entry.end);
        blips.push(blip === undefined ? undefined : bitmapOf(group, blip));
      }
    }
  }
  return blips;
}

function bitmapOf(bytes: Uint8Array, blip: OfficeArtRecord): XlsBlip | undefined {
  const metafile = METAFILE_BLIPS.get(blip.type);
  if (metafile !== undefined) {
    return metafileOf(bytes, blip, metafile);
  }
  const kind = BITMAP_BLIPS.get(blip.type);
  if (kind === undefined) {
    return undefined;
  }
  const header = (blip.instance === kind.twoUids ? 32 : 16) + 1;
  const data = bytes.slice(blip.start + header, blip.end);
  if (kind.extension === "dib") {
    const png = dibToPng(data);
    return png === undefined ? undefined : { extension: "png", data: png };
  }
  return { extension: kind.extension, data };
}

/** A metafile BLIP's file: Excel stores it whole — a WMF with its placeable header — and DEFLATEs it. */
function metafileOf(
  bytes: Uint8Array,
  blip: OfficeArtRecord,
  kind: { extension: XlsBlip["extension"]; twoUids: number }
): XlsBlip | undefined {
  const at = blip.start + (blip.instance === kind.twoUids ? 32 : 16);
  if (at + METAFILE_HEADER > blip.end) {
    return undefined;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const size = view.getUint32(at, true);
  const saved = view.getUint32(at + 28, true);
  const compression = bytes[at + 32];
  const data = bytes.subarray(
    at + METAFILE_HEADER,
    Math.min(blip.end, at + METAFILE_HEADER + saved)
  );
  if (compression === COMPRESSION_NONE) {
    return { extension: kind.extension, data: data.slice() };
  }
  try {
    const file = unzlibSync(data, { maxOutputLength: size });
    return file.length === size ? { extension: kind.extension, data: file } : undefined;
  } catch {
    return undefined;
  }
}

/** The picture shapes of a sheet's drawing (its `MsoDrawing` records, joined), in drawing order. */
export function readDrawingPictures(drawing: Uint8Array): XlsReadPicture[] {
  const pictures: XlsReadPicture[] = [];
  const view = new DataView(drawing.buffer, drawing.byteOffset, drawing.byteLength);
  const walk = (start: number, end: number): void => {
    for (const record of children(drawing, start, end)) {
      if (record.type === 0xf002 || record.type === 0xf003) {
        walk(record.start, record.end);
      } else if (record.type === 0xf004) {
        const picture = readShape(drawing, view, record);
        if (picture !== undefined) {
          pictures.push(picture);
        }
      }
    }
  };
  walk(0, drawing.length);
  return pictures;
}

function readShape(
  bytes: Uint8Array,
  view: DataView,
  container: OfficeArtRecord
): XlsReadPicture | undefined {
  let blip: number | undefined;
  let linkName: string | undefined;
  let linkFlags = 0;
  let hyperlink: XlsHyperlinkObject | undefined;
  let tooltip: string | undefined;
  let anchor: XlsReadPicture | undefined;
  for (const record of children(bytes, container.start, container.end)) {
    if (record.type === 0xf00b || record.type === 0xf122) {
      // `OfficeArtFOPT`: `instance` six-byte entries — `pib` (0x0104) is the 1-based BLIP index, `pibName` (0x0105) a
      // complex property, `pibFlags` (0x0106) — then the complex properties' data, in their order.
      let complex = record.start + record.instance * 6;
      for (let index = 0; index < record.instance; index++) {
        const at = record.start + index * 6;
        if (at + 6 > record.end) {
          break;
        }
        const id = view.getUint16(at, true);
        const value = view.getUint32(at + 2, true);
        const property = id & 0x3fff;
        if ((id & 0x8000) !== 0) {
          if (property === 0x0105 && complex + value <= record.end) {
            linkName = utf16(bytes, complex, value);
          } else if (property === 0x0382 && value > 16 && complex + value <= record.end) {
            // `pihlShape`: a `Hyperlink Object` after its CLSID.
            try {
              hyperlink = readHyperlinkObject(
                BiffCursor.of(bytes.subarray(complex + 16, complex + value), "pihlShape")
              );
            } catch {
              hyperlink = undefined;
            }
          } else if (property === 0x038d && complex + value <= record.end) {
            tooltip = utf16(bytes, complex, value);
          }
          complex += value;
        } else if (property === 0x0104) {
          blip = value;
        } else if (property === 0x0106) {
          linkFlags = value;
        }
      }
    } else if (record.type === 0xf010 && record.end - record.start >= 18) {
      // `OfficeArtClientAnchorSheet` ([MS-XLS] 2.5.193): offsets in 1/1024 of a column, 1/256 of a row.
      const u16 = (offset: number): number => view.getUint16(record.start + offset, true);
      const flags = u16(0);
      anchor = {
        blip: 0,
        anchor: {
          col1: u16(2),
          dx1: u16(4),
          row1: u16(6),
          dy1: u16(8),
          col2: u16(10),
          dx2: u16(12),
          row2: u16(14),
          dy2: u16(16)
        },
        // `fMove`: the shape does not move with its cells; `fSize`: it moves but is not resized.
        ...((flags & 0x01) !== 0
          ? { editAs: "absolute" as const }
          : (flags & 0x02) !== 0
            ? { editAs: "oneCell" as const }
            : {})
      };
    }
  }
  if (anchor === undefined) {
    return undefined;
  }
  const clicked =
    hyperlink === undefined
      ? {}
      : {
          hyperlink: {
            ...hyperlink,
            ...(tooltip === undefined || tooltip === "" ? {} : { tooltip })
          }
        };
  if (blip !== undefined) {
    return { ...anchor, blip, ...clicked };
  }
  // `msoblipflagLinkToFile`: the picture is the file its name gives, which the workbook does not keep.
  return linkName !== undefined && linkName !== "" && (linkFlags & 0x08) !== 0
    ? { ...anchor, blip: 0, link: linkName, ...clicked }
    : undefined;
}

/** A complex property's text: UTF-16LE, ended by a null. */
function utf16(bytes: Uint8Array, start: number, length: number): string {
  let text = "";
  for (let at = start; at + 1 < start + length; at += 2) {
    const code = bytes[at]! | (bytes[at + 1]! << 8);
    if (code === 0) {
      break;
    }
    text += String.fromCharCode(code);
  }
  return text;
}

/**
 * The cell anchor of every shape in a sheet's drawing that has an `Obj` (an `OfficeArtClientData`), in drawing order —
 * which is the order of the `Obj` records between the pieces, so the n-th entry belongs to the n-th `Obj`. `undefined`
 * for a shape anchored some other way.
 */
export function readDrawingObjectAnchors(drawing: Uint8Array): (NoteAnchor | undefined)[] {
  const anchors: (NoteAnchor | undefined)[] = [];
  const view = new DataView(drawing.buffer, drawing.byteOffset, drawing.byteLength);
  const walk = (start: number, end: number): void => {
    for (const record of children(drawing, start, end)) {
      if (record.type === 0xf002 || record.type === 0xf003) {
        walk(record.start, record.end);
      } else if (record.type === 0xf004) {
        let anchor: NoteAnchor | undefined;
        let hasObject = false;
        for (const child of children(drawing, record.start, record.end)) {
          if (child.type === 0xf011) {
            hasObject = true;
          } else if (child.type === 0xf010 && child.end - child.start >= 18) {
            const u16 = (offset: number): number => view.getUint16(child.start + offset, true);
            anchor = {
              col1: u16(2),
              dx1: u16(4),
              row1: u16(6),
              dy1: u16(8),
              col2: u16(10),
              dx2: u16(12),
              row2: u16(14),
              dy2: u16(16)
            };
          }
        }
        if (hasObject) {
          anchors.push(anchor);
        }
      }
    }
  };
  walk(0, drawing.length);
  return anchors;
}

/** A header or footer picture: the BLIP it shows, the shape name that gives its section, its size in points. */
export interface XlsHeaderPicture {
  /** The 1-based BLIP it shows, an index into the header/footer drawing group's store. */
  readonly blip: number;
  /** `wzName`: `LH` … `RF`, with `EVEN` or `FIRST` after it for the even pages' or the first page's. */
  readonly name: string;
  readonly width: number;
  readonly height: number;
}

/**
 * The OfficeArt stream an `HFPicture` record ([MS-XLS] 2.4.138) carries: its body after the `FrtHeader` and the
 * flags — 14 bytes. Excel cuts a long stream into several `HFPicture` records, each with its own header, every one
 * but the last saying so with `fContinue`.
 */
export function headerFooterPictureBody(fragments: readonly Uint8Array[]): Uint8Array {
  const [first = new Uint8Array(0), ...rest] = fragments;
  return concatUint8Arrays([first.subarray(14), ...rest]);
}

/**
 * What an `HFPicture` holds, by its flags: a sheet's header/footer drawing (`fIsDrawing`) or the workbook's
 * header/footer group (`fIsDrawingGroup`). A record continuing the one before it (`fContinue`) that says neither holds
 * more of what that one did — `previous`, the kind of the `HFPicture` before it.
 */
export function headerFooterPictureKind(
  fragments: readonly Uint8Array[],
  previous?: "drawing" | "group"
): "drawing" | "group" | undefined {
  const flags = fragments[0]?.[12] ?? 0;
  return (flags & 0x01) !== 0
    ? "drawing"
    : (flags & 0x02) !== 0
      ? "group"
      : (flags & 0x04) !== 0
        ? previous
        : undefined;
}

/**
 * The pictures of a sheet's header/footer drawing (its `HFPicture` records, joined): each shape's `pib`, its `wzName`
 * (0x0380) and its `OfficeArtClientAnchorHF` — the picture's width and height in points.
 */
export function readHeaderFooterPictures(drawing: Uint8Array): XlsHeaderPicture[] {
  const pictures: XlsHeaderPicture[] = [];
  const view = new DataView(drawing.buffer, drawing.byteOffset, drawing.byteLength);
  const walk = (start: number, end: number): void => {
    for (const record of children(drawing, start, end)) {
      if (record.type === 0xf002 || record.type === 0xf003) {
        walk(record.start, record.end);
        continue;
      }
      if (record.type !== 0xf004) {
        continue;
      }
      let blip: number | undefined;
      let name: string | undefined;
      let size: { width: number; height: number } | undefined;
      for (const child of children(drawing, record.start, record.end)) {
        if (child.type === 0xf00b || child.type === 0xf122) {
          let complex = child.start + child.instance * 6;
          for (let index = 0; index < child.instance; index++) {
            const at = child.start + index * 6;
            if (at + 6 > child.end) {
              break;
            }
            const id = view.getUint16(at, true);
            const value = view.getUint32(at + 2, true);
            const property = id & 0x3fff;
            if ((id & 0x8000) !== 0) {
              if (property === 0x0380 && complex + value <= child.end) {
                name = utf16(drawing, complex, value);
              }
              complex += value;
            } else if (property === 0x0104) {
              blip = value;
            }
          }
        } else if (child.type === 0xf010 && child.end - child.start >= 8) {
          size = {
            width: view.getInt32(child.start, true),
            height: view.getInt32(child.start + 4, true)
          };
        }
      }
      if (blip !== undefined && name !== undefined && size !== undefined) {
        pictures.push({ blip, name, ...size });
      }
    }
  };
  walk(0, drawing.length);
  return pictures;
}
