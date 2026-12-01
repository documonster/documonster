/**
 * Pictures ([MS-ODRAW] OfficeArt, as [MS-XLS] 2.4.168 `MsoDrawingGroup` and 2.4.169 `MsoDrawing` carry it): the
 * workbook's BLIP store, and the picture shapes of a sheet's drawing with their cell anchors.
 *
 * A sheet's drawing is one OfficeArt stream cut into `MsoDrawing` records, with an `Obj` (and for a note a `TxO`)
 * between the pieces; the pieces are joined before the stream is walked. Only pictures are read — a shape, a text box
 * or a control has no counterpart in the model's images and is reported by the sheet reader.
 */

import type { NoteAnchor } from "@excel/xls/biff/note-geometry";

/** One picture of the BLIP store, by its 1-based position. */
export interface XlsBlip {
  readonly extension: "png" | "jpeg";
  readonly data: Uint8Array;
}

/** A picture shape: the BLIP it shows and the cells its corners sit in, as fractional zero-based columns and rows. */
export interface XlsReadPicture {
  readonly blip: number;
  readonly tl: { readonly col: number; readonly row: number };
  readonly br: { readonly col: number; readonly row: number };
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

/** BLIP record types with the instances that carry a second 16-byte UID ([MS-ODRAW] 2.2.23–2.2.31). */
const BITMAP_BLIPS: ReadonlyMap<number, { extension: XlsBlip["extension"]; twoUids: number }> =
  new Map([
    [0xf01d, { extension: "jpeg", twoUids: 0x46b }],
    [0xf02a, { extension: "jpeg", twoUids: 0x6e3 }],
    [0xf01e, { extension: "png", twoUids: 0x6e1 }]
  ]);

/**
 * The BLIP store of the workbook's `MsoDrawingGroup` records, joined. An entry this reader cannot hand to the model —
 * a metafile, a DIB, a TIFF, or one kept outside the stream — is `undefined` in its place, so the 1-based indexes the
 * shapes use stay right.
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
  const kind = BITMAP_BLIPS.get(blip.type);
  if (kind === undefined) {
    return undefined;
  }
  const header = (blip.instance === kind.twoUids ? 32 : 16) + 1;
  return { extension: kind.extension, data: bytes.slice(blip.start + header, blip.end) };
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
  let anchor: XlsReadPicture | undefined;
  for (const record of children(bytes, container.start, container.end)) {
    if (record.type === 0xf00b || record.type === 0xf122) {
      // `OfficeArtFOPT`: `instance` six-byte entries; `pib` (0x0104) is the 1-based BLIP index.
      for (let index = 0; index < record.instance; index++) {
        const at = record.start + index * 6;
        if (at + 6 > record.end) {
          break;
        }
        if ((view.getUint16(at, true) & 0x3fff) === 0x0104) {
          blip = view.getUint32(at + 2, true);
        }
      }
    } else if (record.type === 0xf010 && record.end - record.start >= 18) {
      // `OfficeArtClientAnchorSheet` ([MS-XLS] 2.5.193): offsets in 1/1024 of a column, 1/256 of a row.
      const u16 = (offset: number): number => view.getUint16(record.start + offset, true);
      const flags = u16(0);
      anchor = {
        blip: 0,
        tl: { col: u16(2) + u16(4) / 1024, row: u16(6) + u16(8) / 256 },
        br: { col: u16(10) + u16(12) / 1024, row: u16(14) + u16(16) / 256 },
        // `fMove`: the shape does not move with its cells; `fSize`: it moves but is not resized.
        ...((flags & 0x01) !== 0
          ? { editAs: "absolute" as const }
          : (flags & 0x02) !== 0
            ? { editAs: "oneCell" as const }
            : {})
      };
    }
  }
  return blip === undefined || anchor === undefined ? undefined : { ...anchor, blip };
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
