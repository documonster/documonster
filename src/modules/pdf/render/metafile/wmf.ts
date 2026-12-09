/**
 * A WMF ([MS-WMF]) read into a {@link MetafilePicture}: its records played into the GDI device context of `gdi.ts`.
 *
 * A WMF has no reference device. What it draws is the box its placeable header gives (`left`, `top`, `right`,
 * `bottom` in logical units), or — a file without one — the window its first records set, or — one that sets none —
 * the box round what it draws; the device units of the picture are those logical units, as a host playing the file
 * into that box maps them.
 *
 * Not read: the device-dependent bitmaps of the Windows 2.0 `BitBlt` and `StretchBlt` records, which predate DIBs, and
 * flood fills, which need the pixels already drawn.
 */

import type { DrawPoint } from "@draw/types";
import {
  averageColor,
  cropDib,
  dibIsBottomUp,
  fieldView,
  type FieldView
} from "@pdf/render/metafile/bitmap";
import {
  ansiAdvances,
  colorRef,
  decodeAnsi,
  GdiPlayer,
  penCap,
  penJoin,
  SRCCOPY,
  type GdiObject
} from "@pdf/render/metafile/gdi";
import type { MetafileMark, MetafilePicture } from "@pdf/render/metafile/picture";
import { decodeDib } from "@utils/dib";

const PLACEABLE_KEY = 0x9ac6cdd7;

/** Whether `bytes` starts as a WMF does: a placeable header, or a `META_HEADER` for a memory or disk metafile. */
export function isWmf(bytes: Uint8Array): boolean {
  if (bytes.length < 18) {
    return false;
  }
  const view = fieldView(bytes);
  if (view.getUint32(0, true) === PLACEABLE_KEY) {
    return true;
  }
  const type = view.getUint16(0, true);
  return (type === 1 || type === 2) && view.getUint16(2, true) === 9;
}

interface Region {
  readonly kind: "region";
  readonly rects: readonly { left: number; top: number; right: number; bottom: number }[];
}

/** The picture a WMF draws, or `undefined` when `bytes` is not one this reads. */
export function readWmf(bytes: Uint8Array): MetafilePicture | undefined {
  if (!isWmf(bytes)) {
    return undefined;
  }
  const view = fieldView(bytes);
  const i16 = (at: number): number => view.getInt16(at, true);
  const u16 = (at: number): number => view.getUint16(at, true);
  const u32 = (at: number): number => view.getUint32(at, true);
  let start = 0;
  let frame: { x: number; y: number; width: number; height: number } | undefined;
  let unitsPerInch = 1440;
  if (u32(0) === PLACEABLE_KEY) {
    const [left, top, right, bottom] = [i16(6), i16(8), i16(10), i16(12)];
    unitsPerInch = u16(14) || 1440;
    frame = {
      x: Math.min(left, right),
      y: Math.min(top, bottom),
      width: Math.abs(right - left),
      height: Math.abs(bottom - top)
    };
    start = 22;
  }
  const headerWords = u16(start + 2);
  const records = start + headerWords * 2;
  frame ??= windowOf(view, records, bytes.length);
  if (frame !== undefined && (frame.width === 0 || frame.height === 0)) {
    frame = undefined;
  }
  const gdi = new GdiPlayer({ x: unitsPerInch / 25.4, y: unitsPerInch / 25.4 });
  if (frame !== undefined) {
    // The box is the device: logical units map onto it one to one until a record moves the window.
    gdi.setMapMode(8);
    gdi.setWindowOrg(frame.x, frame.y);
    gdi.setWindowExt(frame.width, frame.height);
    gdi.setViewportOrg(frame.x, frame.y);
    gdi.setViewportExt(frame.width, frame.height);
  }

  // The object table, as big as the header says (`NumberOfObjects`); an object takes its lowest free slot, as GDI's.
  const objects: (GdiObject | Region | undefined)[] = Array.from({ length: u16(start + 10) });
  let lowestFree = 0;
  const store = (object: GdiObject | Region): void => {
    while (lowestFree < objects.length && objects[lowestFree] !== undefined) {
      lowestFree++;
    }
    objects[lowestFree] = object;
    lowestFree++;
  };

  let at = records;
  while (at + 6 <= bytes.length) {
    const words = u32(at);
    const fn = u16(at + 4);
    if (words < 3 || at + words * 2 > bytes.length) {
      break;
    }
    const p = at + 6;
    const end = at + words * 2;
    const param = (index: number): number => i16(p + index * 2);
    const point = (offset: number): DrawPoint => ({ x: i16(offset), y: i16(offset + 2) });
    switch (fn) {
      case 0x0000:
        at = bytes.length;
        continue;
      case 0x0201:
        gdi.setBkColor(colorRef(u32(p)));
        break;
      case 0x0102:
        gdi.setBkMode(u16(p));
        break;
      case 0x0103:
        gdi.setMapMode(u16(p));
        break;
      case 0x0106:
        gdi.setPolyFillMode(u16(p));
        break;
      case 0x0209:
        gdi.setTextColor(colorRef(u32(p)));
        break;
      case 0x012e:
        gdi.setTextAlign(u16(p));
        break;
      case 0x020b:
        gdi.setWindowOrg(param(1), param(0));
        break;
      case 0x020c:
        gdi.setWindowExt(param(1), param(0));
        break;
      case 0x020d:
        gdi.setViewportOrg(param(1), param(0));
        break;
      case 0x020e:
        gdi.setViewportExt(param(1), param(0));
        break;
      case 0x020f:
        gdi.offsetWindowOrg(param(1), param(0));
        break;
      case 0x0211:
        gdi.offsetViewportOrg(param(1), param(0));
        break;
      case 0x0410:
        gdi.scaleWindowExt(param(3), param(2), param(1), param(0));
        break;
      case 0x0412:
        gdi.scaleViewportExt(param(3), param(2), param(1), param(0));
        break;
      case 0x001e:
        gdi.saveDc();
        break;
      case 0x0127:
        gdi.restoreDc(param(0));
        break;
      case 0x0214:
        gdi.moveTo(param(1), param(0));
        break;
      case 0x0213:
        gdi.lineTo(param(1), param(0));
        break;
      case 0x0415:
        gdi.excludeClipRect(param(3), param(2), param(1), param(0));
        break;
      case 0x0416:
        gdi.intersectClipRect(param(3), param(2), param(1), param(0));
        break;
      case 0x041b:
        gdi.rectangle(param(3), param(2), param(1), param(0));
        break;
      case 0x0418:
        gdi.ellipse(param(3), param(2), param(1), param(0));
        break;
      case 0x061c:
        gdi.roundRect(param(5), param(4), param(3), param(2), param(1), param(0));
        break;
      case 0x0817:
      case 0x081a:
      case 0x0830:
        gdi.arc(
          { left: param(7), top: param(6), right: param(5), bottom: param(4) },
          { x: param(3), y: param(2) },
          { x: param(1), y: param(0) },
          fn === 0x0817 ? "arc" : fn === 0x081a ? "pie" : "chord"
        );
        break;
      case 0x0324:
      case 0x0325: {
        const count = u16(p);
        gdi.poly(
          Array.from(
            { length: Math.min(count, Math.max(0, Math.floor((end - p - 2) / 4))) },
            (_, index) => point(p + 2 + index * 4)
          ),
          fn === 0x0324
        );
        break;
      }
      case 0x0538: {
        // No more polygons, nor points in one, than the record has room for.
        const polygons = Math.min(u16(p), Math.max(0, Math.floor((end - p - 2) / 2)));
        const counts = Array.from({ length: polygons }, (_, index) => u16(p + 2 + index * 2));
        let offset = p + 2 + polygons * 2;
        const figures: DrawPoint[][] = [];
        for (const count of counts) {
          const length = Math.min(count, Math.max(0, Math.floor((end - offset) / 4)));
          figures.push(Array.from({ length }, (_, index) => point(offset + index * 4)));
          offset += length * 4;
        }
        gdi.polyPoly(figures, true);
        break;
      }
      case 0x061d:
        // PatBlt: rop, height, width, y, x.
        gdi.fillBox(param(5), param(4), param(3), param(2), u32(p));
        break;
      case 0x0521: {
        // TextOut: the count, the string padded to a word, y, x.
        const count = u16(p);
        const textAt = p + 2;
        const after = textAt + count + (count % 2);
        gdi.text(
          i16(after + 2),
          i16(after),
          decodeAnsi(bytes.subarray(textAt, textAt + count), gdi.currentFont.charset),
          {}
        );
        break;
      }
      case 0x0a32: {
        // ExtTextOut: y, x, count, options, the rectangle when clipped or opaque, the string padded to a word, dx.
        const y = param(0);
        const x = param(1);
        const count = u16(p + 4);
        const options = u16(p + 6);
        let textAt = p + 8;
        let rect: { left: number; top: number; right: number; bottom: number } | undefined;
        if ((options & 0x0006) !== 0 && textAt + 8 <= end) {
          rect = {
            left: i16(textAt),
            top: i16(textAt + 2),
            right: i16(textAt + 4),
            bottom: i16(textAt + 6)
          };
          textAt += 8;
        }
        const ansi = bytes.subarray(textAt, Math.min(end, textAt + count));
        const charset = gdi.currentFont.charset;
        const text = decodeAnsi(ansi, charset);
        // ETO_PDY (0x2000): each character's dx followed by its dy.
        const pdy = (options & 0x2000) !== 0;
        const stride = pdy ? 4 : 2;
        const dxAt = textAt + count + (count % 2);
        const spacing = dxAt + count * stride <= end;
        // One value a byte: a double-byte character's two are one.
        const dx = spacing
          ? ansiAdvances(
              ansi,
              charset,
              Array.from({ length: count }, (_, index) => i16(dxAt + index * stride))
            )
          : undefined;
        const dy =
          spacing && pdy
            ? ansiAdvances(
                ansi,
                charset,
                Array.from({ length: count }, (_, index) => i16(dxAt + index * stride + 2))
              )
            : undefined;
        gdi.text(x, y, text, {
          ...(dx === undefined || dx.length !== text.length ? {} : { dx }),
          ...(dy === undefined || dy.length !== text.length ? {} : { dy }),
          flags: options,
          ...(rect === undefined ? {} : { rect })
        });
        break;
      }
      case 0x0940:
      case 0x0b41:
      case 0x0f43:
      case 0x0d33:
        drawWmfBitmap(fn, { bytes, view, p, end, words, gdi });
        break;
      case 0x0922:
      case 0x0b23:
        gdi.skipped.add("a device-dependent (Windows 2.0) bitmap");
        break;
      case 0x02fa: {
        // CreatePenIndirect: style, width (a point; x is used), colour.
        const style = u16(p);
        store({
          kind: "pen",
          style: style & 0x0f,
          width: i16(p + 2),
          color: colorRef(u32(p + 6)),
          cosmetic: i16(p + 2) === 0,
          logical: true,
          cap: penCap(style),
          join: penJoin(style)
        });
        break;
      }
      case 0x02fc:
        store({ kind: "brush", style: u16(p), color: colorRef(u32(p + 2)), hatch: u16(p + 6) });
        break;
      case 0x0142:
      case 0x01f9: {
        // A pattern brush, tiled. DIBCreatePatternBrush: style, usage, then the DIB; a CreatePatternBrush bitmap is
        // device-dependent and drawn as grey.
        const pixels = fn === 0x0142 ? decodeDib(bytes.subarray(p + 4, end)) : undefined;
        store({
          kind: "brush",
          style: 5,
          color: pixels === undefined ? { r: 0.5, g: 0.5, b: 0.5 } : averageColor(pixels.rgba),
          ...(pixels === undefined ? {} : { pattern: pixels })
        });
        break;
      }
      case 0x02fb: {
        // CreateFontIndirect: LOGFONT with 16-bit fields and an ANSI face name.
        const faceAt = p + 18;
        let faceEnd = faceAt;
        while (faceEnd < Math.min(end, faceAt + 32) && bytes[faceEnd] !== 0) {
          faceEnd++;
        }
        store({
          kind: "font",
          height: i16(p),
          escapement: i16(p + 4),
          weight: i16(p + 8),
          italic: bytes[p + 10] !== 0,
          underline: bytes[p + 11] !== 0,
          strikeout: bytes[p + 12] !== 0,
          charset: bytes[p + 13]!,
          face: decodeAnsi(bytes.subarray(faceAt, faceEnd), 0)
        });
        break;
      }
      case 0x06ff:
        store(readRegion(view, p, end));
        break;
      case 0x00f7:
        store({ kind: "other" });
        break;
      case 0x012d: {
        const selected = objects[u16(p)];
        if (selected !== undefined && selected.kind !== "region") {
          gdi.select(selected);
        } else if (selected?.kind === "region") {
          // SelectObject of a region is SelectClipRgn.
          gdi.selectClipRegion(logicalRects(gdi, selected.rects), 5);
        }
        break;
      }
      case 0x012c: {
        const selected = objects[u16(p)];
        gdi.selectClipRegion(
          selected?.kind === "region" ? logicalRects(gdi, selected.rects) : undefined,
          5
        );
        break;
      }
      case 0x0228:
      case 0x012b: {
        // FillRegion: region, brush; PaintRegion: region, with the selected brush.
        const region = objects[u16(p)];
        const brush = fn === 0x0228 ? objects[u16(p + 2)] : gdi.currentBrush;
        if (region?.kind === "region") {
          gdi.fillDeviceRects(
            logicalRects(gdi, region.rects),
            brush?.kind === "region" ? undefined : brush
          );
        }
        break;
      }
      case 0x01f0:
        if (u16(p) < objects.length) {
          objects[u16(p)] = undefined;
          lowestFree = Math.min(lowestFree, u16(p));
        }
        break;
      case 0x0419:
      case 0x0548:
        gdi.skipped.add("a flood fill");
        break;
      case 0x0220:
        gdi.offsetClip(i16(p + 2), i16(p));
        break;
      case 0x0429:
        gdi.skipped.add("a framed region");
        break;
      case 0x012a:
        gdi.skipped.add("an inverted region");
        break;
    }
    at = end;
  }
  // A file that says nothing of its size is as big as what it draws, in the logical units it draws in.
  const marks = gdi.finish();
  const bounds = frame ?? marksBounds(marks);
  if (bounds === undefined) {
    return undefined;
  }
  return { bounds, marks: marks, skipped: [...gdi.skipped] };
}

/** The box round every mark: each path's points, each image's corners, each text's origin and em. */
function marksBounds(
  marks: readonly MetafileMark[]
): { x: number; y: number; width: number; height: number } | undefined {
  let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
  const add = (x: number, y: number): void => {
    [x0, y0, x1, y1] = [Math.min(x0, x), Math.min(y0, y), Math.max(x1, x), Math.max(y1, y)];
  };
  for (const mark of marks) {
    if (mark.kind === "path") {
      for (const command of mark.commands) {
        if (command.op !== "close") {
          add(command.x, command.y);
        }
      }
    } else if (mark.kind === "image") {
      const t = mark.transform;
      for (const [u, v] of [
        [0, 0],
        [1, 0],
        [0, 1],
        [1, 1]
      ] as const) {
        add(t.a * u + t.c * v + t.e, t.b * u + t.d * v + t.f);
      }
    } else {
      add(mark.x, mark.y - mark.size);
      add(mark.x, mark.y + mark.size * 0.25);
    }
  }
  return x1 > x0 && y1 > y0 ? { x: x0, y: y0, width: x1 - x0, height: y1 - y0 } : undefined;
}

/** A file without a placeable header: the window its records set before they draw. */
function windowOf(
  view: FieldView,
  start: number,
  length: number
): { x: number; y: number; width: number; height: number } | undefined {
  let origin = { x: 0, y: 0 };
  let extent: { x: number; y: number } | undefined;
  let at = start;
  while (at + 6 <= length) {
    const words = view.getUint32(at, true);
    const fn = view.getUint16(at + 4, true);
    if (words < 3 || fn === 0) {
      break;
    }
    if (fn === 0x020b) {
      origin = { x: view.getInt16(at + 8, true), y: view.getInt16(at + 6, true) };
    } else if (fn === 0x020c) {
      extent = { x: view.getInt16(at + 8, true), y: view.getInt16(at + 6, true) };
      break;
    }
    at += words * 2;
  }
  return extent === undefined
    ? undefined
    : {
        x: Math.min(origin.x, origin.x + extent.x),
        y: Math.min(origin.y, origin.y + extent.y),
        width: Math.abs(extent.x),
        height: Math.abs(extent.y)
      };
}

/** A region object (`META_CREATEREGION`): its scans, each a band of rows with pairs of columns, as rectangles. */
function readRegion(view: FieldView, p: number, end: number): Region {
  // nextInChain (2), objectType (2), objectCount (4), regionSize (2), scanCount (2), maxScan (2), bounding box (8),
  // then the scans ([MS-WMF] 2.2.1.5).
  const scans = view.getUint16(p + 10, true);
  const rects: { left: number; top: number; right: number; bottom: number }[] = [];
  let at = p + 22;
  for (let scan = 0; scan < scans && at + 6 <= end; scan++) {
    const count = view.getUint16(at, true);
    const top = view.getInt16(at + 2, true);
    const bottom = view.getInt16(at + 4, true);
    for (let index = 0; index + 1 < count && at + 6 + index * 2 + 4 <= end; index += 2) {
      rects.push({
        left: view.getInt16(at + 6 + index * 2, true),
        top,
        right: view.getInt16(at + 8 + index * 2, true),
        bottom
      });
    }
    at += 6 + count * 2 + 2;
  }
  return { kind: "region", rects };
}

/** A region's logical rectangles in device units. */
function logicalRects(
  gdi: GdiPlayer,
  rects: readonly { left: number; top: number; right: number; bottom: number }[]
): { left: number; top: number; right: number; bottom: number }[] {
  const m = gdi.transform();
  return rects.map(rect => {
    const [x1, x2] = [m.a * rect.left + m.e, m.a * rect.right + m.e];
    const [y1, y2] = [m.d * rect.top + m.f, m.d * rect.bottom + m.f];
    return {
      left: Math.min(x1, x2),
      top: Math.min(y1, y2),
      right: Math.max(x1, x2),
      bottom: Math.max(y1, y2)
    };
  });
}

/**
 * The DIB records: `DIBBitBlt` (rop, ySrc, xSrc, height, width, yDest, xDest, DIB), `DIBStretchBlt` (rop, srcHeight,
 * srcWidth, ySrc, xSrc, destHeight, destWidth, yDest, xDest, DIB), `StretchDIB` (rop, usage, then as `DIBStretchBlt`)
 * and `SetDIBToDev` (usage, scans, start scan, yDib, xDib, height, width, yDest, xDest, DIB). A blit without a bitmap —
 * the record a word shorter, with a reserved word — fills with the brush.
 */
function drawWmfBitmap(
  fn: number,
  context: {
    bytes: Uint8Array;
    view: FieldView;
    p: number;
    end: number;
    words: number;
    gdi: GdiPlayer;
  }
): void {
  const { bytes, view, p, end, words, gdi } = context;
  const i16 = (at: number): number => view.getInt16(at, true);
  // SetDIBitsToDevice copies: its first words are the colour usage and scan count, not a raster operation.
  const rop = fn === 0x0d33 ? SRCCOPY : view.getUint32(p, true);
  const noBitmap = (fn === 0x0940 || fn === 0x0b41) && words === (fn >> 8) + 3;
  let source: { x: number; y: number; width: number; height: number };
  let dest: { x: number; y: number; width: number; height: number };
  let dibAt: number;
  let fromBottom = false;
  if (fn === 0x0940) {
    if (noBitmap) {
      gdi.fillBox(i16(p + 16), i16(p + 14), i16(p + 12), i16(p + 10), rop);
      return;
    }
    source = { x: i16(p + 6), y: i16(p + 4), width: i16(p + 10), height: i16(p + 8) };
    dest = { x: i16(p + 14), y: i16(p + 12), width: source.width, height: source.height };
    dibAt = p + 16;
  } else if (fn === 0x0b41) {
    if (noBitmap) {
      gdi.fillBox(i16(p + 20), i16(p + 18), i16(p + 16), i16(p + 14), rop);
      return;
    }
    source = { x: i16(p + 10), y: i16(p + 8), width: i16(p + 6), height: i16(p + 4) };
    dest = { x: i16(p + 18), y: i16(p + 16), width: i16(p + 14), height: i16(p + 12) };
    dibAt = p + 20;
  } else if (fn === 0x0f43) {
    source = { x: i16(p + 12), y: i16(p + 10), width: i16(p + 8), height: i16(p + 6) };
    dest = { x: i16(p + 20), y: i16(p + 18), width: i16(p + 16), height: i16(p + 14) };
    dibAt = p + 22;
    fromBottom = true;
  } else {
    source = { x: i16(p + 8), y: i16(p + 6), width: i16(p + 12), height: i16(p + 10) };
    dest = { x: i16(p + 16), y: i16(p + 14), width: source.width, height: source.height };
    dibAt = p + 18;
    fromBottom = true;
  }
  const dib = bytes.subarray(dibAt, end);
  const decoded = decodeDib(dib);
  if (decoded === undefined) {
    gdi.skipped.add("a bitmap in a form this reader does not decode");
    return;
  }
  gdi.drawBitmap(cropDib(decoded, source, fromBottom && dibIsBottomUp(dib)), dest, rop);
}
