/**
 * An EMF ([MS-EMF]) read into a {@link MetafilePicture}: its header's frame and reference device, then each record
 * played into the GDI device context of `gdi.ts`.
 *
 * An EMF+ file ([MS-EMFPLUS]) keeps its drawing in comment records, which `emf-plus.ts` plays. A dual file's GDI
 * records draw the same picture with less — no alpha, no gradients — and are not played, as they are not in Excel or
 * LibreOffice; the GDI records between `EmfPlusGetDC` and the next EMF+ record, which draw what GDI+ handed to GDI,
 * are played among the EMF+ ones.
 */

import type { DrawPoint } from "@draw/types";
import {
  averageColor,
  cropDib,
  dibIsBottomUp,
  fieldView,
  type FieldView
} from "@pdf/render/metafile/bitmap";
import { createEmfPlusState, playEmfPlus, type EmfPlusState } from "@pdf/render/metafile/emf-plus";
import {
  colorRef,
  ansiAdvances,
  penCap,
  penJoin,
  decodeAnsi,
  GdiPlayer,
  STOCK_OBJECTS,
  type GdiObject,
  type Matrix
} from "@pdf/render/metafile/gdi";
import type { MetafilePicture } from "@pdf/render/metafile/picture";
import { readWmf } from "@pdf/render/metafile/wmf";
import { decodeDib } from "@utils/dib";

/** The record types read, by `EMR_*` number. */
const R = {
  POLYBEZIER: 2,
  POLYGON: 3,
  POLYLINE: 4,
  POLYBEZIERTO: 5,
  POLYLINETO: 6,
  POLYPOLYLINE: 7,
  POLYPOLYGON: 8,
  SETWINDOWEXTEX: 9,
  SETWINDOWORGEX: 10,
  SETVIEWPORTEXTEX: 11,
  SETVIEWPORTORGEX: 12,
  EOF: 14,
  SETMAPMODE: 17,
  SETBKMODE: 18,
  SETPOLYFILLMODE: 19,
  SETTEXTALIGN: 22,
  SETTEXTCOLOR: 24,
  SETBKCOLOR: 25,
  OFFSETCLIPRGN: 26,
  MOVETOEX: 27,
  EXCLUDECLIPRECT: 29,
  INTERSECTCLIPRECT: 30,
  SCALEVIEWPORTEXTEX: 31,
  SCALEWINDOWEXTEX: 32,
  SAVEDC: 33,
  RESTOREDC: 34,
  SETWORLDTRANSFORM: 35,
  MODIFYWORLDTRANSFORM: 36,
  SELECTOBJECT: 37,
  CREATEPEN: 38,
  CREATEBRUSHINDIRECT: 39,
  DELETEOBJECT: 40,
  ANGLEARC: 41,
  ELLIPSE: 42,
  RECTANGLE: 43,
  ROUNDRECT: 44,
  ARC: 45,
  CHORD: 46,
  PIE: 47,
  LINETO: 54,
  ARCTO: 55,
  POLYDRAW: 56,
  SETARCDIRECTION: 57,
  SETMITERLIMIT: 58,
  BEGINPATH: 59,
  ENDPATH: 60,
  CLOSEFIGURE: 61,
  FILLPATH: 62,
  STROKEANDFILLPATH: 63,
  STROKEPATH: 64,
  SELECTCLIPPATH: 67,
  ABORTPATH: 68,
  GDICOMMENT: 70,
  FILLRGN: 71,
  FRAMERGN: 72,
  INVERTRGN: 73,
  PAINTRGN: 74,
  EXTSELECTCLIPRGN: 75,
  BITBLT: 76,
  STRETCHBLT: 77,
  SETDIBITSTODEVICE: 80,
  STRETCHDIBITS: 81,
  EXTCREATEFONTINDIRECTW: 82,
  EXTTEXTOUTA: 83,
  EXTTEXTOUTW: 84,
  POLYBEZIER16: 85,
  POLYGON16: 86,
  POLYLINE16: 87,
  POLYBEZIERTO16: 88,
  POLYLINETO16: 89,
  POLYPOLYLINE16: 90,
  POLYPOLYGON16: 91,
  POLYDRAW16: 92,
  CREATEMONOBRUSH: 93,
  CREATEDIBPATTERNBRUSHPT: 94,
  EXTCREATEPEN: 95,
  POLYTEXTOUTA: 96,
  POLYTEXTOUTW: 97,
  GRADIENTFILL: 118,
  ALPHABLEND: 114,
  SMALLTEXTOUT: 108
} as const;

/** Whether `bytes` starts as an EMF does: an `EMR_HEADER` with the `" EMF"` signature at 40. */
export function isEmf(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 88 &&
    bytes[0] === 1 &&
    bytes[1] === 0 &&
    bytes[2] === 0 &&
    bytes[3] === 0 &&
    bytes[40] === 0x20 &&
    bytes[41] === 0x45 &&
    bytes[42] === 0x4d &&
    bytes[43] === 0x46
  );
}

/** The picture an EMF draws, or `undefined` when `bytes` is not one this reads. */
export function readEmf(bytes: Uint8Array): MetafilePicture | undefined {
  return readEmfAt(bytes, 0);
}

/** How deep metafiles may nest — an EMF+ image of a metafile drawing an image of a metafile … — before one is left out. */
const MAX_NESTING = 4;

function readEmfAt(bytes: Uint8Array, depth: number): MetafilePicture | undefined {
  if (!isEmf(bytes)) {
    return undefined;
  }
  const view = fieldView(bytes);
  const i32 = (at: number): number => view.getInt32(at, true);
  const u32 = (at: number): number => view.getUint32(at, true);
  const headerSize = u32(4);
  // rclFrame, in 0.01 mm; szlDevice in pixels and szlMillimeters in mm (szlMicrometers when the header has it).
  const frame = { left: i32(24), top: i32(28), right: i32(32), bottom: i32(36) };
  const device = { x: i32(72), y: i32(76) };
  let millimetres = { x: i32(80), y: i32(84) };
  if (headerSize >= 108) {
    const micrometres = { x: i32(100), y: i32(104) };
    // Finer than the millimetres, when it agrees with them: some writers leave it at a placeholder.
    if (
      micrometres.x > 0 &&
      micrometres.y > 0 &&
      Math.abs(micrometres.x / 1000 - millimetres.x) <= 1 &&
      Math.abs(micrometres.y / 1000 - millimetres.y) <= 1
    ) {
      millimetres = { x: micrometres.x / 1000, y: micrometres.y / 1000 };
    }
  }
  const pixelsPerMm =
    device.x > 0 && device.y > 0 && millimetres.x > 0 && millimetres.y > 0
      ? { x: device.x / millimetres.x, y: device.y / millimetres.y }
      : { x: 96 / 25.4, y: 96 / 25.4 };
  const gdi = new GdiPlayer(pixelsPerMm);
  const objects = new Map<number, GdiObject>();
  const object = (index: number): GdiObject | undefined =>
    (index & 0x80000000) !== 0 ? STOCK_OBJECTS[index & 0x7fffffff] : objects.get(index);

  // EMF+: its player's state, once an EMF+ record is met.
  let plus: EmfPlusState | undefined;
  /** Whether GDI records draw: until EMF+ does, and then inside an `EmfPlusGetDC` span only. */
  let drawing = true;

  let at = 0;
  while (at + 8 <= bytes.length) {
    const type = u32(at);
    const size = u32(at + 4);
    if (size < 8 || at + size > bytes.length) {
      break;
    }
    const body = at + 8;
    const end = at + size;
    const point = (offset: number): DrawPoint => ({ x: i32(offset), y: i32(offset + 4) });
    const points32 = (offset: number, count: number): DrawPoint[] =>
      Array.from(
        { length: Math.min(count, Math.max(0, Math.floor((end - offset) / 8))) },
        (_, index) => point(offset + index * 8)
      );
    const points16 = (offset: number, count: number): DrawPoint[] =>
      Array.from(
        { length: Math.min(count, Math.max(0, Math.floor((end - offset) / 4))) },
        (_, index) => ({
          x: view.getInt16(offset + index * 4, true),
          y: view.getInt16(offset + index * 4 + 2, true)
        })
      );
    const rect = (offset: number) => ({
      left: i32(offset),
      top: i32(offset + 4),
      right: i32(offset + 8),
      bottom: i32(offset + 12)
    });
    const xform = (offset: number): Matrix => ({
      a: view.getFloat32(offset, true),
      b: view.getFloat32(offset + 4, true),
      c: view.getFloat32(offset + 8, true),
      d: view.getFloat32(offset + 12, true),
      e: view.getFloat32(offset + 16, true),
      f: view.getFloat32(offset + 20, true)
    });

    if (type === R.GDICOMMENT && size >= 16 && u32(body + 4) === 0x2b464d45) {
      // "EMF+": a batch of EMF+ records.
      plus ??= createEmfPlusState();
      const result = playEmfPlus(bytes.subarray(body + 8, end), gdi, plus, nested =>
        depth >= MAX_NESTING
          ? undefined
          : isEmf(nested)
            ? readEmfAt(nested, depth + 1)
            : readWmf(nested)
      );
      drawing = plus.headerRead !== true || result.getDc;
      at = end;
      continue;
    }
    if (type === R.EOF) {
      break;
    }

    switch (type) {
      case R.SETWINDOWEXTEX:
        gdi.setWindowExt(i32(body), i32(body + 4));
        break;
      case R.SETWINDOWORGEX:
        gdi.setWindowOrg(i32(body), i32(body + 4));
        break;
      case R.SETVIEWPORTEXTEX:
        gdi.setViewportExt(i32(body), i32(body + 4));
        break;
      case R.SETVIEWPORTORGEX:
        gdi.setViewportOrg(i32(body), i32(body + 4));
        break;
      case R.SCALEVIEWPORTEXTEX:
        gdi.scaleViewportExt(i32(body), i32(body + 4), i32(body + 8), i32(body + 12));
        break;
      case R.SCALEWINDOWEXTEX:
        gdi.scaleWindowExt(i32(body), i32(body + 4), i32(body + 8), i32(body + 12));
        break;
      case R.SETMAPMODE:
        gdi.setMapMode(u32(body));
        break;
      case R.SETBKMODE:
        gdi.setBkMode(u32(body));
        break;
      case R.SETPOLYFILLMODE:
        gdi.setPolyFillMode(u32(body));
        break;
      case R.SETTEXTALIGN:
        gdi.setTextAlign(u32(body));
        break;
      case R.SETTEXTCOLOR:
        gdi.setTextColor(colorRef(u32(body)));
        break;
      case R.SETBKCOLOR:
        gdi.setBkColor(colorRef(u32(body)));
        break;
      case R.SETARCDIRECTION:
        gdi.setArcDirection(u32(body));
        break;
      case R.SETMITERLIMIT:
        gdi.setMiterLimit(u32(body));
        break;
      // Drawing records this does not draw: said to be skipped only where GDI records draw.
      case R.FRAMERGN:
        if (drawing) {
          gdi.skipped.add("a framed region");
        }
        break;
      case R.INVERTRGN:
        if (drawing) {
          gdi.skipped.add("an inverted region");
        }
        break;
      case R.MOVETOEX:
        gdi.moveTo(i32(body), i32(body + 4));
        break;
      case R.SAVEDC:
        gdi.saveDc();
        break;
      case R.RESTOREDC:
        gdi.restoreDc(i32(body));
        break;
      case R.SETWORLDTRANSFORM:
        gdi.setWorldTransform(xform(body));
        break;
      case R.MODIFYWORLDTRANSFORM:
        gdi.modifyWorldTransform(xform(body), u32(body + 24));
        break;
      case R.SELECTOBJECT: {
        const selected = object(u32(body));
        if (selected !== undefined) {
          gdi.select(selected);
        }
        break;
      }
      case R.DELETEOBJECT:
        objects.delete(u32(body));
        break;
      case R.CREATEPEN: {
        // LogPen: style, width (a point, x used), colour. A width of 0 is one pixel; any other is logical units.
        const style = u32(body + 4);
        objects.set(u32(body), {
          kind: "pen",
          style: style & 0x0f,
          width: i32(body + 8),
          color: colorRef(u32(body + 16)),
          cosmetic: i32(body + 8) === 0,
          logical: true,
          cap: penCap(style),
          join: penJoin(style)
        });
        break;
      }
      case R.EXTCREATEPEN: {
        // EMR_EXTCREATEPEN: ihPen, offBmi, cbBmi, offBits, cbBits, then LogPenEx: style, width, brush style, colour,
        // hatch, the user style's count and lengths.
        const style = u32(body + 20);
        const count = u32(body + 40);
        const geometric = (style & 0x00010000) !== 0;
        // A pen of the null brush (BS_NULL) draws nothing, as a null pen does.
        const nullBrush = u32(body + 28) === 1;
        objects.set(u32(body), {
          kind: "pen",
          style: nullBrush ? 5 : style & 0x0f,
          width: u32(body + 24),
          color: colorRef(u32(body + 32)),
          cosmetic: !geometric,
          logical: false,
          cap: penCap(style),
          join: penJoin(style),
          ...((style & 0x0f) === 7 && count > 0
            ? {
                userStyle: Array.from({ length: Math.min(count, 16) }, (_, index) =>
                  u32(body + 44 + index * 4)
                )
              }
            : {})
        });
        break;
      }
      case R.CREATEBRUSHINDIRECT:
        objects.set(u32(body), {
          kind: "brush",
          style: u32(body + 4),
          color: colorRef(u32(body + 8)),
          hatch: u32(body + 12)
        });
        break;
      case R.CREATEDIBPATTERNBRUSHPT:
      case R.CREATEMONOBRUSH: {
        // A brush of a bitmap, tiled; its average colour is what a pen drawn with it strokes in.
        const offBmi = u32(body + 8);
        const offBits = u32(body + 16);
        const pixels = decodeDib(bytes.subarray(at + offBmi, end), offBits - offBmi);
        objects.set(u32(body), {
          kind: "brush",
          style: 5,
          color: pixels === undefined ? { r: 0.5, g: 0.5, b: 0.5 } : averageColor(pixels.rgba),
          ...(pixels === undefined ? {} : { pattern: pixels })
        });
        break;
      }
      case R.EXTCREATEFONTINDIRECTW: {
        // LogFont: height, width, escapement, orientation, weight, italic, underline, strike-out, charset, …, face.
        const lf = body + 4;
        objects.set(u32(body), {
          kind: "font",
          height: i32(lf),
          escapement: i32(lf + 8),
          weight: i32(lf + 16),
          italic: bytes[lf + 20] !== 0,
          underline: bytes[lf + 21] !== 0,
          strikeout: bytes[lf + 22] !== 0,
          charset: bytes[lf + 23]!,
          face: utf16z(bytes, lf + 28, 32)
        });
        break;
      }
      case R.INTERSECTCLIPRECT: {
        const r = rect(body);
        gdi.intersectClipRect(r.left, r.top, r.right, r.bottom);
        break;
      }
      case R.OFFSETCLIPRGN:
        gdi.offsetClip(i32(body), i32(body + 4));
        break;
      case R.POLYTEXTOUTA:
      case R.POLYTEXTOUTW:
        if (drawing) {
          gdi.skipped.add("a PolyTextOut record");
        }
        break;
      case R.EXCLUDECLIPRECT: {
        const r = rect(body);
        gdi.excludeClipRect(r.left, r.top, r.right, r.bottom);
        break;
      }
      case R.EXTSELECTCLIPRGN: {
        const length = u32(body);
        const mode = u32(body + 4);
        gdi.selectClipRegion(length === 0 ? undefined : regionRects(view, body + 8, end), mode);
        break;
      }
      // A path is built of drawing records, so it is built — and selected as a clip — only where they draw.
      case R.SELECTCLIPPATH:
        if (drawing) {
          gdi.selectClipPath(u32(body));
        }
        break;
      case R.BEGINPATH:
        if (drawing) {
          gdi.beginPath();
        }
        break;
      case R.ENDPATH:
        if (drawing) {
          gdi.endPath();
        }
        break;
      case R.ABORTPATH:
        if (drawing) {
          gdi.abortPath();
        }
        break;
      case R.CLOSEFIGURE:
        if (drawing) {
          gdi.closeFigure();
        }
        break;
      default:
        if (drawing) {
          drawRecord(type, {
            bytes,
            view,
            at,
            body,
            end,
            gdi,
            object,
            point,
            points16,
            points32,
            rect,
            i32,
            u32
          });
        }
    }
    at = end;
  }
  const scale = { x: pixelsPerMm.x / 100, y: pixelsPerMm.y / 100 };
  const bounds =
    frame.right > frame.left && frame.bottom > frame.top
      ? {
          x: frame.left * scale.x,
          y: frame.top * scale.y,
          width: (frame.right - frame.left) * scale.x,
          height: (frame.bottom - frame.top) * scale.y
        }
      : { x: i32(8), y: i32(12), width: i32(16) - i32(8), height: i32(20) - i32(12) };
  if (bounds.width <= 0 || bounds.height <= 0) {
    return undefined;
  }
  return { bounds, marks: gdi.finish(), skipped: [...gdi.skipped] };
}

interface RecordContext {
  readonly bytes: Uint8Array;
  readonly view: FieldView;
  readonly at: number;
  readonly body: number;
  readonly end: number;
  readonly gdi: GdiPlayer;
  /** An object by its index: a stock one when the high bit is set, else one the file created. */
  readonly object: (index: number) => GdiObject | undefined;
  readonly point: (offset: number) => DrawPoint;
  readonly points16: (offset: number, count: number) => DrawPoint[];
  readonly points32: (offset: number, count: number) => DrawPoint[];
  readonly rect: (offset: number) => { left: number; top: number; right: number; bottom: number };
  readonly i32: (offset: number) => number;
  readonly u32: (offset: number) => number;
}

/** The records that draw. Each poly record starts with its bounds (16 bytes), then its count and points. */
function drawRecord(type: number, context: RecordContext): void {
  const { bytes, view, at, body, end, gdi, point, points16, points32, rect, i32, u32 } = context;
  switch (type) {
    case R.POLYBEZIER:
    case R.POLYBEZIERTO:
      gdi.polyBezier(points32(body + 20, u32(body + 16)), type === R.POLYBEZIERTO);
      break;
    case R.POLYBEZIER16:
    case R.POLYBEZIERTO16:
      gdi.polyBezier(points16(body + 20, u32(body + 16)), type === R.POLYBEZIERTO16);
      break;
    case R.POLYGON:
    case R.POLYLINE:
    case R.POLYLINETO:
      gdi.poly(points32(body + 20, u32(body + 16)), type === R.POLYGON, type === R.POLYLINETO);
      break;
    case R.POLYGON16:
    case R.POLYLINE16:
    case R.POLYLINETO16:
      gdi.poly(points16(body + 20, u32(body + 16)), type === R.POLYGON16, type === R.POLYLINETO16);
      break;
    case R.POLYPOLYLINE:
    case R.POLYPOLYGON:
    case R.POLYPOLYLINE16:
    case R.POLYPOLYGON16: {
      const figures = u32(body + 16);
      const wide = type === R.POLYPOLYLINE || type === R.POLYPOLYGON;
      const counts = Array.from(
        { length: Math.min(figures, Math.max(0, Math.floor((end - body - 24) / 4))) },
        (_, index) => u32(body + 24 + index * 4)
      );
      let offset = body + 24 + figures * 4;
      const all: DrawPoint[][] = [];
      for (const count of counts) {
        all.push(wide ? points32(offset, count) : points16(offset, count));
        offset += count * (wide ? 8 : 4);
      }
      gdi.polyPoly(all, type === R.POLYPOLYGON || type === R.POLYPOLYGON16);
      break;
    }
    case R.POLYDRAW:
    case R.POLYDRAW16: {
      const count = u32(body + 16);
      const wide = type === R.POLYDRAW;
      const points = wide ? points32(body + 20, count) : points16(body + 20, count);
      const typesAt = body + 20 + count * (wide ? 8 : 4);
      gdi.polyDraw(points, Array.from(bytes.subarray(typesAt, Math.min(end, typesAt + count))));
      break;
    }
    case R.LINETO: {
      const p = point(body);
      gdi.lineTo(p.x, p.y);
      break;
    }
    case R.RECTANGLE: {
      const r = rect(body);
      gdi.rectangle(r.left, r.top, r.right, r.bottom);
      break;
    }
    case R.ROUNDRECT: {
      const r = rect(body);
      gdi.roundRect(r.left, r.top, r.right, r.bottom, i32(body + 16), i32(body + 20));
      break;
    }
    case R.ELLIPSE: {
      const r = rect(body);
      gdi.ellipse(r.left, r.top, r.right, r.bottom);
      break;
    }
    case R.ARC:
    case R.ARCTO:
    case R.CHORD:
    case R.PIE:
      gdi.arc(
        rect(body),
        point(body + 16),
        point(body + 24),
        type === R.ARC ? "arc" : type === R.ARCTO ? "arcTo" : type === R.CHORD ? "chord" : "pie"
      );
      break;
    case R.ANGLEARC: {
      const centre = point(body);
      gdi.angleArc(
        centre.x,
        centre.y,
        u32(body + 8),
        view.getFloat32(body + 12, true),
        view.getFloat32(body + 16, true)
      );
      break;
    }
    case R.FILLPATH:
      gdi.fillPath();
      break;
    case R.STROKEPATH:
      gdi.strokePath();
      break;
    case R.STROKEANDFILLPATH:
      gdi.strokeAndFillPath();
      break;
    case R.FILLRGN:
    case R.PAINTRGN: {
      // FILLRGN: bounds, cbRgnData, ihBrush, RgnData; PAINTRGN: bounds, cbRgnData, RgnData — painted with the brush.
      const rects = regionRects(view, body + (type === R.FILLRGN ? 24 : 20), end);
      gdi.fillDeviceRects(
        rects,
        type === R.FILLRGN ? context.object(u32(body + 20)) : gdi.currentBrush
      );
      break;
    }
    case R.BITBLT:
    case R.STRETCHBLT: {
      // Bounds, xDest, yDest, cxDest, cyDest, rop, xSrc, ySrc, xformSrc, crBkColorSrc, iUsageSrc, offBmiSrc, cbBmiSrc,
      // offBitsSrc, cbBitsSrc, and for StretchBlt cxSrc, cySrc. No bitmap is a `PatBlt` with the brush.
      const dest = {
        x: i32(body + 16),
        y: i32(body + 20),
        width: i32(body + 24),
        height: i32(body + 28)
      };
      const rop = u32(body + 32);
      const offBmi = u32(body + 76);
      const cbBmi = u32(body + 80);
      const offBits = u32(body + 84);
      if (cbBmi === 0) {
        gdi.fillBox(dest.x, dest.y, dest.width, dest.height, rop);
        break;
      }
      const source = { x: i32(body + 36), y: i32(body + 40) };
      const sourceSize =
        type === R.STRETCHBLT
          ? { width: i32(body + 92), height: i32(body + 96) }
          : { width: dest.width, height: dest.height };
      drawDib(context, offBmi, offBits, { ...source, ...sourceSize }, dest, rop, false);
      break;
    }
    case R.STRETCHDIBITS: {
      // Bounds, xDest, yDest, xSrc, ySrc, cxSrc, cySrc, offBmiSrc, cbBmiSrc, offBitsSrc, cbBitsSrc, iUsageSrc, rop,
      // cxDest, cyDest.
      const dest = {
        x: i32(body + 16),
        y: i32(body + 20),
        width: i32(body + 64),
        height: i32(body + 68)
      };
      const source = {
        x: i32(body + 24),
        y: i32(body + 28),
        width: i32(body + 32),
        height: i32(body + 36)
      };
      drawDib(context, u32(body + 40), u32(body + 48), source, dest, u32(body + 60), true);
      break;
    }
    case R.SETDIBITSTODEVICE: {
      // Bounds, xDest, yDest, xSrc, ySrc, cxSrc, cySrc, offBmiSrc, cbBmiSrc, offBitsSrc, cbBitsSrc, iUsageSrc, iStartScan, cScans.
      const source = {
        x: i32(body + 24),
        y: i32(body + 28),
        width: i32(body + 32),
        height: i32(body + 36)
      };
      const dest = {
        x: i32(body + 16),
        y: i32(body + 20),
        width: source.width,
        height: source.height
      };
      drawDib(context, u32(body + 40), u32(body + 48), source, dest, 0x00cc0020, true);
      break;
    }
    case R.ALPHABLEND: {
      // As StretchBlt, the rop field holding the BLENDFUNCTION: its constant alpha, and AC_SRC_ALPHA for per-pixel.
      const dest = {
        x: i32(body + 16),
        y: i32(body + 20),
        width: i32(body + 24),
        height: i32(body + 28)
      };
      const blend = u32(body + 32);
      const source = {
        x: i32(body + 36),
        y: i32(body + 40),
        width: i32(body + 92),
        height: i32(body + 96)
      };
      drawDib(context, u32(body + 76), u32(body + 84), source, dest, 0x00cc0020, false, {
        constant: ((blend >>> 16) & 0xff) / 255,
        perPixel: ((blend >>> 24) & 0x01) !== 0
      });
      break;
    }
    case R.EXTTEXTOUTA:
    case R.EXTTEXTOUTW: {
      // Bounds, iGraphicsMode, exScale, eyScale, then EmrText: reference, nChars, offString, options, rcl, offDx.
      const text = body + 28;
      const reference = point(text);
      const count = u32(text + 8);
      const offString = u32(text + 12);
      const options = u32(text + 16);
      const clipRect = rect(text + 20);
      const offDx = u32(text + 36);
      const wide = type === R.EXTTEXTOUTW;
      const stringStart = at + offString;
      const ansi = bytes.subarray(stringStart, Math.min(end, stringStart + count));
      const string = wide
        ? utf16(bytes, stringStart, count, end)
        : decodeAnsi(ansi, gdi.currentFont.charset);
      // ETO_PDY (0x2000): each character has a vertical offset after its horizontal one.
      const pdy = (options & 0x2000) !== 0;
      const stride = pdy ? 8 : 4;
      const dx =
        offDx === 0 || at + offDx + count * stride > end
          ? undefined
          : Array.from({ length: count }, (_, index) => i32(at + offDx + index * stride));
      const dy =
        dx === undefined || !pdy
          ? undefined
          : Array.from({ length: count }, (_, index) => i32(at + offDx + index * stride + 4));
      // ETO_NO_RECT (0x100): the rectangle is not there to fill or clip with.
      gdi.text(reference.x, reference.y, string, {
        ...(dx === undefined
          ? {}
          : {
              dx: wide ? dx : ansiAdvances(ansi, gdi.currentFont.charset, dx)
            }),
        ...(dy === undefined || !wide ? {} : { dy }),
        flags: options,
        ...((options & 0x100) !== 0 ? {} : { rect: clipRect }),
        advanced: u32(body + 16) === 2
      });
      break;
    }
    case R.GRADIENTFILL:
      gdi.skipped.add("a GradientFill record");
      break;
    case R.SMALLTEXTOUT: {
      // x, y, cChars, fuOptions, iGraphicsMode, exScale, eyScale, [rclClip unless ETO_NO_RECT 0x100], text — 8-bit
      // when ETO_SMALL_CHARS (0x200).
      const x = i32(body);
      const y = i32(body + 4);
      const count = u32(body + 8);
      const options = u32(body + 12);
      const textAt = body + 28 + ((options & 0x100) !== 0 ? 0 : 16);
      const string =
        (options & 0x200) !== 0
          ? decodeAnsi(
              bytes.subarray(textAt, Math.min(end, textAt + count)),
              gdi.currentFont.charset
            )
          : utf16(bytes, textAt, count, end);
      gdi.text(x, y, string, {
        flags: options & ~0x300,
        ...((options & 0x100) !== 0 ? {} : { rect: rect(body + 28) }),
        advanced: u32(body + 16) === 2
      });
      break;
    }
  }
}

/** A bitmap of the record — its `BITMAPINFO` at `offBmi`, its bits at `offBits` — drawn over the destination box. */
function drawDib(
  context: RecordContext,
  offBmi: number,
  offBits: number,
  source: { x: number; y: number; width: number; height: number },
  dest: { x: number; y: number; width: number; height: number },
  rop: number,
  fromBottom: boolean,
  alpha?: { constant: number; perPixel: boolean }
): void {
  const { bytes, at, end, gdi } = context;
  if (offBmi === 0 || at + offBmi >= end) {
    return;
  }
  const decoded = decodeDib(bytes.subarray(at + offBmi, end), offBits - offBmi);
  if (decoded === undefined) {
    gdi.skipped.add("a bitmap in a form this reader does not decode");
    return;
  }
  let rgba = decoded.rgba;
  if (alpha !== undefined) {
    rgba = blendAlpha(bytes.subarray(at + offBmi, end), offBits - offBmi, decoded, alpha);
  }
  const cropped = cropDib(
    { ...decoded, rgba },
    source,
    fromBottom && dibIsBottomUp(bytes.subarray(at + offBmi, end))
  );
  gdi.drawBitmap(cropped, dest, rop);
}

/** `AlphaBlend`'s pixels: a 32-bit source's alpha byte when per-pixel (premultiplied), times the constant alpha. */
function blendAlpha(
  dib: Uint8Array,
  pixelOffset: number,
  decoded: { width: number; height: number; rgba: Uint8Array },
  alpha: { constant: number; perPixel: boolean }
): Uint8Array {
  const out = decoded.rgba.slice();
  const view = fieldView(dib);
  const header = view.getUint32(0, true);
  const bitCount = header >= 40 ? view.getUint16(14, true) : view.getUint16(10, true);
  const signedHeight = header >= 40 ? view.getInt32(8, true) : view.getUint16(6, true);
  const perPixel = alpha.perPixel && bitCount === 32;
  for (let y = 0; y < decoded.height; y++) {
    const row = signedHeight < 0 ? y : decoded.height - 1 - y;
    for (let x = 0; x < decoded.width; x++) {
      const index = (y * decoded.width + x) * 4;
      let a = 255;
      if (perPixel) {
        a = dib[pixelOffset + (row * decoded.width + x) * 4 + 3] ?? 255;
        if (a > 0 && a < 255) {
          // Premultiplied: undo it, so the PDF soft mask does the blending.
          for (let channel = 0; channel < 3; channel++) {
            out[index + channel] = Math.min(255, Math.round((out[index + channel]! * 255) / a));
          }
        }
      }
      out[index + 3] = Math.round(a * alpha.constant);
    }
  }
  return out;
}

/** A region's rectangles (`RgnData`: a 32-byte header with the count, then the rectangles), in device units. */
function regionRects(
  view: FieldView,
  start: number,
  end: number
): { left: number; top: number; right: number; bottom: number }[] {
  if (start + 32 > end) {
    return [];
  }
  const count = view.getUint32(start + 8, true);
  const rects: { left: number; top: number; right: number; bottom: number }[] = [];
  for (let index = 0; index < count && start + 32 + index * 16 + 16 <= end; index++) {
    const at = start + 32 + index * 16;
    rects.push({
      left: view.getInt32(at, true),
      top: view.getInt32(at + 4, true),
      right: view.getInt32(at + 8, true),
      bottom: view.getInt32(at + 12, true)
    });
  }
  return rects;
}

const UTF16 = new TextDecoder("utf-16le", { ignoreBOM: true });

/** `count` UTF-16 code units from `start`, no further than `end`. */
function utf16(bytes: Uint8Array, start: number, count: number, end: number): string {
  const stop = Math.min(end, bytes.length, start + count * 2);
  return start >= stop ? "" : UTF16.decode(bytes.subarray(start, stop - ((stop - start) % 2)));
}

/** A null-ended UTF-16 string of at most `count` characters. */
function utf16z(bytes: Uint8Array, start: number, count: number): string {
  const text = utf16(bytes, start, count, bytes.length);
  const nul = text.indexOf("\0");
  return nul < 0 ? text : text.slice(0, nul);
}
