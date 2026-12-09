/**
 * A metafile picture drawn onto a PDF page: its marks, in order, mapped from the picture's box to the place on the
 * page it is given — stretched on both axes, as a spreadsheet stretches a picture over its anchor — and clipped to
 * that place.
 *
 * Fills keep their rule, strokes their joins, caps, miter and dashes, clips their shapes; text goes through the font
 * manager like every other run on the page, so it is selectable and embedded with the rest. A bitmap becomes an image
 * XObject through `addImage`, which the page's resources then name.
 */

import type { DrawPathCommand, DrawPoint } from "@draw/types";
import { pdfNumber } from "@pdf/core/pdf-object";
import { PdfContentStream } from "@pdf/core/pdf-stream";
import type { FontManager } from "@pdf/font/font-manager";
import type {
  MetafileClip,
  MetafileColor,
  MetafileImageMark,
  MetafilePathMark,
  MetafilePicture,
  MetafileTextMark
} from "@pdf/render/metafile/picture";
import { isMetafileFormat, readMetafile } from "@pdf/render/metafile/read";
import { alphaGsName, emitTextBlock } from "@pdf/render/page-renderer";
import { toGrayscale } from "@pdf/render/style-converter";
import type { PdfColor } from "@pdf/types";
import { measureTextWidthPx } from "@utils/text-measure";

/** Where on the page, and with what, a picture is drawn. */
export interface MetafileTarget {
  readonly stream: PdfContentStream;
  readonly fontManager: FontManager;
  /** Every alpha an ExtGState must exist for, as the page's resources collect them. */
  readonly alphaValues: Set<number>;
  /** Register a bitmap as an image XObject; returns the name the page's resources give it. */
  readonly addImage: (image: { width: number; height: number; rgba: Uint8Array }) => string;
  /** Print in shades of grey (a sheet's black-and-white print option). */
  readonly grayscale?: boolean;
  /** The page's resource prefix, which its ExtGState names carry (an edited page's). */
  readonly resourcePrefix?: string;
}

/** The place on the page, in PDF points with the origin at the bottom left. */
export interface MetafileRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** GDI's hatch spacing: a line every eight device pixels. */
const HATCH_SPACING = 8;

export function drawMetafile(
  picture: MetafilePicture,
  rect: MetafileRect,
  target: MetafileTarget
): void {
  const { stream } = target;
  const box = picture.bounds;
  const sx = rect.width / box.width;
  const sy = rect.height / box.height;
  const map = (x: number, y: number): DrawPoint => ({
    x: rect.x + (x - box.x) * sx,
    y: rect.y + rect.height - (y - box.y) * sy
  });
  const lengthScale = Math.sqrt(Math.abs(sx * sy));
  const color = (value: MetafileColor): PdfColor =>
    target.grayscale === true ? toGrayscale(value) : value;

  // A bitmap the picture draws more than once — a pattern's tile — is one image of the page.
  const names = new Map<Uint8Array, string>();
  const addImage = target.addImage;
  target = {
    ...target,
    addImage: image => {
      let name = names.get(image.rgba);
      if (name === undefined) {
        name = addImage(image);
        names.set(image.rgba, name);
      }
      return name;
    }
  };
  stream.save();
  stream.rect(rect.x, rect.y, rect.width, rect.height).clip().endPath();
  // Marks share their clip list until the clip changes, so a run of them is clipped once.
  let clipping: readonly MetafileClip[] | undefined;
  for (const mark of picture.marks) {
    if (mark.clip !== clipping) {
      if (clipping !== undefined && clipping.length > 0) {
        stream.restore();
      }
      clipping = mark.clip;
      if (clipping.length > 0) {
        stream.save();
        for (const clip of clipping) {
          applyClip(stream, clip, map);
        }
      }
    }
    switch (mark.kind) {
      case "path":
        drawPath(stream, mark, map, lengthScale, rect, sx, sy, box, target, color);
        break;
      case "text":
        drawText(stream, mark, map, lengthScale, sx, sy, target, color);
        break;
      case "image":
        drawImage(stream, mark, rect, box, sx, sy, target);
        break;
    }
  }
  if (clipping !== undefined && clipping.length > 0) {
    stream.restore();
  }
  stream.restore();
}

function tracePath(
  stream: PdfContentStream,
  commands: readonly DrawPathCommand[],
  map: (x: number, y: number) => DrawPoint
): void {
  for (const command of commands) {
    switch (command.op) {
      case "move": {
        const p = map(command.x, command.y);
        stream.moveTo(p.x, p.y);
        break;
      }
      case "line": {
        const p = map(command.x, command.y);
        stream.lineTo(p.x, p.y);
        break;
      }
      case "cubic": {
        const c1 = map(command.x1, command.y1);
        const c2 = map(command.x2, command.y2);
        const end = map(command.x, command.y);
        stream.curveTo(c1.x, c1.y, c2.x, c2.y, end.x, end.y);
        break;
      }
      case "close":
        stream.closePath();
        break;
    }
  }
}

function applyClip(
  stream: PdfContentStream,
  clip: MetafileClip,
  map: (x: number, y: number) => DrawPoint
): void {
  if (clip.commands.length === 0) {
    // A clip of nothing — EMF+'s way of clipping everything out — as a path of no area: `W` needs a path to clip to.
    stream.rect(0, 0, 0, 0).clip().endPath();
    return;
  }
  tracePath(stream, clip.commands, map);
  if (clip.rule === "evenodd") {
    stream.raw("W*");
  } else {
    stream.clip();
  }
  stream.endPath();
}

function setAlpha(
  stream: PdfContentStream,
  alpha: number | undefined,
  target: MetafileTarget
): void {
  if (alpha !== undefined && alpha < 1) {
    const rounded = Math.round(alpha * 1000) / 1000;
    target.alphaValues.add(rounded);
    stream.setGraphicsState(alphaGsName(rounded, target.resourcePrefix));
  }
}

/** The most repeats a tiled gradient is drawn with; past that it is the average of its colours. */
const MAX_GRADIENT_REPEATS = 4096;

/** The most lines one direction of a hatch is drawn with. */
const MAX_HATCH_LINES = 4096;

/** The most tiles a pattern is drawn with; past that its average colour fills the shape instead. */
const MAX_TILES = 4096;

/** A tiled bitmap fill: the shape as a clip, then a copy of the tile at each place it repeats over the shape. */
function drawPattern(
  stream: PdfContentStream,
  mark: MetafilePathMark,
  map: (x: number, y: number) => DrawPoint,
  rect: MetafileRect,
  box: MetafilePicture["bounds"],
  sx: number,
  sy: number,
  target: MetafileTarget,
  color: (value: MetafileColor) => PdfColor
): void {
  const pattern = mark.pattern!;
  const t = pattern.transform;
  const determinant = t.a * t.d - t.b * t.c;
  if (determinant === 0) {
    return;
  }
  // The shape's corners in tile units, to know which tiles it covers.
  const inverse = (x: number, y: number): DrawPoint => {
    const dx = x - t.e;
    const dy = y - t.f;
    return { x: (t.d * dx - t.c * dy) / determinant, y: (-t.b * dx + t.a * dy) / determinant };
  };
  let [u0, v0, u1, v1] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const command of mark.commands) {
    if (command.op !== "close") {
      const p = inverse(command.x, command.y);
      [u0, v0, u1, v1] = [
        Math.min(u0, p.x),
        Math.min(v0, p.y),
        Math.max(u1, p.x),
        Math.max(v1, p.y)
      ];
    }
  }
  const [i0, j0, i1, j1] = [Math.floor(u0), Math.floor(v0), Math.ceil(u1), Math.ceil(v1)];
  const tiles = (i1 - i0) * (j1 - j0);
  stream.save();
  applyClip(stream, { commands: mark.commands, rule: mark.fill?.rule ?? "nonzero" }, map);
  if (!Number.isFinite(tiles) || tiles > MAX_TILES || tiles <= 0) {
    if (mark.fill !== undefined) {
      stream.setFillColor(color(mark.fill.color));
      stream.rect(rect.x, rect.y, rect.width, rect.height).fill();
    }
    stream.restore();
    return;
  }
  // Counted, not stepped through the coordinates: at a large enough coordinate adding one changes nothing.
  const [columns, rows] = [i1 - i0, j1 - j0];
  for (let row = 0; row < rows; row++) {
    const j = j0 + row;
    for (let column = 0; column < columns; column++) {
      const i = i0 + column;
      drawImage(
        stream,
        {
          kind: "image",
          width: pattern.width,
          height: pattern.height,
          rgba: pattern.rgba,
          transform: { ...t, e: t.e + t.a * i + t.c * j, f: t.f + t.b * i + t.d * j },
          clip: []
        },
        rect,
        box,
        sx,
        sy,
        target
      );
    }
  }
  stream.restore();
}

function drawPath(
  stream: PdfContentStream,
  mark: MetafilePathMark,
  map: (x: number, y: number) => DrawPoint,
  lengthScale: number,
  rect: MetafileRect,
  sx: number,
  sy: number,
  box: MetafilePicture["bounds"],
  target: MetafileTarget,
  color: (value: MetafileColor) => PdfColor
): void {
  if (mark.pattern !== undefined) {
    drawPattern(stream, mark, map, rect, box, sx, sy, target, color);
  } else if (mark.fill !== undefined) {
    stream.save();
    setAlpha(stream, mark.fill.alpha, target);
    // Every state operator before the path: none may come between a path and the operator that paints it.
    stream.setFillColor(color(mark.fill.color));
    tracePath(stream, mark.commands, map);
    if (mark.fill.rule === "evenodd") {
      stream.fillEvenOdd();
    } else {
      stream.fill();
    }
    stream.restore();
  }
  if (mark.hatch !== undefined) {
    drawHatch(stream, mark, map, sx, sy, box, color);
  }
  if (mark.gradient !== undefined) {
    drawGradient(stream, mark, map, target, color);
  }
  if (mark.stroke !== undefined) {
    const stroke = mark.stroke;
    stream.save();
    setAlpha(stream, stroke.alpha, target);
    stream.setStrokeColor(color(stroke.color));
    stream.setLineWidth(stroke.width * lengthScale);
    stream.setLineCap(stroke.cap === "butt" ? 0 : stroke.cap === "round" ? 1 : 2);
    stream.setLineJoin(stroke.join === "miter" ? 0 : stroke.join === "round" ? 1 : 2);
    if (stroke.join === "miter") {
      const limit = Number.isFinite(stroke.miterLimit) ? Math.max(1, stroke.miterLimit) : 10;
      stream.raw(`${pdfNumber(limit)} M`);
    }
    // A dash of no length, or with a negative one, is not a dash PDF allows: the line is drawn solid.
    const dash = stroke.dash;
    if (
      dash !== undefined &&
      dash.length > 0 &&
      dash.every(length => Number.isFinite(length) && length >= 0) &&
      dash.some(length => length > 0)
    ) {
      stream.setDashPattern(dash.map(length => length * lengthScale));
    }
    tracePath(stream, mark.commands, map);
    stream.stroke();
    stream.restore();
  }
}

/** A hatched fill: the shape as a clip, then its lines across the picture every eight device pixels. */
function drawHatch(
  stream: PdfContentStream,
  mark: MetafilePathMark,
  map: (x: number, y: number) => DrawPoint,
  sx: number,
  sy: number,
  box: MetafilePicture["bounds"],
  color: (value: MetafileColor) => PdfColor
): void {
  const hatch = mark.hatch!;
  stream.save();
  applyClip(stream, { commands: mark.commands, rule: mark.fill?.rule ?? "nonzero" }, map);
  stream.setStrokeColor(color(hatch.color));
  stream.setLineWidth(Math.sqrt(Math.abs(sx * sy)));
  // Lines on the device grid, from the picture's origin, across the part of the picture the shape covers.
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const command of mark.commands) {
    if (command.op !== "close") {
      left = Math.min(left, command.x);
      top = Math.min(top, command.y);
      right = Math.max(right, command.x);
      bottom = Math.max(bottom, command.y);
    }
  }
  left = Math.max(left, box.x);
  top = Math.max(top, box.y);
  right = Math.min(right, box.x + box.width);
  bottom = Math.min(bottom, box.y + box.height);
  const x0 = Math.floor(left / HATCH_SPACING) * HATCH_SPACING;
  const y0 = Math.floor(top / HATCH_SPACING) * HATCH_SPACING;
  const x1 = right;
  const y1 = bottom;
  // A whole number of steps, so the diagonals fall on the device grid wherever the shape ends.
  const span = Math.ceil((x1 - x0 + (y1 - y0)) / HATCH_SPACING) * HATCH_SPACING;
  // Past that many lines, a hatch no page could show line by line: the shape is left as its fill drew it.
  if (!(span >= 0) || span / HATCH_SPACING > MAX_HATCH_LINES) {
    stream.restore();
    return;
  }
  const line = (ax: number, ay: number, bx: number, by: number): void => {
    const a = map(ax, ay);
    const b = map(bx, by);
    stream.moveTo(a.x, a.y).lineTo(b.x, b.y);
  };
  // Lines counted, not stepped through the coordinates: at a large enough coordinate adding eight changes nothing.
  const count = (length: number): number => Math.floor(length / HATCH_SPACING) + 1;
  for (const direction of hatch.lines) {
    if (direction === "horizontal") {
      for (let index = 0; index < count(y1 - y0); index++) {
        const y = y0 + index * HATCH_SPACING;
        line(x0, y + 0.5, x1, y + 0.5);
      }
    } else if (direction === "vertical") {
      for (let index = 0; index < count(x1 - x0); index++) {
        const x = x0 + index * HATCH_SPACING;
        line(x + 0.5, y0, x + 0.5, y1);
      }
    } else {
      // "down" runs from top left to bottom right, "up" from bottom left to top right.
      for (let index = 0; index < count(2 * span); index++) {
        const offset = -span + index * HATCH_SPACING;
        if (direction === "down") {
          line(x0 + offset, y0, x0 + offset + span, y0 + span);
        } else {
          line(x0 + offset, y0 + span, x0 + offset + span, y0);
        }
      }
    }
  }
  stream.stroke();
  stream.restore();
}

function drawText(
  stream: PdfContentStream,
  mark: MetafileTextMark,
  map: (x: number, y: number) => DrawPoint,
  lengthScale: number,
  sx: number,
  sy: number,
  target: MetafileTarget,
  color: (value: MetafileColor) => PdfColor
): void {
  // The size along the text's own up direction, so a picture stretched more one way than the other keeps the glyphs
  // the height the device showed.
  const radians = (mark.angle * Math.PI) / 180;
  const along = { x: Math.cos(radians), y: -Math.sin(radians) };
  const up = { x: -Math.sin(radians), y: -Math.cos(radians) };
  const fontSize = mark.size * Math.hypot(up.x * sx, up.y * sy);
  if (!(fontSize > 0)) {
    return;
  }
  // The baseline's direction on the page, which a stretch can turn.
  const pageAlong = { x: along.x * sx, y: -along.y * sy };
  const rotation = (Math.atan2(pageAlong.y, pageAlong.x) * 180) / Math.PI;
  const resourceName = target.fontManager.resolveFont(mark.family, mark.bold, mark.italic);
  stream.save();
  stream.setFillColor(color(mark.color));
  setAlpha(stream, mark.alpha, target);
  const runs: { text: string; offset: number; rise: number }[] =
    mark.advances === undefined
      ? [{ text: mark.text, offset: 0, rise: 0 }]
      : characters(mark.text).map(({ text, index }) => ({
          text,
          offset: mark.advances![index] ?? 0,
          rise: mark.rises?.[index] ?? 0
        }));
  for (const run of runs) {
    if (run.text.trim() === "" && runs.length > 1) {
      continue;
    }
    const at = map(
      mark.x + along.x * run.offset + up.x * run.rise,
      mark.y + along.y * run.offset + up.y * run.rise
    );
    emitTextBlock(
      stream,
      {
        text: run.text,
        x: at.x,
        y: at.y,
        type1ResourceName: resourceName,
        fontSize,
        anchor: mark.anchor,
        lineHeightFactor: 1,
        rotation
      },
      target.fontManager
    );
  }
  stream.restore();
  if (mark.underline || mark.strikeout) {
    const width =
      mark.advances !== undefined && mark.advances.length > 0
        ? mark.advances[mark.advances.length - 1]! + mark.size * 0.5
        : measureTextWidthPx(mark.text, {
            name: mark.family,
            size: mark.size * 0.75,
            bold: mark.bold,
            italic: mark.italic
          });
    const start = mark.anchor === "start" ? 0 : mark.anchor === "middle" ? -width / 2 : -width;
    stream.save();
    stream.setStrokeColor(color(mark.color));
    stream.setLineWidth(Math.max(0.5, (mark.size / 14) * lengthScale));
    // Below the baseline for an underline, at a third of the em above it for a strike-out, as Arial puts them.
    for (const rise of [
      ...(mark.underline ? [-mark.size * 0.1] : []),
      ...(mark.strikeout ? [mark.size * 0.3] : [])
    ]) {
      const a = map(mark.x + along.x * start + up.x * rise, mark.y + along.y * start + up.y * rise);
      const b = map(
        mark.x + along.x * (start + width) + up.x * rise,
        mark.y + along.y * (start + width) + up.y * rise
      );
      stream.moveTo(a.x, a.y).lineTo(b.x, b.y);
    }
    stream.stroke();
    stream.restore();
  }
}

/** A run's characters with the UTF-16 index each starts at, which is what the record's advances count. */
function characters(text: string): { text: string; index: number }[] {
  const out: { text: string; index: number }[] = [];
  let index = 0;
  for (const character of text) {
    out.push({ text: character, index });
    index += character.length;
  }
  return out;
}

function drawImage(
  stream: PdfContentStream,
  mark: MetafileImageMark,
  rect: MetafileRect,
  box: MetafilePicture["bounds"],
  sx: number,
  sy: number,
  target: MetafileTarget
): void {
  const name = target.addImage(mark);
  // The image XObject's unit square has its origin at the bottom left; the mark's at the top left. Device to page is
  // `(x, y) ↦ (rect.x + (x − box.x)·sx, rect.y + rect.height − (y − box.y)·sy)`.
  const t = mark.transform;
  // Unit square (u, v) with v up ↦ the mark's (u, 1 − v) ↦ device ↦ page.
  const a = t.a * sx;
  const b = -t.b * sy;
  const c = -t.c * sx;
  const d = t.d * sy;
  const e = rect.x + (t.c + t.e - box.x) * sx;
  const f = rect.y + rect.height - (t.d + t.f - box.y) * sy;
  stream.save();
  stream.concat(a, b, c, d, e, f);
  stream.doXObject(name);
  stream.restore();
}

/**
 * The pictures of the pages' metafiles, read once each, their text tracked by the font manager before its resources
 * are written — as a vector chart's labels are. A picture is drawn once per page it is on, at the place it has there.
 */
export type MetafileCache = WeakMap<Uint8Array, MetafilePicture>;

export function preflightMetafiles(
  images: Iterable<{ readonly data: Uint8Array; readonly format: string }>,
  fontManager: FontManager
): MetafileCache {
  const cache: MetafileCache = new WeakMap();
  for (const image of images) {
    if (!isMetafileFormat(image.format) || cache.has(image.data)) {
      continue;
    }
    const picture = readMetafile(image.data, image.format);
    if (picture === undefined) {
      continue;
    }
    cache.set(image.data, picture);
    const stream = new PdfContentStream();
    drawMetafile(
      picture,
      { x: 0, y: 0, width: picture.bounds.width, height: picture.bounds.height },
      { stream, fontManager, alphaValues: new Set(), addImage: () => "Preflight" }
    );
    stream.runPreflight();
  }
  return cache;
}

/** Bands a gradient is drawn in: enough that no step between two shows at any size a page prints. */
const GRADIENT_BANDS = 128;

/**
 * A gradient fill, as bands of solid colour inside the shape: strips across the axis of a linear one, copies of the
 * path shrunk toward its centre for a path one. A content stream can shade natively, but a shading is a resource the
 * page has to name, and the bands are the same picture with nothing added to the page's resources.
 */
function drawGradient(
  stream: PdfContentStream,
  mark: MetafilePathMark,
  map: (x: number, y: number) => DrawPoint,
  target: MetafileTarget,
  color: (value: MetafileColor) => PdfColor
): void {
  const gradient = mark.gradient!;
  const at = (offset: number): { color: MetafileColor; alpha: number } =>
    stopAt(gradient.stops, offset);
  stream.save();
  applyClip(stream, { commands: mark.commands, rule: mark.fill?.rule ?? "nonzero" }, map);
  if (gradient.kind === "linear") {
    const { from, to } = gradient;
    const axis = { x: to.x - from.x, y: to.y - from.y };
    const length = Math.hypot(axis.x, axis.y);
    if (length === 0) {
      stream.restore();
      return;
    }
    const unit = { x: axis.x / length, y: axis.y / length };
    const normal = { x: -unit.y, y: unit.x };
    // Far enough along the normal to cross the whole shape, and past both ends, which keep their end colours.
    const reach = shapeExtent(mark.commands, from) + length;
    const band = (
      start: number,
      end: number,
      offset: number,
      paint: { color: MetafileColor; alpha: number } = at(offset)
    ): void => {
      const { color: c, alpha } = paint;
      const corners = [
        {
          x: from.x + unit.x * start + normal.x * reach,
          y: from.y + unit.y * start + normal.y * reach
        },
        {
          x: from.x + unit.x * end + normal.x * reach,
          y: from.y + unit.y * end + normal.y * reach
        },
        {
          x: from.x + unit.x * end - normal.x * reach,
          y: from.y + unit.y * end - normal.y * reach
        },
        {
          x: from.x + unit.x * start - normal.x * reach,
          y: from.y + unit.y * start - normal.y * reach
        }
      ].map(p => map(p.x, p.y));
      stream.save();
      setAlpha(stream, alpha, target);
      stream.setFillColor(color(c));
      stream.moveTo(corners[0]!.x, corners[0]!.y);
      for (const corner of corners.slice(1)) {
        stream.lineTo(corner.x, corner.y);
      }
      stream.closePath().fill();
      stream.restore();
    };
    // Each band a hair wider than its step, so no seam of the background shows between two.
    const step = length / GRADIENT_BANDS;
    if (gradient.wrap === "clamp") {
      band(-reach, 0, 0);
      for (let index = 0; index < GRADIENT_BANDS; index++) {
        band(index * step, (index + 1) * step + step * 0.25, (index + 0.5) / GRADIENT_BANDS);
      }
      band(length, length + reach, 1);
    } else {
      // Repeated across the whole shape, every other repeat reversed when mirrored.
      const first = Math.floor(-reach / length);
      const last = Math.ceil(reach / length);
      // Repeats too fine to tell apart on any page: the shape takes the stops' average.
      if (!(last - first <= MAX_GRADIENT_REPEATS)) {
        const samples = Array.from({ length: GRADIENT_BANDS }, (_, index) =>
          at((index + 0.5) / GRADIENT_BANDS)
        );
        const mean = (pick: (sample: (typeof samples)[number]) => number): number =>
          samples.reduce((sum, sample) => sum + pick(sample), 0) / samples.length;
        band(-reach, reach + length, 0, {
          color: { r: mean(s => s.color.r), g: mean(s => s.color.g), b: mean(s => s.color.b) },
          alpha: mean(s => s.alpha)
        });
        stream.restore();
        return;
      }
      // Fewer bands a repeat when there are many repeats, so the stream stays bounded.
      const bands = Math.max(
        4,
        Math.min(GRADIENT_BANDS, Math.floor(16384 / Math.max(1, last - first)))
      );
      const repeatStep = length / bands;
      for (let repeat = first; repeat < last; repeat++) {
        const reversed = gradient.wrap === "mirror" && repeat % 2 !== 0;
        for (let index = 0; index < bands; index++) {
          const start = repeat * length + index * repeatStep;
          const offset = (index + 0.5) / bands;
          band(start, start + repeatStep * 1.25, reversed ? 1 - offset : offset);
        }
      }
    }
  } else {
    const { center } = gradient;
    for (let index = 0; index < GRADIENT_BANDS; index++) {
      const shrink = 1 - index / GRADIENT_BANDS;
      const { color: c, alpha } = at(index / GRADIENT_BANDS);
      stream.save();
      setAlpha(stream, alpha, target);
      stream.setFillColor(color(c));
      tracePath(stream, scaledToward(mark.commands, center, shrink), map);
      stream.fill();
      stream.restore();
    }
  }
  stream.restore();
}

function stopAt(
  stops: readonly { offset: number; color: MetafileColor; alpha: number }[],
  offset: number
): { color: MetafileColor; alpha: number } {
  if (stops.length === 0) {
    return { color: { r: 0, g: 0, b: 0 }, alpha: 1 };
  }
  if (offset <= stops[0]!.offset) {
    return stops[0]!;
  }
  for (let index = 1; index < stops.length; index++) {
    const [a, b] = [stops[index - 1]!, stops[index]!];
    if (offset <= b.offset) {
      const t = b.offset === a.offset ? 0 : (offset - a.offset) / (b.offset - a.offset);
      const mix = (u: number, v: number): number => u + (v - u) * t;
      return {
        color: {
          r: mix(a.color.r, b.color.r),
          g: mix(a.color.g, b.color.g),
          b: mix(a.color.b, b.color.b)
        },
        alpha: mix(a.alpha, b.alpha)
      };
    }
  }
  return stops[stops.length - 1]!;
}

/** The farthest any point of the path lies from `origin`. */
function shapeExtent(commands: readonly DrawPathCommand[], origin: DrawPoint): number {
  let extent = 0;
  for (const command of commands) {
    if (command.op !== "close") {
      extent = Math.max(extent, Math.hypot(command.x - origin.x, command.y - origin.y));
    }
  }
  return extent;
}

function scaledToward(
  commands: readonly DrawPathCommand[],
  center: DrawPoint,
  scale: number
): DrawPathCommand[] {
  const s = (x: number, y: number): DrawPoint => ({
    x: center.x + (x - center.x) * scale,
    y: center.y + (y - center.y) * scale
  });
  return commands.map(command => {
    switch (command.op) {
      case "move":
      case "line":
        return { op: command.op, ...s(command.x, command.y) };
      case "cubic": {
        const c1 = s(command.x1, command.y1);
        const c2 = s(command.x2, command.y2);
        const end = s(command.x, command.y);
        return { op: "cubic", x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y };
      }
      default:
        return command;
    }
  });
}
