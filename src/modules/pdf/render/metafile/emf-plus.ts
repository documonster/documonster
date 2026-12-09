/**
 * EMF+ records ([MS-EMFPLUS]), carried in an EMF's comment records: GDI+'s drawing, with its own objects (brushes,
 * pens, paths, regions, images, fonts, string formats), its own world and page transforms, its own clip — and alpha
 * in every colour, gradients and anti-aliasing, which is why an Office application writes it.
 *
 * An EMF+ file is played instead of the GDI records beside it: a dual file's GDI records draw the same picture with
 * less (no alpha, no gradients, arrows turned into polygons), and an EMF+-only file has none. The GDI records between
 * `EmfPlusGetDC` and the next EMF+ record are the exception — GDI+ handed the device context to GDI there — and are
 * played among these.
 *
 * Drawn approximately, and reported in `skipped`: a texture brush of a metafile as grey, a custom line cap as an arrow
 * head, a glyph run given by glyph index rather than by character, a region combined by union or exclusive-or as the
 * union of its parts.
 */

import { decodeRasterImage } from "@archive/raster-decode";
import { KAPPA, type DrawPathCommand, type DrawPoint } from "@draw/types";
import { averageColor } from "@pdf/render/metafile/bitmap";
import {
  applyMatrix,
  complement,
  HATCHES,
  PEN_WIDTH_DASHES,
  IDENTITY_MATRIX,
  multiplyMatrix,
  type GdiPlayer,
  type Matrix
} from "@pdf/render/metafile/gdi";
import type {
  MetafileClip,
  MetafileColor,
  MetafileGradient,
  MetafileGradientStop,
  MetafileMark,
  MetafilePicture,
  MetafileStroke
} from "@pdf/render/metafile/picture";
import { measureTextWidthPx } from "@utils/text-measure";

/** A brush as EMF+ defines one, resolved to what a mark can paint. */
type PlusBrush =
  | { readonly kind: "solid"; readonly color: MetafileColor; readonly alpha: number }
  | {
      readonly kind: "hatch";
      readonly style: number;
      readonly fore: MetafileColor;
      readonly foreAlpha: number;
      readonly back: MetafileColor;
      readonly backAlpha: number;
    }
  | {
      readonly kind: "texture";
      readonly image: {
        readonly width: number;
        readonly height: number;
        readonly rgba: Uint8Array;
      };
      readonly transform: Matrix;
      /** Its average colour, for a pen or text drawn with it. */
      readonly color: MetafileColor;
    }
  | {
      readonly kind: "linear";
      readonly rect: { x: number; y: number; width: number; height: number };
      readonly transform: Matrix;
      readonly stops: readonly MetafileGradientStop[];
      readonly wrap: "clamp" | "tile" | "mirror";
    }
  | {
      readonly kind: "path";
      readonly center: DrawPoint;
      readonly transform: Matrix;
      readonly stops: readonly MetafileGradientStop[];
      readonly boundary: readonly DrawPathCommand[];
    };

interface PlusPen {
  readonly kind: "pen";
  readonly width: number;
  readonly unit: number;
  readonly startCap: number;
  readonly endCap: number;
  readonly join: number;
  readonly miterLimit: number;
  readonly dashStyle: number;
  readonly dash?: readonly number[];
  readonly brush: PlusBrush;
}

interface PlusPath {
  readonly kind: "path";
  /** In world units. */
  readonly commands: readonly DrawPathCommand[];
}

/** A region: the intersection of clip paths it amounts to, in world units, or "everywhere". */
interface PlusRegion {
  readonly kind: "region";
  readonly clips: readonly WorldClip[] | "infinite";
}

interface WorldClip {
  readonly commands: readonly DrawPathCommand[];
  readonly rule: "nonzero" | "evenodd";
  /**
   * For a union, the clips it is the union of: `commands` covers their overlaps twice, which a clip draws but an
   * exclusion cannot, so a union is excluded part by part.
   */
  readonly parts?: readonly WorldClip[];
}

/**
 * Everywhere but `clips`, an intersection, as clips to intersect — or `undefined` when that is not something clips
 * can say: everywhere but an intersection is a union of exclusions. Exact for a union of rectangles and even-odd
 * paths, which are what an EMF+ region is made of.
 */
function excluded(clips: readonly WorldClip[]): WorldClip[] | undefined {
  if (clips.length !== 1) {
    return undefined;
  }
  return (clips[0]!.parts ?? clips).map(part => complement(part.commands));
}

type PlusImage =
  | {
      readonly kind: "bitmap";
      readonly width: number;
      readonly height: number;
      readonly rgba: Uint8Array;
    }
  | { readonly kind: "metafile"; readonly picture: MetafilePicture };

interface PlusFont {
  readonly kind: "font";
  readonly size: number;
  readonly unit: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strikeout: boolean;
  readonly family: string;
}

interface PlusFormat {
  readonly kind: "format";
  readonly flags: number;
  /** 0 near, 1 centre, 2 far. */
  readonly align: number;
  readonly lineAlign: number;
}

type PlusObject =
  | { readonly kind: "brush"; readonly brush: PlusBrush }
  | PlusPen
  | PlusPath
  | PlusRegion
  | { readonly kind: "image"; readonly image: PlusImage }
  | PlusFont
  | PlusFormat
  | { readonly kind: "other" };

interface GraphicsState {
  world: Matrix;
  pageUnit: number;
  pageScale: number;
  /** In device units. */
  clip: MetafileClip[];
}

/** What the EMF+ records of one file have set up so far, carried from one comment record to the next. */
export interface EmfPlusState {
  /** Set once the header is read: EMF+ is then what draws, and GDI only inside a `GetDC` span. */
  headerRead?: boolean;
  readonly objects: Map<number, PlusObject>;
  readonly saved: Map<number, GraphicsState>;
  graphics?: GraphicsState;
  /** The DPI the header gives the reference device. */
  dpi?: DrawPoint;
  /** An object whose data continues in later records: its id, its type and the bytes so far. */
  pending?: { id: number; type: number; total: number; parts: Uint8Array[]; size: number };
}

/** Creates the state for a file's first EMF+ record. */
export function createEmfPlusState(): EmfPlusState {
  return { objects: new Map(), saved: new Map() };
}

/** Play one comment record's EMF+ records. `getDc` says whether the last of them handed drawing to GDI. */
export function playEmfPlus(
  records: Uint8Array,
  gdi: GdiPlayer,
  state: EmfPlusState,
  readNested: (bytes: Uint8Array) => MetafilePicture | undefined
): { getDc: boolean } {
  const view = new DataView(records.buffer, records.byteOffset, records.byteLength);
  let getDc = false;
  let at = 0;
  while (at + 12 <= records.length) {
    const type = view.getUint16(at, true);
    const flags = view.getUint16(at + 2, true);
    const size = view.getUint32(at + 4, true);
    const dataSize = view.getUint32(at + 8, true);
    if (size < 12 || at + size > records.length) {
      break;
    }
    const data = records.subarray(at + 12, at + 12 + Math.min(dataSize, size - 12));
    getDc = type === 0x4004;
    try {
      playRecord(type, flags, data, gdi, state, readNested);
    } catch (error) {
      if (!(error instanceof RangeError)) {
        throw error;
      }
      gdi.skipped.add("an EMF+ record cut short");
    }
    at += size;
  }
  return { getDc };
}

/** Units, as the device pixels one of them is at `dpi`: world (0) and display (1) and pixel (2) are one. */
function unitPixels(unit: number, dpi: number): number {
  switch (unit) {
    case 3:
      return dpi / 72;
    case 4:
      return dpi;
    case 5:
      return dpi / 300;
    case 6:
      return dpi / 25.4;
    default:
      return 1;
  }
}

function transformCommands(commands: readonly DrawPathCommand[], m: Matrix): DrawPathCommand[] {
  return commands.map(command => {
    switch (command.op) {
      case "move":
      case "line":
        return { op: command.op, ...applyMatrix(m, command.x, command.y) };
      case "cubic": {
        const c1 = applyMatrix(m, command.x1, command.y1);
        const c2 = applyMatrix(m, command.x2, command.y2);
        const end = applyMatrix(m, command.x, command.y);
        return { op: "cubic", x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y };
      }
      default:
        return command;
    }
  });
}

/** An `EmfPlusARGB`: blue, green, red, alpha, as a little-endian `0xAARRGGBB`. */
function argb(value: number): { color: MetafileColor; alpha: number } {
  return {
    color: {
      r: ((value >>> 16) & 0xff) / 255,
      g: ((value >>> 8) & 0xff) / 255,
      b: (value & 0xff) / 255
    },
    alpha: ((value >>> 24) & 0xff) / 255
  };
}

/** A reader over one record's data. */
class Reader {
  private readonly view: DataView;
  at = 0;

  constructor(readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get remaining(): number {
    return this.bytes.length - this.at;
  }

  u8(): number {
    return this.view.getUint8(this.at++);
  }

  u16(): number {
    const value = this.view.getUint16(this.at, true);
    this.at += 2;
    return value;
  }

  i16(): number {
    const value = this.view.getInt16(this.at, true);
    this.at += 2;
    return value;
  }

  u32(): number {
    const value = this.view.getUint32(this.at, true);
    this.at += 4;
    return value;
  }

  i32(): number {
    const value = this.view.getInt32(this.at, true);
    this.at += 4;
    return value;
  }

  f32(): number {
    const value = this.view.getFloat32(this.at, true);
    this.at += 4;
    return value;
  }

  take(count: number): Uint8Array {
    const out = this.bytes.subarray(this.at, this.at + count);
    if (out.length < count) {
      throw new RangeError("record data cut short");
    }
    this.at += count;
    return out;
  }

  matrix(): Matrix {
    return {
      a: this.f32(),
      b: this.f32(),
      c: this.f32(),
      d: this.f32(),
      e: this.f32(),
      f: this.f32()
    };
  }

  rectF(): { x: number; y: number; width: number; height: number } {
    return { x: this.f32(), y: this.f32(), width: this.f32(), height: this.f32() };
  }

  /** A rectangle, in 16-bit integers when the record says it is compressed. */
  rect(compressed: boolean): { x: number; y: number; width: number; height: number } {
    return compressed
      ? { x: this.i16(), y: this.i16(), width: this.i16(), height: this.i16() }
      : this.rectF();
  }

  /**
   * `count` points: floats, 16-bit integers when compressed, or — relative — each an offset from the one before in a
   * 7- or 15-bit signed integer (`EmfPlusPointR`).
   */
  points(count: number, compressed: boolean, relative: boolean): DrawPoint[] {
    const out: DrawPoint[] = [];
    let previous = { x: 0, y: 0 };
    for (let index = 0; index < count; index++) {
      let point: DrawPoint;
      if (relative) {
        const value = (): number => {
          const first = this.u8();
          if ((first & 0x80) === 0) {
            return (first << 25) >> 25;
          }
          const second = this.u8();
          return ((((first & 0x7f) << 8) | second) << 17) >> 17;
        };
        const dx = value();
        const dy = value();
        point = { x: previous.x + dx, y: previous.y + dy };
      } else if (compressed) {
        point = { x: this.i16(), y: this.i16() };
      } else {
        point = { x: this.f32(), y: this.f32() };
      }
      out.push(point);
      previous = point;
    }
    return out;
  }

  utf16(count: number): string {
    let text = "";
    for (let index = 0; index < count; index++) {
      text += String.fromCharCode(this.u16());
    }
    return text;
  }
}

function playRecord(
  type: number,
  flags: number,
  data: Uint8Array,
  gdi: GdiPlayer,
  state: EmfPlusState,
  readNested: (bytes: Uint8Array) => MetafilePicture | undefined
): void {
  const r = new Reader(data);
  if (type === 0x4001) {
    // Header: version, the flags (bit 0: the reference device was a video display), then its DPI. Whether the file's
    // GDI records draw the picture too is the record's own flags' bit 0, and they are not played either way: EMF+
    // draws more.
    r.u32();
    r.u32();
    state.headerRead = true;
    const dpi = { x: r.u32() || 96, y: r.u32() || 96 };
    state.dpi = dpi;
    state.graphics = { world: IDENTITY_MATRIX, pageUnit: 2, pageScale: 1, clip: [] };
    return;
  }
  const g = (state.graphics ??= { world: IDENTITY_MATRIX, pageUnit: 2, pageScale: 1, clip: [] });
  const dpi = state.dpi ?? { x: 96, y: 96 };
  const context = new PlusContext(gdi, state, g, dpi, readNested);
  context.play(type, flags, r);
}

class PlusContext {
  constructor(
    private readonly gdi: GdiPlayer,
    private readonly state: EmfPlusState,
    private readonly g: GraphicsState,
    private readonly dpi: DrawPoint,
    private readonly readNested: (bytes: Uint8Array) => MetafilePicture | undefined
  ) {}

  /**
   * World to device: the world transform, then the page transform. GDI+'s device pixels are the EMF reference
   * device's own; the header's DPI only says how many of them a fixed unit (a point, an inch) is.
   */
  private device(): Matrix {
    const page = this.g.pageScale * unitPixels(this.g.pageUnit, this.dpi.x);
    const pageY = this.g.pageScale * unitPixels(this.g.pageUnit, this.dpi.y);
    return multiplyMatrix({ a: page, b: 0, c: 0, d: pageY, e: 0, f: 0 }, this.g.world);
  }

  private object<K extends PlusObject["kind"]>(
    id: number,
    kind: K
  ): Extract<PlusObject, { kind: K }> | undefined {
    const found = this.state.objects.get(id);
    return found?.kind === kind ? (found as Extract<PlusObject, { kind: K }>) : undefined;
  }

  /** The brush a record names: a colour in the id itself when `S` (0x8000) is set, else a brush object. */
  private brush(flags: number, id: number): PlusBrush | undefined {
    if ((flags & 0x8000) !== 0) {
      return { kind: "solid", ...argb(id) };
    }
    return this.object(id, "brush")?.brush;
  }

  play(type: number, flags: number, r: Reader): void {
    const g = this.g;
    const compressed = (flags & 0x4000) !== 0;
    const relative = (flags & 0x0800) !== 0;
    switch (type) {
      case 0x4008:
        this.readObject(flags, r);
        return;
      case 0x4009: {
        // Clear: the whole picture painted with the colour.
        const { color, alpha } = argb(r.u32());
        this.gdi.push({
          kind: "path",
          commands: rectangle(-1e6, -1e6, 2e6, 2e6),
          fill: { color, rule: "nonzero", alpha },
          clip: g.clip
        });
        return;
      }
      case 0x400a: {
        const brush = this.brush(flags, r.u32());
        const count = r.u32();
        const commands: DrawPathCommand[] = [];
        for (let index = 0; index < count; index++) {
          const rect = r.rect(compressed);
          commands.push(...rectangle(rect.x, rect.y, rect.width, rect.height));
        }
        this.fill(commands, brush, "nonzero");
        return;
      }
      case 0x400b: {
        const pen = this.object(flags & 0xff, "pen");
        const count = r.u32();
        for (let index = 0; index < count; index++) {
          const rect = r.rect(compressed);
          this.stroke(rectangle(rect.x, rect.y, rect.width, rect.height), pen);
        }
        return;
      }
      case 0x400c: {
        const brush = this.brush(flags, r.u32());
        const points = r.points(r.u32(), compressed, relative);
        this.fill(polyline(points, true), brush, (flags & 0x2000) !== 0 ? "nonzero" : "evenodd");
        return;
      }
      case 0x400d: {
        const pen = this.object(flags & 0xff, "pen");
        const points = r.points(r.u32(), compressed, relative);
        this.stroke(polyline(points, (flags & 0x2000) !== 0), pen);
        return;
      }
      case 0x400e: {
        const brush = this.brush(flags, r.u32());
        const rect = r.rect(compressed);
        this.fill(ellipse(rect), brush, "nonzero");
        return;
      }
      case 0x400f: {
        const pen = this.object(flags & 0xff, "pen");
        this.stroke(ellipse(r.rect(compressed)), pen);
        return;
      }
      case 0x4010: {
        const brush = this.brush(flags, r.u32());
        const start = r.f32();
        const sweep = r.f32();
        this.fill(arc(r.rect(compressed), start, sweep, "pie"), brush, "nonzero");
        return;
      }
      case 0x4011:
      case 0x4012: {
        const pen = this.object(flags & 0xff, "pen");
        const start = r.f32();
        const sweep = r.f32();
        this.stroke(arc(r.rect(compressed), start, sweep, type === 0x4011 ? "pie" : "arc"), pen);
        return;
      }
      case 0x4013: {
        const region = this.object(flags & 0xff, "region");
        const brush = this.brush(flags, r.u32());
        if (region !== undefined) {
          this.fillRegion(region, brush);
        }
        return;
      }
      case 0x4014: {
        const path = this.object(flags & 0xff, "path");
        const brush = this.brush(flags, r.u32());
        if (path !== undefined) {
          this.fill(path.commands, brush, "evenodd");
        }
        return;
      }
      case 0x4015: {
        const path = this.object(flags & 0xff, "path");
        const pen = this.object(r.u32() & 0xff, "pen");
        if (path !== undefined) {
          this.stroke(path.commands, pen);
        }
        return;
      }
      case 0x4016: {
        const brush = this.brush(flags, r.u32());
        const tension = r.f32();
        const points = r.points(r.u32(), compressed, relative);
        this.fill(
          cardinalSpline(points, tension, true),
          brush,
          (flags & 0x2000) !== 0 ? "nonzero" : "evenodd"
        );
        return;
      }
      case 0x4017: {
        const pen = this.object(flags & 0xff, "pen");
        const tension = r.f32();
        const points = r.points(r.u32(), compressed, relative);
        this.stroke(cardinalSpline(points, tension, true), pen);
        return;
      }
      case 0x4018: {
        const pen = this.object(flags & 0xff, "pen");
        const tension = r.f32();
        const offset = r.u32();
        const segments = r.u32();
        const points = r.points(r.u32(), compressed, false);
        const commands = cardinalSpline(points, tension, false);
        // The segments drawn: `segments` of them, from point `offset`. Each is a move-free cubic after the first move.
        const cubics = commands
          .filter(command => command.op === "cubic")
          .slice(offset, offset + segments);
        const startPoint = points[offset] ?? points[0];
        if (startPoint !== undefined && cubics.length > 0) {
          this.stroke([{ op: "move", ...startPoint }, ...cubics], pen);
        }
        return;
      }
      case 0x4019: {
        const pen = this.object(flags & 0xff, "pen");
        const points = r.points(r.u32(), compressed, relative);
        const commands: DrawPathCommand[] = [];
        if (points.length > 0) {
          commands.push({ op: "move", ...points[0]! });
        }
        for (let index = 1; index + 2 < points.length; index += 3) {
          const [c1, c2, end] = [points[index]!, points[index + 1]!, points[index + 2]!];
          commands.push({
            op: "cubic",
            x1: c1.x,
            y1: c1.y,
            x2: c2.x,
            y2: c2.y,
            x: end.x,
            y: end.y
          });
        }
        this.stroke(commands, pen);
        return;
      }
      case 0x401a:
      case 0x401b: {
        const image = this.object(flags & 0xff, "image")?.image;
        r.u32(); // image attributes
        r.u32(); // source unit
        const source = r.rectF();
        let corners: [DrawPoint, DrawPoint, DrawPoint];
        if (type === 0x401a) {
          const dest = r.rect(compressed);
          corners = [
            { x: dest.x, y: dest.y },
            { x: dest.x + dest.width, y: dest.y },
            { x: dest.x, y: dest.y + dest.height }
          ];
        } else {
          const points = r.points(r.u32(), compressed, relative);
          if (points.length < 3) {
            return;
          }
          corners = [points[0]!, points[1]!, points[2]!];
        }
        if (image !== undefined) {
          this.drawImage(image, source, corners);
        }
        return;
      }
      case 0x401c: {
        const font = this.object(flags & 0xff, "font");
        const brush = this.brush(flags, r.u32());
        const format = this.object(r.u32() & 0xff, "format");
        const length = r.u32();
        const layout = r.rectF();
        const text = r.utf16(length);
        if (font !== undefined) {
          this.drawString(text, font, brush, format, layout);
        }
        return;
      }
      case 0x4025:
        this.state.saved.set(r.u32(), { ...g });
        return;
      case 0x4026:
      case 0x4029: {
        const saved = this.state.saved.get(r.u32());
        if (saved !== undefined) {
          Object.assign(g, saved);
        }
        return;
      }
      case 0x4027: {
        // BeginContainer: the source rectangle (in the container's unit) mapped onto the destination (in world units).
        const dest = r.rectF();
        const source = r.rectF();
        const index = r.u32();
        this.state.saved.set(index, { ...g });
        const unit = unitPixels(flags & 0xff, this.dpi.x) / unitPixels(g.pageUnit, this.dpi.x);
        const sx = source.width === 0 ? 1 : (dest.width / source.width) * unit;
        const sy = source.height === 0 ? 1 : (dest.height / source.height) * unit;
        g.world = multiplyMatrix(g.world, {
          a: sx,
          b: 0,
          c: 0,
          d: sy,
          e: dest.x - source.x * sx,
          f: dest.y - source.y * sy
        });
        return;
      }
      case 0x4028:
        this.state.saved.set(r.u32(), { ...g });
        return;
      case 0x402a:
        g.world = r.matrix();
        return;
      case 0x402b:
        g.world = IDENTITY_MATRIX;
        return;
      case 0x402c:
        this.combineWorld(r.matrix(), flags);
        return;
      case 0x402d: {
        const [dx, dy] = [r.f32(), r.f32()];
        this.combineWorld({ a: 1, b: 0, c: 0, d: 1, e: dx, f: dy }, flags);
        return;
      }
      case 0x402e: {
        const [sx, sy] = [r.f32(), r.f32()];
        this.combineWorld({ a: sx, b: 0, c: 0, d: sy, e: 0, f: 0 }, flags);
        return;
      }
      case 0x402f: {
        const radians = (r.f32() * Math.PI) / 180;
        const [cos, sin] = [Math.cos(radians), Math.sin(radians)];
        this.combineWorld({ a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 }, flags);
        return;
      }
      case 0x4030:
        // Some writers leave the scale out; the unit alone is then the page transform.
        g.pageUnit = flags & 0xff;
        g.pageScale = r.remaining >= 4 ? r.f32() : 1;
        return;
      case 0x4031:
        g.clip = [];
        return;
      case 0x4032: {
        const rect = r.rectF();
        this.setClip(
          {
            kind: "region",
            clips: [
              { commands: rectangle(rect.x, rect.y, rect.width, rect.height), rule: "nonzero" }
            ]
          },
          (flags >> 8) & 0x0f
        );
        return;
      }
      case 0x4033: {
        const path = this.object(flags & 0xff, "path");
        if (path !== undefined) {
          this.setClip(
            { kind: "region", clips: [{ commands: path.commands, rule: "evenodd" }] },
            (flags >> 8) & 0x0f
          );
        }
        return;
      }
      case 0x4034: {
        const region = this.object(flags & 0xff, "region");
        if (region !== undefined) {
          this.setClip(region, (flags >> 8) & 0x0f);
        }
        return;
      }
      case 0x4035: {
        const [dx, dy] = [r.f32(), r.f32()];
        const m = this.device();
        const offset = { a: 1, b: 0, c: 0, d: 1, e: m.a * dx + m.c * dy, f: m.b * dx + m.d * dy };
        g.clip = g.clip.map(clip => ({
          ...clip,
          commands: transformCommands(clip.commands, offset)
        }));
        return;
      }
      case 0x4036:
        this.drawDriverString(flags, r);
        return;
      case 0x4037:
        // It names a path but no pen or brush — it paints with GDI's selected ones, which EMF+ has no record of.
        this.gdi.skipped.add(
          "an EMF+ stroke-and-fill of a path, which names no pen or brush to draw it with"
        );
        return;
      default:
        // The rendering hints (anti-aliasing, interpolation, compositing quality, the rendering origin) and the
        // terminal-server records change nothing a page draws.
        return;
    }
  }

  private combineWorld(m: Matrix, flags: number): void {
    // A (0x2000): applied after the world transform; otherwise before it.
    this.g.world =
      (flags & 0x2000) !== 0 ? multiplyMatrix(m, this.g.world) : multiplyMatrix(this.g.world, m);
  }

  /** A region as clip paths in device units, combined with the clip by `CombineMode`. */
  private setClip(region: PlusRegion, mode: number): void {
    const m = this.device();
    const toDevice = (clip: WorldClip): WorldClip => ({
      commands: transformCommands(clip.commands, m),
      rule: clip.rule,
      ...(clip.parts === undefined ? {} : { parts: clip.parts.map(toDevice) })
    });
    const clips: WorldClip[] | "infinite" =
      region.clips === "infinite" ? "infinite" : region.clips.map(toDevice);
    switch (mode) {
      case 0:
        this.g.clip = clips === "infinite" ? [] : clips;
        break;
      case 1:
        if (clips !== "infinite") {
          this.g.clip = [...this.g.clip, ...clips];
        }
        break;
      case 4:
        if (clips === "infinite") {
          this.g.clip = [{ commands: [], rule: "nonzero" }];
        } else {
          const outside = excluded(clips);
          if (outside === undefined) {
            this.gdi.skipped.add(
              "an EMF+ clip excluding an intersection, drawn with the clip it had"
            );
          } else {
            this.g.clip = [...this.g.clip, ...outside];
          }
        }
        break;
      default:
        this.gdi.skipped.add(
          "an EMF+ clip combined by union, exclusive-or or complement, drawn with the clip it had"
        );
    }
  }

  // -------------------------------------------------------------------------------------------------------------
  // Painting.
  // -------------------------------------------------------------------------------------------------------------

  private fill(
    commands: readonly DrawPathCommand[],
    brush: PlusBrush | undefined,
    rule: "nonzero" | "evenodd"
  ): void {
    if (brush === undefined || commands.length === 0) {
      return;
    }
    const m = this.device();
    const device = transformCommands(commands, m);
    const clip = this.g.clip;
    switch (brush.kind) {
      case "solid":
        if (brush.alpha > 0) {
          this.gdi.push({
            kind: "path",
            commands: device,
            fill: { color: brush.color, rule, alpha: brush.alpha },
            clip
          });
        }
        return;
      case "hatch":
        if (HATCHES[brush.style] === undefined) {
          // The other fifty styles are dot grids, bricks, weaves and shingles: lines across stand for them.
          this.gdi.skipped.add(`EMF+ hatch style ${brush.style}, drawn as horizontal lines`);
        }
        this.gdi.push({
          kind: "path",
          commands: device,
          ...(brush.backAlpha > 0
            ? { fill: { color: brush.back, rule, alpha: brush.backAlpha } }
            : {}),
          hatch: { color: brush.fore, lines: HATCHES[brush.style] ?? ["horizontal"] },
          clip
        });
        return;
      case "texture": {
        const t = multiplyMatrix(m, brush.transform);
        this.gdi.push({
          kind: "path",
          commands: device,
          fill: { color: brush.color, rule },
          pattern: {
            ...brush.image,
            transform: multiplyMatrix(t, {
              a: brush.image.width,
              b: 0,
              c: 0,
              d: brush.image.height,
              e: 0,
              f: 0
            })
          },
          clip
        });
        return;
      }
      case "linear": {
        const t = multiplyMatrix(m, brush.transform);
        const middle = brush.rect.y + brush.rect.height / 2;
        const gradient: MetafileGradient = {
          kind: "linear",
          from: applyMatrix(t, brush.rect.x, middle),
          to: applyMatrix(t, brush.rect.x + brush.rect.width, middle),
          stops: brush.stops,
          wrap: brush.wrap
        };
        this.gdi.push({
          kind: "path",
          commands: device,
          gradient,
          clip: [...clip, { commands: device, rule }]
        });
        return;
      }
      case "path": {
        const t = multiplyMatrix(m, brush.transform);
        // The gradient runs from the brush's own boundary to its centre; the shape filled only clips it.
        const boundary = transformCommands(brush.boundary, t);
        this.gdi.push({
          kind: "path",
          commands: boundary,
          gradient: {
            kind: "path",
            center: applyMatrix(t, brush.center.x, brush.center.y),
            stops: brush.stops
          },
          clip: [...clip, { commands: device, rule }]
        });
      }
    }
  }

  private fillRegion(region: PlusRegion, brush: PlusBrush | undefined): void {
    if (brush === undefined) {
      return;
    }
    const saved = this.g.clip;
    this.setClip(region, 1);
    this.fill(rectangle(-1e6, -1e6, 2e6, 2e6), brush, "nonzero");
    this.g.clip = saved;
  }

  private stroke(commands: readonly DrawPathCommand[], pen: PlusPen | undefined): void {
    if (pen === undefined || commands.length === 0) {
      return;
    }
    const m = this.device();
    const scale = Math.sqrt(Math.abs(m.a * m.d - m.b * m.c));
    // A width of 0 is the thinnest line the device draws.
    const width = pen.width === 0 ? 1 : this.toWorld(pen.width, pen.unit) * scale;
    const paint = brushPaint(pen.brush);
    if (paint.alpha === 0) {
      return;
    }
    const lineWidth = Math.max(width, 1e-3);
    const dash = pen.dash ?? PEN_WIDTH_DASHES[pen.dashStyle];
    const stroke: MetafileStroke = {
      color: paint.color,
      alpha: paint.alpha,
      width: lineWidth,
      ...(dash === undefined || pen.dashStyle === 0
        ? {}
        : { dash: dash.map(length => length * lineWidth) }),
      cap: CAPS[pen.startCap & 0x0f] ?? "butt",
      join: pen.join === 1 ? "bevel" : pen.join === 2 ? "round" : "miter",
      miterLimit: pen.miterLimit
    };
    const device = transformCommands(commands, m);
    this.gdi.push({ kind: "path", commands: device, stroke, clip: this.g.clip });
    this.drawCaps(device, pen, stroke);
  }

  /** Line caps that are shapes rather than ends — the anchors, and custom (arrow) caps — drawn at each open end. */
  private drawCaps(device: readonly DrawPathCommand[], pen: PlusPen, stroke: MetafileStroke): void {
    const ends = openEnds(device);
    if (ends === undefined) {
      return;
    }
    const caps: [number, DrawPoint, DrawPoint][] = [
      [pen.startCap, ends.start, ends.startDirection],
      [pen.endCap, ends.end, ends.endDirection]
    ];
    for (const [cap, point, direction] of caps) {
      if (cap === 0xff) {
        this.gdi.skipped.add("an EMF+ custom line cap, drawn as an arrow head");
      }
      const shape = capShape(cap, point, direction, stroke.width);
      if (shape !== undefined) {
        this.gdi.push({
          kind: "path",
          commands: shape,
          fill: { color: stroke.color, rule: "nonzero", alpha: stroke.alpha ?? 1 },
          clip: this.g.clip
        });
      }
    }
  }

  private drawImage(
    image: PlusImage,
    source: { x: number; y: number; width: number; height: number },
    corners: [DrawPoint, DrawPoint, DrawPoint]
  ): void {
    const m = this.device();
    const [p0, p1, p2] = corners.map(point => applyMatrix(m, point.x, point.y)) as [
      DrawPoint,
      DrawPoint,
      DrawPoint
    ];
    const place: Matrix = {
      a: p1.x - p0.x,
      b: p1.y - p0.y,
      c: p2.x - p0.x,
      d: p2.y - p0.y,
      e: p0.x,
      f: p0.y
    };
    if (image.kind === "bitmap") {
      const cropped = cropPixels(image, source);
      this.gdi.push({
        kind: "image",
        width: cropped.width,
        height: cropped.height,
        rgba: cropped.rgba,
        transform: place,
        clip: this.g.clip
      });
      return;
    }
    // A metafile: its marks, its box mapped onto the unit square, then onto the destination.
    const b = image.picture.bounds;
    const fit = multiplyMatrix(place, {
      a: 1 / b.width,
      b: 0,
      c: 0,
      d: 1 / b.height,
      e: -b.x / b.width,
      f: -b.y / b.height
    });
    const box = {
      commands: transformCommands(rectangle(b.x, b.y, b.width, b.height), fit),
      rule: "nonzero" as const
    };
    // One clip list for the marks that shared one, so the page still clips each run of them once.
    const outer = [...this.g.clip, box];
    const clips = new Map<readonly MetafileClip[], readonly MetafileClip[]>();
    for (const mark of image.picture.marks) {
      this.gdi.push(transformMark(mark, fit, outer, clips));
    }
    for (const item of image.picture.skipped) {
      this.gdi.skipped.add(item);
    }
  }

  /**
   * A font's size or a pen's width in `unit` as world units, which the world and page transforms then scale like any
   * other length: world, display and pixel units are one, a fixed unit (a point, an inch) the pixels the header's DPI
   * makes it — as Excel and LibreOffice draw an EMF+ file.
   */
  private toWorld(length: number, unit: number): number {
    return length * unitPixels(unit, this.dpi.y);
  }

  /** The font's em in device units, its baseline's angle on the device, and the world-to-device transform. */
  private textGeometry(font: PlusFont): { size: number; angle: number; m: Matrix } {
    const m = this.device();
    const size = this.toWorld(font.size, font.unit) * (Math.hypot(m.c, m.d) || 1);
    const angle = (-Math.atan2(m.b, m.a) * 180) / Math.PI;
    return { size, angle, m };
  }

  private drawString(
    text: string,
    font: PlusFont,
    brush: PlusBrush | undefined,
    format: PlusFormat | undefined,
    layout: { x: number; y: number; width: number; height: number }
  ): void {
    const paint = brush === undefined ? undefined : brushPaint(brush);
    if (paint === undefined || paint.alpha === 0 || text.length === 0) {
      return;
    }
    const { size, angle, m } = this.textGeometry(font);
    // The em in world units, to lay the text out in the layout rectangle's own units.
    const worldScale = Math.hypot(m.c, m.d) || 1;
    const em = size / worldScale;
    const lineHeight = em * 1.15;
    const noWrap = ((format?.flags ?? 0) & 0x1000) !== 0;
    const measure = (line: string): number =>
      (measureTextWidthPx(line, {
        name: font.family,
        size: size * 0.75,
        bold: font.bold,
        italic: font.italic
      }) /
        size) *
      em;
    const lines = layoutLines(text, layout.width > 0 && !noWrap ? layout.width : Infinity, measure);
    const align = format?.align ?? 0;
    const lineAlign = format?.lineAlign ?? 0;
    const blockHeight = lines.length * lineHeight;
    const top =
      layout.height > 0 && lineAlign === 1
        ? layout.y + (layout.height - blockHeight) / 2
        : layout.height > 0 && lineAlign === 2
          ? layout.y + layout.height - blockHeight
          : layout.y;
    const x =
      layout.width > 0 && align === 1
        ? layout.x + layout.width / 2
        : layout.width > 0 && align === 2
          ? layout.x + layout.width
          : layout.x;
    const anchor = align === 1 ? "middle" : align === 2 ? "end" : "start";
    const clip =
      layout.width > 0 && layout.height > 0 && ((format?.flags ?? 0) & 0x4000) === 0
        ? [
            ...this.g.clip,
            {
              commands: transformCommands(
                rectangle(layout.x, layout.y, layout.width, layout.height),
                m
              ),
              rule: "nonzero" as const
            }
          ]
        : this.g.clip;
    lines.forEach((line, index) => {
      // Arial's ascent, as the share of the em above the baseline.
      const origin = applyMatrix(m, x, top + index * lineHeight + em * 0.905);
      this.gdi.push({
        kind: "text",
        text: line,
        x: origin.x,
        y: origin.y,
        size,
        family: font.family,
        bold: font.bold,
        italic: font.italic,
        underline: font.underline,
        strikeout: font.strikeout,
        color: paint.color,
        alpha: paint.alpha,
        angle,
        anchor,
        clip
      });
    });
  }

  /**
   * `DrawDriverString`: glyphs at explicit positions — characters when `CmapLookup` (1) is set, else glyph indices
   * into the font, which only the font can turn back into characters. With `RealizedAdvance` (4) only the first
   * position is given and the font's advances place the rest.
   */
  private drawDriverString(flags: number, r: Reader): void {
    const font = this.object(flags & 0xff, "font");
    const brush = this.brush(flags, r.u32());
    const options = r.u32();
    const hasMatrix = r.u32() !== 0;
    // Each glyph takes two bytes and a position eight more: no more than the record has room for.
    const count = Math.min(r.u32(), Math.floor((r.bytes.length - r.at) / 10));
    const glyphs = Array.from({ length: count }, () => r.u16());
    const positions = r.points(count, false, false);
    const matrix = hasMatrix ? r.matrix() : IDENTITY_MATRIX;
    if (font === undefined || brush === undefined || count === 0) {
      return;
    }
    if ((options & 1) === 0) {
      this.gdi.skipped.add(
        "EMF+ text given as glyph indices, which only its font can turn into characters"
      );
      return;
    }
    const paint = brushPaint(brush);
    // Text no one can see is not written: a page would still let it be selected and searched.
    if (paint.alpha === 0) {
      return;
    }
    let text = "";
    for (const glyph of glyphs) {
      text += String.fromCharCode(glyph);
    }
    const saved = this.g.world;
    this.g.world = multiplyMatrix(this.g.world, matrix);
    const { size, angle, m } = this.textGeometry(font);
    this.g.world = saved;
    const first = applyMatrix(m, positions[0]!.x, positions[0]!.y);
    const realized = (options & 4) !== 0;
    const along = { x: Math.cos((angle * Math.PI) / 180), y: -Math.sin((angle * Math.PI) / 180) };
    const advances = realized
      ? undefined
      : positions.map(position => {
          const p = applyMatrix(m, position.x, position.y);
          return (p.x - first.x) * along.x + (p.y - first.y) * along.y;
        });
    this.gdi.push({
      kind: "text",
      text,
      x: first.x,
      y: first.y,
      ...(advances === undefined ? {} : { advances }),
      size,
      family: font.family,
      bold: font.bold,
      italic: font.italic,
      underline: font.underline,
      strikeout: font.strikeout,
      color: paint.color,
      alpha: paint.alpha,
      angle,
      anchor: "start",
      clip: this.g.clip
    });
  }

  // -------------------------------------------------------------------------------------------------------------
  // Objects.
  // -------------------------------------------------------------------------------------------------------------

  private readObject(flags: number, r: Reader): void {
    const id = flags & 0xff;
    const type = (flags >> 8) & 0x7f;
    const continued = (flags & 0x8000) !== 0;
    let bytes: Uint8Array;
    if (continued) {
      // An object larger than a record: the first record gives the total size, and each holds the next piece.
      const total = r.u32();
      const piece = r.take(r.remaining);
      const pending = this.state.pending;
      if (pending !== undefined && pending.id === id && pending.type === type) {
        pending.parts.push(piece);
        pending.size += piece.length;
      } else {
        this.state.pending = { id, type, total, parts: [piece], size: piece.length };
      }
      if (this.state.pending!.size < total) {
        return;
      }
      bytes = concat(this.state.pending!.parts);
      this.state.pending = undefined;
    } else {
      const pending = this.state.pending;
      if (pending !== undefined && pending.id === id && pending.type === type) {
        // The last piece of a continued object comes without the flag.
        pending.parts.push(r.take(r.remaining));
        bytes = concat(pending.parts);
        this.state.pending = undefined;
      } else {
        bytes = r.take(r.remaining);
      }
    }
    const object = this.parseObject(type, new Reader(bytes));
    if (object !== undefined) {
      this.state.objects.set(id, object);
    }
  }

  private parseObject(type: number, r: Reader): PlusObject | undefined {
    switch (type) {
      case 1:
        return { kind: "brush", brush: this.parseBrush(r) };
      case 2:
        return this.parsePen(r);
      case 3:
        return { kind: "path", commands: parsePath(r) };
      case 4:
        return this.parseRegion(r);
      case 5: {
        const image = this.parseImage(r);
        return image === undefined ? { kind: "other" } : { kind: "image", image };
      }
      case 6: {
        r.u32();
        const size = r.f32();
        const unit = r.u32();
        const style = r.u32();
        r.u32();
        const length = r.u32();
        return {
          kind: "font",
          size,
          unit,
          bold: (style & 1) !== 0,
          italic: (style & 2) !== 0,
          underline: (style & 4) !== 0,
          strikeout: (style & 8) !== 0,
          family: r.utf16(length)
        };
      }
      case 7: {
        r.u32();
        const flags = r.u32();
        r.u32();
        return { kind: "format", flags, align: r.u32(), lineAlign: r.u32() };
      }
      default:
        return { kind: "other" };
    }
  }

  private parseBrush(r: Reader): PlusBrush {
    r.u32();
    const type = r.u32();
    switch (type) {
      case 0:
        return { kind: "solid", ...argb(r.u32()) };
      case 1: {
        const style = r.u32();
        const fore = argb(r.u32());
        const back = argb(r.u32());
        return {
          kind: "hatch",
          style,
          fore: fore.color,
          foreAlpha: fore.alpha,
          back: back.color,
          backAlpha: back.alpha
        };
      }
      case 2: {
        // Texture: the image tiled, one pixel a world unit, through the brush's own transform.
        const flags = r.u32();
        r.u32();
        const transform = (flags & 0x02) !== 0 ? r.matrix() : IDENTITY_MATRIX;
        const image = this.parseImage(r);
        if (image?.kind === "bitmap") {
          return { kind: "texture", image, transform, color: averageColor(image.rgba) };
        }
        this.gdi.skipped.add("an EMF+ texture brush of a metafile, drawn as grey");
        return { kind: "solid", color: { r: 0.5, g: 0.5, b: 0.5 }, alpha: 1 };
      }
      case 3:
        return this.parsePathGradient(r);
      case 4:
        return parseLinearGradient(r);
      default:
        return { kind: "solid", color: { r: 0, g: 0, b: 0 }, alpha: 1 };
    }
  }

  /**
   * A path gradient: the centre colour at the centre point, the surround colours on the boundary — averaged, as one
   * boundary colour — with preset colours or blend factors along the way when the brush has them.
   */
  private parsePathGradient(r: Reader): PlusBrush {
    const flags = r.u32();
    r.u32();
    const center = argb(r.u32());
    const centerPoint = { x: r.f32(), y: r.f32() };
    const surroundCount = r.u32();
    const surround = Array.from({ length: surroundCount }, () => argb(r.u32()));
    let boundary: DrawPathCommand[];
    if ((flags & 0x01) !== 0) {
      const size = r.u32();
      boundary = parsePath(new Reader(r.take(size)));
    } else {
      boundary = polyline(r.points(r.u32(), false, false), true);
    }
    const transform = (flags & 0x02) !== 0 ? r.matrix() : IDENTITY_MATRIX;
    const edge = averageArgb(surround);
    let stops: MetafileGradientStop[] = [
      { offset: 0, color: edge.color, alpha: edge.alpha },
      { offset: 1, color: center.color, alpha: center.alpha }
    ];
    if ((flags & 0x04) !== 0) {
      const count = r.u32();
      const positions = Array.from({ length: count }, () => r.f32());
      const colors = Array.from({ length: count }, () => argb(r.u32()));
      // Preset colours run from the boundary (0) to the centre (1).
      stops = positions.map((offset, index) => ({
        offset,
        color: colors[index]!.color,
        alpha: colors[index]!.alpha
      }));
    } else if ((flags & 0x08) !== 0) {
      const count = r.u32();
      const positions = Array.from({ length: count }, () => r.f32());
      const factors = Array.from({ length: count }, () => r.f32());
      stops = positions.map((offset, index) => mixStop(edge, center, offset, factors[index]!));
    }
    if (surroundCount > 1 && new Set(surround.map(entry => JSON.stringify(entry))).size > 1) {
      this.gdi.skipped.add(
        "an EMF+ path gradient with several surround colours, drawn with their average"
      );
    }
    return { kind: "path", center: centerPoint, transform, stops, boundary };
  }

  private parsePen(r: Reader): PlusPen {
    r.u32();
    r.u32();
    const flags = r.u32();
    const unit = r.u32();
    const width = r.f32();
    if ((flags & 0x01) !== 0) {
      r.matrix();
    }
    const startCap = (flags & 0x02) !== 0 ? r.i32() : 0;
    const endCap = (flags & 0x04) !== 0 ? r.i32() : 0;
    const join = (flags & 0x08) !== 0 ? r.u32() : 0;
    const miterLimit = (flags & 0x10) !== 0 ? r.f32() : 10;
    const dashStyle = (flags & 0x20) !== 0 ? r.u32() : 0;
    if ((flags & 0x40) !== 0) {
      r.u32();
    }
    if ((flags & 0x80) !== 0) {
      r.f32();
    }
    let dash: number[] | undefined;
    if ((flags & 0x100) !== 0) {
      const count = r.u32();
      dash = Array.from({ length: count }, () => r.f32());
    }
    if ((flags & 0x200) !== 0) {
      r.u32();
    }
    if ((flags & 0x400) !== 0) {
      const count = r.u32();
      r.take(count * 4);
    }
    if ((flags & 0x800) !== 0) {
      r.take(r.u32());
    }
    if ((flags & 0x1000) !== 0) {
      r.take(r.u32());
    }
    const brush = this.parseBrush(r);
    return {
      kind: "pen",
      width,
      unit,
      startCap,
      endCap,
      join,
      miterLimit,
      dashStyle: dash !== undefined ? 5 : dashStyle,
      ...(dash === undefined ? {} : { dash }),
      brush
    };
  }

  private parseRegion(r: Reader): PlusRegion {
    r.u32();
    r.u32();
    const node = (): PlusRegion["clips"] | "empty" => {
      const type = r.u32();
      switch (type) {
        case 0x10000000: {
          const rect = r.rectF();
          return [
            { commands: rectangle(rect.x, rect.y, rect.width, rect.height), rule: "nonzero" }
          ];
        }
        case 0x10000001: {
          const size = r.u32();
          return [{ commands: parsePath(new Reader(r.take(size))), rule: "evenodd" }];
        }
        case 0x10000002:
          return "empty";
        case 0x10000003:
          return "infinite";
        default: {
          const left = node();
          const right = node();
          return combineRegions(type, left, right, this.gdi);
        }
      }
    };
    const clips = node();
    return {
      kind: "region",
      clips: clips === "empty" ? [{ commands: [], rule: "nonzero" }] : clips
    };
  }

  private parseImage(r: Reader): PlusImage | undefined {
    r.u32();
    const type = r.u32();
    if (type === 1) {
      const width = r.i32();
      const height = r.i32();
      const stride = r.i32();
      const format = r.u32();
      const dataType = r.u32();
      const data = r.take(r.remaining);
      const pixels =
        dataType === 1
          ? decodeRasterImage(data)
          : decodePixels(data, width, height, stride, format);
      if (pixels === undefined) {
        this.gdi.skipped.add("an EMF+ bitmap in a form this reader does not decode");
        return undefined;
      }
      return { kind: "bitmap", ...pixels };
    }
    if (type === 2) {
      r.u32();
      const size = r.u32();
      const picture = this.readNested(r.take(Math.min(size, r.remaining)));
      if (picture === undefined) {
        this.gdi.skipped.add("an EMF+ metafile image this reader does not read");
        return undefined;
      }
      return { kind: "metafile", picture };
    }
    return undefined;
  }
}

/** A linear gradient brush: its rectangle, start and end colours, transform, then preset colours or blend factors. */
function parseLinearGradient(r: Reader): PlusBrush {
  const flags = r.u32();
  // WrapMode: tile (0), tile flipped in x, in y or both (1-3) — along the gradient's axis, a mirror — or clamp (4).
  const wrapMode = r.u32();
  const wrap = wrapMode === 4 ? "clamp" : wrapMode === 0 || wrapMode === 2 ? "tile" : "mirror";
  const rect = r.rectF();
  const start = argb(r.u32());
  const end = argb(r.u32());
  r.u32();
  r.u32();
  const transform = (flags & 0x02) !== 0 ? r.matrix() : IDENTITY_MATRIX;
  let stops: MetafileGradientStop[] = [
    { offset: 0, color: start.color, alpha: start.alpha },
    { offset: 1, color: end.color, alpha: end.alpha }
  ];
  if ((flags & 0x04) !== 0) {
    const count = r.u32();
    const positions = Array.from({ length: count }, () => r.f32());
    const colors = Array.from({ length: count }, () => argb(r.u32()));
    stops = positions.map((offset, index) => ({
      offset,
      color: colors[index]!.color,
      alpha: colors[index]!.alpha
    }));
  } else if ((flags & 0x08) !== 0) {
    const count = r.u32();
    const positions = Array.from({ length: count }, () => r.f32());
    const factors = Array.from({ length: count }, () => r.f32());
    stops = positions.map((offset, index) => mixStop(start, end, offset, factors[index]!));
  }
  return { kind: "linear", rect, transform, stops, wrap };
}

function mixStop(
  from: { color: MetafileColor; alpha: number },
  to: { color: MetafileColor; alpha: number },
  offset: number,
  factor: number
): MetafileGradientStop {
  const mix = (a: number, b: number): number => a + (b - a) * factor;
  return {
    offset,
    color: {
      r: mix(from.color.r, to.color.r),
      g: mix(from.color.g, to.color.g),
      b: mix(from.color.b, to.color.b)
    },
    alpha: mix(from.alpha, to.alpha)
  };
}

function averageArgb(entries: readonly { color: MetafileColor; alpha: number }[]): {
  color: MetafileColor;
  alpha: number;
} {
  if (entries.length === 0) {
    return { color: { r: 0, g: 0, b: 0 }, alpha: 1 };
  }
  const sum = entries.reduce(
    (total, entry) => ({
      r: total.r + entry.color.r,
      g: total.g + entry.color.g,
      b: total.b + entry.color.b,
      a: total.a + entry.alpha
    }),
    { r: 0, g: 0, b: 0, a: 0 }
  );
  const n = entries.length;
  return { color: { r: sum.r / n, g: sum.g / n, b: sum.b / n }, alpha: sum.a / n };
}

/** One colour a brush paints with where a fill cannot be its own: a gradient's average, a hatch's foreground. */
function brushPaint(brush: PlusBrush): { color: MetafileColor; alpha: number } {
  if (brush.kind === "solid") {
    return brush;
  }
  if (brush.kind === "hatch") {
    return { color: brush.fore, alpha: brush.foreAlpha };
  }
  if (brush.kind === "texture") {
    return { color: brush.color, alpha: 1 };
  }
  return averageArgb(brush.stops);
}

/** `CombineMode` for a region's two parts: 1 intersect, 2 union, 3 xor, 4 exclude, 5 complement. */
function combineRegions(
  mode: number,
  left: PlusRegion["clips"] | "empty",
  right: PlusRegion["clips"] | "empty",
  gdi: GdiPlayer
): PlusRegion["clips"] | "empty" {
  const asPath = (clips: readonly WorldClip[]): WorldClip => ({
    commands: clips.flatMap(clip => clip.commands),
    rule: "nonzero"
  });
  switch (mode) {
    case 1:
      if (left === "empty" || right === "empty") {
        return "empty";
      }
      if (left === "infinite") {
        return right;
      }
      return right === "infinite" ? left : [...left, ...right];
    case 4:
      if (left === "empty") {
        return "empty";
      }
      if (right === "empty") {
        return left;
      }
      if (right === "infinite") {
        return "empty";
      }
      {
        const outside = excluded(right);
        if (outside === undefined) {
          gdi.skipped.add("an EMF+ region excluding an intersection, drawn without the exclusion");
          return left;
        }
        return [...(left === "infinite" ? [] : left), ...outside];
      }
    case 5:
      return combineRegions(4, right, left, gdi);
    default:
      if (left === "infinite" || right === "infinite") {
        return "infinite";
      }
      if (left === "empty") {
        return right;
      }
      if (right === "empty") {
        return left;
      }
      if (left.length > 1 || right.length > 1 || mode === 3) {
        gdi.skipped.add(
          "an EMF+ region combined by union or exclusive-or, drawn as the union of its parts"
        );
        return [asPath([...left, ...right])];
      }
      return [
        {
          ...asPath([...left, ...right]),
          parts: [...(left[0]!.parts ?? left), ...(right[0]!.parts ?? right)]
        }
      ];
  }
}

/**
 * An `EmfPlusPath`: the point count, flags (`C` 0x4000 16-bit points, `P` 0x0800 relative points, `R` 0x1000
 * run-length point types), the points, then a type a point — 0 start, 1 line, 3 Bézier, with 0x80 closing the figure.
 */
function parsePath(r: Reader): DrawPathCommand[] {
  r.u32();
  const count = r.u32();
  const flags = r.u32();
  const points = r.points(count, (flags & 0x4000) !== 0, (flags & 0x0800) !== 0);
  const types: number[] = [];
  if ((flags & 0x1000) !== 0) {
    // RLE: a run byte (its count, and bit 7 a Bézier flag), then the type the run repeats.
    while (types.length < count && r.remaining >= 2) {
      const run = r.u8() & 0x3f;
      const value = r.u8();
      for (let index = 0; index < run; index++) {
        types.push(value);
      }
    }
  } else {
    for (let index = 0; index < count && r.remaining > 0; index++) {
      types.push(r.u8());
    }
  }
  const commands: DrawPathCommand[] = [];
  for (let index = 0; index < points.length; index++) {
    const kind = (types[index] ?? 1) & 0x07;
    const point = points[index]!;
    if (kind === 0 || commands.length === 0) {
      commands.push({ op: "move", ...point });
    } else if (kind === 3 && index + 2 < points.length) {
      const [c2, end] = [points[index + 1]!, points[index + 2]!];
      commands.push({
        op: "cubic",
        x1: point.x,
        y1: point.y,
        x2: c2.x,
        y2: c2.y,
        x: end.x,
        y: end.y
      });
      index += 2;
    } else {
      commands.push({ op: "line", ...point });
    }
    if (((types[index] ?? 0) & 0x80) !== 0) {
      commands.push({ op: "close" });
    }
  }
  return commands;
}

/**
 * An uncompressed bitmap: rows top first, `stride` bytes apart, in a GDI+ pixel format — the indexed formats
 * preceded by their palette (flags, count, ARGB entries).
 */
function decodePixels(
  data: Uint8Array,
  width: number,
  height: number,
  stride: number,
  format: number
): { width: number; height: number; rgba: Uint8Array } | undefined {
  if (width <= 0 || height <= 0 || width * height > 100_000_000) {
    return undefined;
  }
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let at = 0;
  const indexed = (format & 0x00010000) !== 0;
  const palette: { color: MetafileColor; alpha: number }[] = [];
  // 16-bit grey has no colour a page shows the same way; it is left out, as GDI+ cannot draw it either.
  if (format === 0x00101004) {
    return undefined;
  }
  if (indexed) {
    // No more entries than an 8-bit index reaches, or than the data holds.
    const count = Math.min(view.getUint32(4, true), 256, Math.max(0, (data.length - 8) >> 2));
    for (let index = 0; index < count; index++) {
      palette.push(argb(view.getUint32(8 + index * 4, true)));
    }
    at = 8 + count * 4;
  }
  const bits = (format >>> 8) & 0xff;
  const rowBytes = Math.abs(stride) || Math.ceil((width * bits) / 32) * 4;
  if (at + rowBytes * height > data.length) {
    return undefined;
  }
  const rgba = new Uint8Array(width * height * 4);
  const premultiplied = format === 0x000e200b;
  for (let y = 0; y < height; y++) {
    const row = at + y * rowBytes;
    for (let x = 0; x < width; x++) {
      const out = (y * width + x) * 4;
      let [r, g, b, a] = [0, 0, 0, 255];
      if (indexed) {
        const bit = x * bits;
        const index = (data[row + (bit >> 3)]! >> (8 - bits - (bit & 7))) & ((1 << bits) - 1);
        const entry = palette[index];
        if (entry !== undefined) {
          [r, g, b, a] = [
            entry.color.r * 255,
            entry.color.g * 255,
            entry.color.b * 255,
            entry.alpha * 255
          ];
        }
      } else if (bits === 32) {
        [b, g, r] = [data[row + x * 4]!, data[row + x * 4 + 1]!, data[row + x * 4 + 2]!];
        a = format === 0x00022009 ? 255 : data[row + x * 4 + 3]!;
        if (premultiplied && a > 0 && a < 255) {
          [r, g, b] = [r, g, b].map(value => Math.min(255, Math.round((value * 255) / a))) as [
            number,
            number,
            number
          ];
        }
      } else if (bits === 24) {
        [b, g, r] = [data[row + x * 3]!, data[row + x * 3 + 1]!, data[row + x * 3 + 2]!];
      } else if (bits === 16) {
        const value = view.getUint16(row + x * 2, true);
        if (format === 0x00021006) {
          [r, g, b] = [
            ((value >> 11) & 31) * (255 / 31),
            ((value >> 5) & 63) * (255 / 63),
            (value & 31) * (255 / 31)
          ];
        } else {
          [r, g, b] = [
            ((value >> 10) & 31) * (255 / 31),
            ((value >> 5) & 31) * (255 / 31),
            (value & 31) * (255 / 31)
          ];
          if (format === 0x00061007) {
            a = (value & 0x8000) !== 0 ? 255 : 0;
          }
        }
      } else {
        return undefined;
      }
      rgba[out] = Math.round(r);
      rgba[out + 1] = Math.round(g);
      rgba[out + 2] = Math.round(b);
      rgba[out + 3] = Math.round(a);
    }
  }
  return { width, height, rgba };
}

function cropPixels(
  image: { width: number; height: number; rgba: Uint8Array },
  source: { x: number; y: number; width: number; height: number }
): { width: number; height: number; rgba: Uint8Array } {
  if (![source.x, source.y, source.width, source.height].every(Number.isFinite)) {
    return image;
  }
  const x0 = Math.max(0, Math.round(source.x));
  const y0 = Math.max(0, Math.round(source.y));
  const width = Math.min(image.width - x0, Math.round(source.width) || image.width);
  const height = Math.min(image.height - y0, Math.round(source.height) || image.height);
  if (
    width <= 0 ||
    height <= 0 ||
    (x0 === 0 && y0 === 0 && width === image.width && height === image.height)
  ) {
    return image;
  }
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    const from = ((y0 + y) * image.width + x0) * 4;
    rgba.set(image.rgba.subarray(from, from + width * 4), y * width * 4);
  }
  return { width, height, rgba };
}

/** A nested picture's mark, moved by `m` into the picture that draws it. */
function transformMark(
  mark: MetafileMark,
  m: Matrix,
  outer: readonly MetafileClip[],
  clips: Map<readonly MetafileClip[], readonly MetafileClip[]>
): MetafileMark {
  const scale = Math.sqrt(Math.abs(m.a * m.d - m.b * m.c));
  let clip = clips.get(mark.clip);
  if (clip === undefined) {
    clip = [
      ...outer,
      ...mark.clip.map(clip => ({ ...clip, commands: transformCommands(clip.commands, m) }))
    ];
    clips.set(mark.clip, clip);
  }
  switch (mark.kind) {
    case "path": {
      const gradient = mark.gradient;
      return {
        ...mark,
        commands: transformCommands(mark.commands, m),
        ...(mark.stroke === undefined
          ? {}
          : {
              stroke: {
                ...mark.stroke,
                width: mark.stroke.width * scale,
                ...(mark.stroke.dash === undefined
                  ? {}
                  : { dash: mark.stroke.dash.map(length => length * scale) })
              }
            }),
        ...(gradient === undefined
          ? {}
          : {
              gradient:
                gradient.kind === "linear"
                  ? {
                      ...gradient,
                      from: applyMatrix(m, gradient.from.x, gradient.from.y),
                      to: applyMatrix(m, gradient.to.x, gradient.to.y)
                    }
                  : { ...gradient, center: applyMatrix(m, gradient.center.x, gradient.center.y) }
            }),
        ...(mark.pattern === undefined
          ? {}
          : { pattern: { ...mark.pattern, transform: multiplyMatrix(m, mark.pattern.transform) } }),
        clip
      };
    }
    case "text": {
      const origin = applyMatrix(m, mark.x, mark.y);
      return {
        ...mark,
        x: origin.x,
        y: origin.y,
        size: mark.size * (Math.hypot(m.c, m.d) || scale),
        ...(mark.advances === undefined
          ? {}
          : { advances: mark.advances.map(advance => advance * (Math.hypot(m.a, m.b) || scale)) }),
        ...(mark.rises === undefined
          ? {}
          : { rises: mark.rises.map(rise => rise * (Math.hypot(m.c, m.d) || scale)) }),
        angle: mark.angle - (Math.atan2(m.b, m.a) * 180) / Math.PI,
        clip
      };
    }
    case "image":
      return { ...mark, transform: multiplyMatrix(m, mark.transform), clip };
  }
}

// ---------------------------------------------------------------------------------------------------------------
// Geometry.
// ---------------------------------------------------------------------------------------------------------------

function rectangle(x: number, y: number, width: number, height: number): DrawPathCommand[] {
  return [
    { op: "move", x, y },
    { op: "line", x: x + width, y },
    { op: "line", x: x + width, y: y + height },
    { op: "line", x, y: y + height },
    { op: "close" }
  ];
}

function polyline(points: readonly DrawPoint[], closed: boolean): DrawPathCommand[] {
  const commands: DrawPathCommand[] = points.map((point, index) => ({
    op: index === 0 ? "move" : "line",
    ...point
  }));
  if (closed && commands.length > 0) {
    commands.push({ op: "close" });
  }
  return commands;
}

/** An ellipse inscribed in a rectangle, as four cubics. */
function ellipse(rect: { x: number; y: number; width: number; height: number }): DrawPathCommand[] {
  const rx = rect.width / 2;
  const ry = rect.height / 2;
  const cx = rect.x + rx;
  const cy = rect.y + ry;
  const [kx, ky] = [rx * KAPPA, ry * KAPPA];
  return [
    { op: "move", x: cx + rx, y: cy },
    { op: "cubic", x1: cx + rx, y1: cy + ky, x2: cx + kx, y2: cy + ry, x: cx, y: cy + ry },
    { op: "cubic", x1: cx - kx, y1: cy + ry, x2: cx - rx, y2: cy + ky, x: cx - rx, y: cy },
    { op: "cubic", x1: cx - rx, y1: cy - ky, x2: cx - kx, y2: cy - ry, x: cx, y: cy - ry },
    { op: "cubic", x1: cx + kx, y1: cy - ry, x2: cx + rx, y2: cy - ky, x: cx + rx, y: cy },
    { op: "close" }
  ];
}

/**
 * An arc of the ellipse in `rect`: from `start` degrees, `sweep` more, both clockwise from the x-axis as GDI+
 * measures them (Y down). A pie closes through the centre.
 */
function arc(
  rect: { x: number; y: number; width: number; height: number },
  start: number,
  sweep: number,
  kind: "arc" | "pie"
): DrawPathCommand[] {
  const rx = rect.width / 2;
  const ry = rect.height / 2;
  const cx = rect.x + rx;
  const cy = rect.y + ry;
  // GDI+ angles are of the ellipse's own circle, not its parameter: the point at an angle lies on the ray at it.
  const at = (degrees: number): DrawPoint => {
    const radians = (degrees * Math.PI) / 180;
    const t = Math.atan2(Math.sin(radians) * rx, Math.cos(radians) * ry);
    return { x: cx + rx * Math.cos(t), y: cy + ry * Math.sin(t) };
  };
  const parameter = (degrees: number): number => {
    const radians = (degrees * Math.PI) / 180;
    return Math.atan2(Math.sin(radians) * rx, Math.cos(radians) * ry);
  };
  const first = at(start);
  const commands: DrawPathCommand[] =
    kind === "pie"
      ? [
          { op: "move", x: cx, y: cy },
          { op: "line", ...first }
        ]
      : [{ op: "move", ...first }];
  const t0 = parameter(start);
  let t1 = parameter(start + sweep);
  // The parameter turns the way the sweep does, and a whole turn at most.
  if (Math.abs(sweep) >= 360) {
    t1 = t0 + Math.sign(sweep) * Math.PI * 2;
  } else if (sweep > 0) {
    while (t1 <= t0) {
      t1 += Math.PI * 2;
    }
  } else if (sweep < 0) {
    while (t1 >= t0) {
      t1 -= Math.PI * 2;
    }
  }
  const pieces = Math.max(1, Math.ceil(Math.abs(t1 - t0) / (Math.PI / 2)));
  for (let index = 0; index < pieces; index++) {
    const a = t0 + ((t1 - t0) * index) / pieces;
    const b = t0 + ((t1 - t0) * (index + 1)) / pieces;
    const k = (4 / 3) * Math.tan((b - a) / 4);
    const p = (t: number): DrawPoint => ({ x: cx + rx * Math.cos(t), y: cy + ry * Math.sin(t) });
    const d = (t: number): DrawPoint => ({ x: -rx * Math.sin(t), y: ry * Math.cos(t) });
    const [pa, pb, da, db] = [p(a), p(b), d(a), d(b)];
    commands.push({
      op: "cubic",
      x1: pa.x + k * da.x,
      y1: pa.y + k * da.y,
      x2: pb.x - k * db.x,
      y2: pb.y - k * db.y,
      x: pb.x,
      y: pb.y
    });
  }
  if (kind === "pie") {
    commands.push({ op: "close" });
  }
  return commands;
}

/**
 * A cardinal spline through `points` as cubics: each control point a third of the tension along the chord between
 * the point's neighbours, as GDI+ draws `DrawCurve` and `FillClosedCurve`.
 */
function cardinalSpline(
  points: readonly DrawPoint[],
  tension: number,
  closed: boolean
): DrawPathCommand[] {
  if (points.length < 2) {
    return [];
  }
  const n = points.length;
  const point = (index: number): DrawPoint =>
    closed ? points[((index % n) + n) % n]! : points[Math.max(0, Math.min(n - 1, index))]!;
  const commands: DrawPathCommand[] = [{ op: "move", ...points[0]! }];
  const segments = closed ? n : n - 1;
  const k = tension / 3;
  for (let index = 0; index < segments; index++) {
    const [p0, p1, p2, p3] = [point(index - 1), point(index), point(index + 1), point(index + 2)];
    commands.push({
      op: "cubic",
      x1: p1.x + (p2.x - p0.x) * k,
      y1: p1.y + (p2.y - p0.y) * k,
      x2: p2.x - (p3.x - p1.x) * k,
      y2: p2.y - (p3.y - p1.y) * k,
      x: p2.x,
      y: p2.y
    });
  }
  if (closed) {
    commands.push({ op: "close" });
  }
  return commands;
}

/** The two ends of an open path, and the direction each faces outward; `undefined` for a closed one. */
function openEnds(
  commands: readonly DrawPathCommand[]
):
  | { start: DrawPoint; startDirection: DrawPoint; end: DrawPoint; endDirection: DrawPoint }
  | undefined {
  if (commands.some(command => command.op === "close")) {
    return undefined;
  }
  const points: DrawPoint[] = [];
  for (const command of commands) {
    if (command.op === "cubic") {
      points.push(
        { x: command.x1, y: command.y1 },
        { x: command.x2, y: command.y2 },
        { x: command.x, y: command.y }
      );
    } else if (command.op !== "close") {
      points.push({ x: command.x, y: command.y });
    }
  }
  if (points.length < 2) {
    return undefined;
  }
  const away = (from: DrawPoint, toward: DrawPoint[]): DrawPoint => {
    const other = toward.find(point => point.x !== from.x || point.y !== from.y) ?? from;
    const length = Math.hypot(from.x - other.x, from.y - other.y) || 1;
    return { x: (from.x - other.x) / length, y: (from.y - other.y) / length };
  };
  const start = points[0]!;
  const end = points[points.length - 1]!;
  return {
    start,
    startDirection: away(start, points.slice(1)),
    end,
    endDirection: away(end, [...points].reverse().slice(1))
  };
}

/**
 * The shape of an anchor cap (square 0x11, round 0x12, diamond 0x13, arrow 0x14) or a custom cap (0xff, drawn as
 * an arrow), centred on the end, sized by the pen as GDI+ sizes them; `undefined` for the ends a stroke's own cap
 * draws.
 */
function capShape(
  cap: number,
  at: DrawPoint,
  direction: DrawPoint,
  width: number
): DrawPathCommand[] | undefined {
  const size = width * 2;
  const normal = { x: -direction.y, y: direction.x };
  const p = (along: number, across: number): DrawPoint => ({
    x: at.x + direction.x * along + normal.x * across,
    y: at.y + direction.y * along + normal.y * across
  });
  switch (cap) {
    case 0x03: {
      // Triangle: the end extended to a point half the width beyond it.
      return polyline([p(0, width / 2), p(width / 2, 0), p(0, -width / 2)], true);
    }
    case 0x11:
      return polyline(
        [
          p(size / 2, size / 2),
          p(size / 2, -size / 2),
          p(-size / 2, -size / 2),
          p(-size / 2, size / 2)
        ],
        true
      );
    case 0x12:
      return ellipse({ x: at.x - size / 2, y: at.y - size / 2, width: size, height: size });
    case 0x13:
      return polyline([p(size / 2, 0), p(0, size / 2), p(-size / 2, 0), p(0, -size / 2)], true);
    case 0x14:
    case 0xff:
      return polyline([p(size, 0), p(-size, size), p(-size, -size)], true);
    default:
      return undefined;
  }
}

function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

/** The caps a stroke draws itself: flat, square, round; a triangle is flat with a point added. */
const CAPS: Readonly<Record<number, "butt" | "square" | "round">> = {
  0: "butt",
  1: "square",
  2: "round",
  3: "butt"
};

/**
 * A string's lines: its own line breaks, and — when `width` is finite — words wrapped to fit it, as GDI+ wraps them
 * in a layout rectangle. A word wider than the line is kept whole.
 */
function layoutLines(text: string, width: number, measure: (line: string) => number): string[] {
  const out: string[] = [];
  for (const paragraph of text.split(/\r\n|\r|\n/)) {
    if (!Number.isFinite(width)) {
      out.push(paragraph);
      continue;
    }
    let line = "";
    // Each word with the spaces after it.
    for (const word of paragraph.match(/[^ ]* */g)?.filter(token => token !== "") ?? []) {
      if (line !== "" && measure((line + word).trimEnd()) > width) {
        out.push(line.trimEnd());
        line = word;
      } else {
        line += word;
      }
    }
    out.push(line.trimEnd());
  }
  return out;
}
