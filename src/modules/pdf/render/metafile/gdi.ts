/**
 * The GDI device context both metafile formats play into ([MS-EMF] 3.1, [MS-WMF] 3.1.4): its mapping from logical to
 * device units, its objects, its drawing state saved and restored with it, the path under construction and the clip —
 * and the marks each drawing call makes, in device units. `emf.ts` and `wmf.ts` decode records into these calls; this
 * file is GDI's semantics, written once for both.
 *
 * What it draws approximately, and says so in `skipped`: a raster operation other than a copy (or the AND, OR and XOR
 * of a transparent blit) as a copy, a clip region combined by union or exclusive-or as the clip it had.
 */

import { arcToCubics, KAPPA } from "@draw/types";
import type { DrawPathCommand, DrawPoint } from "@draw/types";
import type {
  MetafileClip,
  MetafileColor,
  MetafileMark,
  MetafileStroke
} from "@pdf/render/metafile/picture";
import { measureTextWidthPx } from "@utils/text-measure";

/** An affine transform, `x' = a·x + c·y + e`, `y' = b·x + d·y + f`. */
export interface Matrix {
  readonly a: number;
  readonly b: number;
  readonly c: number;
  readonly d: number;
  readonly e: number;
  readonly f: number;
}

export const IDENTITY_MATRIX: Matrix = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

export function multiplyMatrix(outer: Matrix, inner: Matrix): Matrix {
  return {
    a: outer.a * inner.a + outer.c * inner.b,
    b: outer.b * inner.a + outer.d * inner.b,
    c: outer.a * inner.c + outer.c * inner.d,
    d: outer.b * inner.c + outer.d * inner.d,
    e: outer.a * inner.e + outer.c * inner.f + outer.e,
    f: outer.b * inner.e + outer.d * inner.f + outer.f
  };
}

export function applyMatrix(m: Matrix, x: number, y: number): DrawPoint {
  return { x: m.a * x + m.c * y + m.e, y: m.b * x + m.d * y + m.f };
}

/** A GDI `COLORREF` (`0x00BBGGRR`) as a colour. */
export function colorRef(value: number): MetafileColor {
  return {
    r: (value & 0xff) / 255,
    g: ((value >>> 8) & 0xff) / 255,
    b: ((value >>> 16) & 0xff) / 255
  };
}

export interface GdiPen {
  readonly kind: "pen";
  /** `PS_*` style: 0 solid, 1 dash, 2 dot, 3 dash-dot, 4 dash-dot-dot, 5 null, 6 inside frame, 7 user style. */
  readonly style: number;
  /** In logical units; 0 is one device pixel. */
  readonly width: number;
  readonly color: MetafileColor;
  readonly cosmetic: boolean;
  /**
   * A pen of `CreatePen` (EMF `EMR_CREATEPEN`, WMF `META_CREATEPENINDIRECT`) rather than `ExtCreatePen`: its dash
   * styles apply only while it is at most one device pixel wide, and a wider one draws solid, as GDI draws it.
   */
  readonly logical?: boolean;
  readonly cap: MetafileStroke["cap"];
  readonly join: MetafileStroke["join"];
  /** `PS_USERSTYLE`'s lengths, in logical units for a geometric pen. */
  readonly userStyle?: readonly number[];
}

export interface GdiBrush {
  readonly kind: "brush";
  /** `BS_*` style: 0 solid, 1 null, 2 hatched, 3 pattern, 5 DIB pattern. */
  readonly style: number;
  readonly color: MetafileColor;
  /** `HS_*` for a hatched brush. */
  readonly hatch?: number;
  /** A pattern brush's bitmap, tiled from the device origin; `color` is its average, for a pen drawn with it. */
  readonly pattern?: { readonly width: number; readonly height: number; readonly rgba: Uint8Array };
}

export interface GdiFont {
  readonly kind: "font";
  /** `lfHeight`: negative is the em size, positive the cell height. Logical units. */
  readonly height: number;
  /** `lfEscapement`, in tenths of a degree. */
  readonly escapement: number;
  readonly weight: number;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strikeout: boolean;
  readonly charset: number;
  readonly face: string;
}

/** An object a record can select that draws nothing here (a palette, a colour space). */
export interface GdiOther {
  readonly kind: "other";
}

export type GdiObject = GdiPen | GdiBrush | GdiFont | GdiOther;

const BLACK: MetafileColor = { r: 0, g: 0, b: 0 };
const WHITE: MetafileColor = { r: 1, g: 1, b: 1 };

function stockPen(color: MetafileColor, style = 0): GdiPen {
  return { kind: "pen", style, width: 0, color, cosmetic: true, cap: "round", join: "round" };
}

function stockBrush(grey: number, style = 0): GdiBrush {
  return { kind: "brush", style, color: { r: grey, g: grey, b: grey } };
}
/** The font a device context starts with: "System", a 16-pixel cell. */
const SYSTEM_FONT: GdiFont = {
  kind: "font",
  height: 16,
  escapement: 0,
  weight: 400,
  italic: false,
  underline: false,
  strikeout: false,
  charset: 0,
  face: "Arial"
};

/** The stock objects, by their index (`ENHMETA_STOCK_OBJECT | n` in an EMF). */
export const STOCK_OBJECTS: Readonly<Record<number, GdiObject>> = {
  0: stockBrush(1),
  1: stockBrush(0xc0 / 255),
  2: stockBrush(0x80 / 255),
  3: stockBrush(0x40 / 255),
  4: stockBrush(0),
  5: stockBrush(0, 1),
  6: stockPen(WHITE),
  7: stockPen(BLACK),
  8: stockPen(BLACK, 5),
  10: { ...SYSTEM_FONT, face: "Courier New" },
  11: { ...SYSTEM_FONT, face: "Courier New" },
  12: SYSTEM_FONT,
  13: { ...SYSTEM_FONT, weight: 700 },
  14: SYSTEM_FONT,
  15: { kind: "other" },
  16: { ...SYSTEM_FONT, face: "Courier New" },
  17: { ...SYSTEM_FONT, height: -11 },
  18: stockBrush(1),
  19: stockPen(BLACK)
};

/** The drawing state `SaveDC` keeps and `RestoreDC` puts back. */
interface DcState {
  mapMode: number;
  windowOrg: DrawPoint;
  windowExt: DrawPoint;
  viewportOrg: DrawPoint;
  viewportExt: DrawPoint;
  world: Matrix;
  pen: GdiPen;
  brush: GdiBrush;
  font: GdiFont;
  textColor: MetafileColor;
  bkColor: MetafileColor;
  /** 1 transparent, 2 opaque. */
  bkMode: number;
  textAlign: number;
  /** 1 alternate (even-odd), 2 winding. */
  polyFillMode: number;
  /** 1 counter-clockwise, 2 clockwise. */
  arcDirection: number;
  miterLimit: number;
  /** In logical units. */
  current: DrawPoint;
  clip: MetafileClip[];
}

/** Character sets and the code page their ANSI text is in. */
const CHARSET_ENCODINGS: Readonly<Record<number, string>> = {
  0: "windows-1252",
  1: "windows-1252",
  128: "shift_jis",
  129: "euc-kr",
  134: "gbk",
  136: "big5",
  161: "windows-1253",
  162: "windows-1254",
  163: "windows-1258",
  177: "windows-1255",
  178: "windows-1256",
  186: "windows-1257",
  204: "windows-1251",
  222: "windows-874",
  238: "windows-1250"
};

const decoders = new Map<string, TextDecoder>();

/**
 * ANSI text in the code page of the font's character set. A character set with no code page a decoder knows (OEM,
 * Symbol, Johab) is read as Windows-1252, which is what its bytes show in the fonts those sets are drawn with.
 */
export function decodeAnsi(bytes: Uint8Array, charset: number): string {
  const label = CHARSET_ENCODINGS[charset] ?? "windows-1252";
  let decoder = decoders.get(label);
  if (decoder === undefined) {
    decoder = new TextDecoder(label);
    decoders.set(label, decoder);
  }
  return decoder.decode(bytes);
}

/**
 * An ANSI text record's advances (or vertical offsets), one per byte of `bytes`, as one per character of their text:
 * a lead byte of a double-byte character set's code page and the byte after it are one character, whose two values
 * add up.
 */
export function ansiAdvances(
  bytes: Uint8Array,
  charset: number,
  values: readonly number[]
): number[] {
  const lead =
    charset === 128
      ? (byte: number): boolean => (byte >= 0x81 && byte <= 0x9f) || (byte >= 0xe0 && byte <= 0xfc)
      : charset === 129 || charset === 134 || charset === 136
        ? (byte: number): boolean => byte >= 0x81 && byte <= 0xfe
        : (): boolean => false;
  const out: number[] = [];
  for (let at = 0; at < bytes.length; at++) {
    if (lead(bytes[at]!) && at + 1 < bytes.length) {
      out.push((values[at] ?? 0) + (values[at + 1] ?? 0));
      at++;
    } else {
      out.push(values[at] ?? 0);
    }
  }
  return out;
}

/** The most marks a picture is drawn with. */
const MAX_MARKS = 200_000;

/** The most pixels a picture's bitmaps hold between them, as one large image may. */
const MAX_IMAGE_PIXELS = 100_000_000;

/** Far enough outside any picture to stand for "everywhere", for a clip that excludes a region. */
const EVERYWHERE = 1e7;

export class GdiPlayer {
  private readonly drawn: MetafileMark[] = [];
  private imagePixels = 0;
  /**
   * A bitmap drawn with a raster operation that combines it with what is beneath — half of a transparent blit — held
   * until its other half shows whether the two make one masked image.
   */
  private pending: PendingBlit | undefined;
  readonly skipped = new Set<string>();
  private state: DcState;
  private readonly saved: DcState[] = [];
  /** The path between `BeginPath` and `EndPath`, in device units; `undefined` outside one. */
  private path: DrawPathCommand[] | undefined;
  /** The path `EndPath` closed, ready for `FillPath`, `StrokePath` or `SelectClipPath`. */
  private finishedPath: DrawPathCommand[] | undefined;

  /**
   * @param pixelsPerMm The reference device's resolution, which the fixed mapping modes (`MM_LOMETRIC` …) need.
   */
  constructor(private readonly pixelsPerMm: DrawPoint) {
    this.state = {
      mapMode: 1,
      windowOrg: { x: 0, y: 0 },
      windowExt: { x: 1, y: 1 },
      viewportOrg: { x: 0, y: 0 },
      viewportExt: { x: 1, y: 1 },
      world: IDENTITY_MATRIX,
      pen: STOCK_OBJECTS[7] as GdiPen,
      brush: STOCK_OBJECTS[0] as GdiBrush,
      font: SYSTEM_FONT,
      textColor: BLACK,
      bkColor: WHITE,
      bkMode: 2,
      textAlign: 0,
      polyFillMode: 1,
      arcDirection: 1,
      miterLimit: 10,
      current: { x: 0, y: 0 },
      clip: []
    };
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Mapping.
  // ---------------------------------------------------------------------------------------------------------------

  /** Logical to device units: the world transform, then the page transform. */
  transform(): Matrix {
    const s = this.state;
    let sx: number;
    let sy: number;
    const mm = this.pixelsPerMm;
    switch (s.mapMode) {
      case 2: // MM_LOMETRIC, 0.1 mm, Y up
        [sx, sy] = [mm.x / 10, -mm.y / 10];
        break;
      case 3: // MM_HIMETRIC, 0.01 mm
        [sx, sy] = [mm.x / 100, -mm.y / 100];
        break;
      case 4: // MM_LOENGLISH, 0.01 inch
        [sx, sy] = [(mm.x * 25.4) / 100, (-mm.y * 25.4) / 100];
        break;
      case 5: // MM_HIENGLISH, 0.001 inch
        [sx, sy] = [(mm.x * 25.4) / 1000, (-mm.y * 25.4) / 1000];
        break;
      case 6: // MM_TWIPS
        [sx, sy] = [(mm.x * 25.4) / 1440, (-mm.y * 25.4) / 1440];
        break;
      case 7: // MM_ISOTROPIC: the smaller scale on both axes, each keeping its sign
      case 8: {
        sx = s.windowExt.x === 0 ? 1 : s.viewportExt.x / s.windowExt.x;
        sy = s.windowExt.y === 0 ? 1 : s.viewportExt.y / s.windowExt.y;
        if (s.mapMode === 7) {
          const smaller = Math.min(Math.abs(sx), Math.abs(sy));
          sx = Math.sign(sx || 1) * smaller;
          sy = Math.sign(sy || 1) * smaller;
        }
        break;
      }
      default:
        [sx, sy] = [1, 1];
    }
    const page: Matrix = {
      a: sx,
      b: 0,
      c: 0,
      d: sy,
      e: s.viewportOrg.x - s.windowOrg.x * sx,
      f: s.viewportOrg.y - s.windowOrg.y * sy
    };
    return multiplyMatrix(page, s.world);
  }

  private device(x: number, y: number): DrawPoint {
    return applyMatrix(this.transform(), x, y);
  }

  /** A logical length along x and along y, in device units, as a single scale. */
  private deviceLength(length: number): number {
    const m = this.transform();
    return Math.abs(length) * Math.sqrt(Math.abs(m.a * m.d - m.b * m.c));
  }

  setMapMode(mode: number): void {
    this.state.mapMode = mode;
    if (mode !== 7 && mode !== 8) {
      // Choosing a fixed mode puts the extents back to the mode's own.
      this.state.windowExt = { x: 1, y: 1 };
      this.state.viewportExt = { x: 1, y: 1 };
    }
  }

  setWindowOrg(x: number, y: number): void {
    this.state.windowOrg = { x, y };
  }

  setWindowExt(x: number, y: number): void {
    if (this.state.mapMode === 7 || this.state.mapMode === 8) {
      this.state.windowExt = { x, y };
    }
  }

  setViewportOrg(x: number, y: number): void {
    this.state.viewportOrg = { x, y };
  }

  setViewportExt(x: number, y: number): void {
    if (this.state.mapMode === 7 || this.state.mapMode === 8) {
      this.state.viewportExt = { x, y };
    }
  }

  offsetWindowOrg(dx: number, dy: number): void {
    this.state.windowOrg = { x: this.state.windowOrg.x + dx, y: this.state.windowOrg.y + dy };
  }

  offsetViewportOrg(dx: number, dy: number): void {
    this.state.viewportOrg = { x: this.state.viewportOrg.x + dx, y: this.state.viewportOrg.y + dy };
  }

  scaleWindowExt(xNum: number, xDenom: number, yNum: number, yDenom: number): void {
    if ((this.state.mapMode === 7 || this.state.mapMode === 8) && xDenom !== 0 && yDenom !== 0) {
      this.state.windowExt = {
        x: (this.state.windowExt.x * xNum) / xDenom,
        y: (this.state.windowExt.y * yNum) / yDenom
      };
    }
  }

  scaleViewportExt(xNum: number, xDenom: number, yNum: number, yDenom: number): void {
    if ((this.state.mapMode === 7 || this.state.mapMode === 8) && xDenom !== 0 && yDenom !== 0) {
      this.state.viewportExt = {
        x: (this.state.viewportExt.x * xNum) / xDenom,
        y: (this.state.viewportExt.y * yNum) / yDenom
      };
    }
  }

  setWorldTransform(matrix: Matrix): void {
    this.state.world = matrix;
  }

  /** `MWT_IDENTITY` (1), `MWT_LEFTMULTIPLY` (2), `MWT_RIGHTMULTIPLY` (3), `MWT_SET` (4). */
  modifyWorldTransform(matrix: Matrix, mode: number): void {
    const s = this.state;
    switch (mode) {
      case 1:
        s.world = IDENTITY_MATRIX;
        break;
      case 2:
        s.world = multiplyMatrix(s.world, matrix);
        break;
      case 3:
        s.world = multiplyMatrix(matrix, s.world);
        break;
      case 4:
        s.world = matrix;
        break;
    }
  }

  // ---------------------------------------------------------------------------------------------------------------
  // State.
  // ---------------------------------------------------------------------------------------------------------------

  saveDc(): void {
    // The clip list is replaced, never changed in place, so the saved state can share it.
    this.saved.push({ ...this.state });
  }

  /** `RestoreDC(n)`: a negative `n` counts back from the latest save, a positive one names it from the first. */
  restoreDc(n: number): void {
    const index = n < 0 ? this.saved.length + n : n - 1;
    if (index < 0 || index >= this.saved.length) {
      return;
    }
    this.state = this.saved[index]!;
    this.saved.length = index;
  }

  select(object: GdiObject): void {
    if (object.kind === "pen") {
      this.state.pen = object;
    } else if (object.kind === "brush") {
      this.state.brush = object;
    } else if (object.kind === "font") {
      this.state.font = object;
    }
  }

  setTextColor(color: MetafileColor): void {
    this.state.textColor = color;
  }

  setBkColor(color: MetafileColor): void {
    this.state.bkColor = color;
  }

  setBkMode(mode: number): void {
    this.state.bkMode = mode;
  }

  setTextAlign(align: number): void {
    this.state.textAlign = align;
  }

  setPolyFillMode(mode: number): void {
    this.state.polyFillMode = mode;
  }

  setArcDirection(direction: number): void {
    this.state.arcDirection = direction;
  }

  setMiterLimit(limit: number): void {
    this.state.miterLimit = limit;
  }

  get currentFont(): GdiFont {
    return this.state.font;
  }

  get currentBrush(): GdiBrush {
    return this.state.brush;
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Clipping.
  // ---------------------------------------------------------------------------------------------------------------

  private rectangleCommands(
    left: number,
    top: number,
    right: number,
    bottom: number
  ): DrawPathCommand[] {
    const corners = [
      this.device(left, top),
      this.device(right, top),
      this.device(right, bottom),
      this.device(left, bottom)
    ];
    return [
      { op: "move", ...corners[0]! },
      { op: "line", ...corners[1]! },
      { op: "line", ...corners[2]! },
      { op: "line", ...corners[3]! },
      { op: "close" }
    ];
  }

  intersectClipRect(left: number, top: number, right: number, bottom: number): void {
    this.state.clip = [
      ...this.state.clip,
      { commands: this.rectangleCommands(left, top, right, bottom), rule: "nonzero" }
    ];
  }

  excludeClipRect(left: number, top: number, right: number, bottom: number): void {
    this.state.clip = [
      ...this.state.clip,
      complement(this.rectangleCommands(left, top, right, bottom))
    ];
  }

  /**
   * A clip region, given as device rectangles (an EMF's `RgnData`), combined with the clip by `RGN_*` mode: 1 and, 2
   * or, 3 xor, 4 diff, 5 copy. An empty region with copy removes the clip.
   */
  selectClipRegion(
    rects: readonly { left: number; top: number; right: number; bottom: number }[] | undefined,
    mode: number
  ): void {
    if (rects === undefined || rects.length === 0) {
      if (mode === 5) {
        this.state.clip = [];
      }
      return;
    }
    const region: MetafileClip = {
      rule: "nonzero",
      commands: rects.flatMap(rect => deviceRectangle(rect.left, rect.top, rect.right, rect.bottom))
    };
    this.combineClip(region, mode);
  }

  /** `OffsetClipRgn`: the clip moved by a logical offset. */
  offsetClip(dx: number, dy: number): void {
    const m = this.transform();
    const shift = { x: m.a * dx + m.c * dy, y: m.b * dx + m.d * dy };
    const move = (commands: readonly DrawPathCommand[]): DrawPathCommand[] =>
      commands.map(command =>
        command.op === "close"
          ? command
          : command.op === "cubic"
            ? {
                ...command,
                x1: command.x1 + shift.x,
                y1: command.y1 + shift.y,
                x2: command.x2 + shift.x,
                y2: command.y2 + shift.y,
                x: command.x + shift.x,
                y: command.y + shift.y
              }
            : { ...command, x: command.x + shift.x, y: command.y + shift.y }
      );
    this.state.clip = this.state.clip.map(clip => ({ ...clip, commands: move(clip.commands) }));
  }

  /** `SelectClipPath`: the path `EndPath` closed becomes, or joins, the clip. */
  selectClipPath(mode: number): void {
    if (this.finishedPath === undefined) {
      return;
    }
    this.combineClip({ commands: this.finishedPath, rule: this.fillRule() }, mode);
    this.finishedPath = undefined;
  }

  private combineClip(region: MetafileClip, mode: number): void {
    switch (mode) {
      case 1:
        this.state.clip = [...this.state.clip, region];
        break;
      case 4:
        this.state.clip = [...this.state.clip, complement(region.commands)];
        break;
      case 5:
        this.state.clip = [region];
        break;
      default:
        this.skipped.add(
          "a clip region combined by union or exclusive-or, drawn with the clip it had"
        );
    }
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Paths.
  // ---------------------------------------------------------------------------------------------------------------

  beginPath(): void {
    this.path = [];
    this.finishedPath = undefined;
  }

  endPath(): void {
    this.finishedPath = this.path;
    this.path = undefined;
  }

  abortPath(): void {
    this.path = undefined;
    this.finishedPath = undefined;
  }

  closeFigure(): void {
    if (this.path !== undefined && this.path.length > 0) {
      this.path.push({ op: "close" });
    }
  }

  fillPath(): void {
    this.paintFinished(true, false);
  }

  strokePath(): void {
    this.paintFinished(false, true);
  }

  strokeAndFillPath(): void {
    this.paintFinished(true, true);
  }

  private paintFinished(fill: boolean, stroke: boolean): void {
    const commands = this.finishedPath;
    this.finishedPath = undefined;
    if (commands !== undefined && commands.length > 0) {
      this.paint(commands, fill, stroke);
    }
  }

  /** Commands in device units, added to the open path or drawn now. `fill` says whether a figure is a closed one. */
  private emit(commands: DrawPathCommand[], fill: boolean, stroke: boolean): void {
    if (commands.length === 0) {
      return;
    }
    if (this.path !== undefined) {
      // One at a time: a large figure spread into `push`'s arguments overflows the stack.
      for (const command of commands) {
        this.path.push(command);
      }
      return;
    }
    this.paint(commands, fill, stroke);
  }

  private fillRule(): "nonzero" | "evenodd" {
    return this.state.polyFillMode === 2 ? "nonzero" : "evenodd";
  }

  private paint(commands: readonly DrawPathCommand[], fill: boolean, stroke: boolean): void {
    const brush = this.state.brush;
    const filled = fill && brush.style !== 1;
    const pen = stroke ? this.stroke() : undefined;
    if (!filled && pen === undefined) {
      return;
    }
    const clip = this.state.clip;
    const rule = this.fillRule();
    if (filled && brush.style === 2) {
      // A hatched brush: its background first when the mode is opaque, then the lines.
      const lines = HATCHES[brush.hatch ?? 0] ?? ["horizontal"];
      this.push({
        kind: "path",
        commands,
        ...(this.state.bkMode === 2 ? { fill: { color: this.state.bkColor, rule } } : {}),
        hatch: { color: brush.color, lines },
        ...(pen === undefined ? {} : { stroke: pen }),
        clip
      });
      return;
    }
    const pattern =
      filled && brush.pattern !== undefined
        ? {
            ...brush.pattern,
            transform: { a: brush.pattern.width, b: 0, c: 0, d: brush.pattern.height, e: 0, f: 0 }
          }
        : undefined;
    this.push({
      kind: "path",
      commands,
      ...(filled && pattern === undefined ? { fill: { color: brush.color, rule } } : {}),
      ...(pattern === undefined ? {} : { pattern, fill: { color: brush.color, rule } }),
      ...(pen === undefined ? {} : { stroke: pen }),
      clip
    });
  }

  /** The selected pen as a stroke in device units, or `undefined` for a null pen. */
  private stroke(): MetafileStroke | undefined {
    const pen = this.state.pen;
    const style = pen.style & 0x0f;
    if (style === 5) {
      return undefined;
    }
    // GDI draws no line thinner than a pixel.
    const width = pen.cosmetic || pen.width === 0 ? 1 : Math.max(1, this.deviceLength(pen.width));
    // A cosmetic pen's dashes are in device pixels; a geometric one's scale with its width.
    const unit = pen.cosmetic ? 1 : width;
    const dashes: Readonly<Record<number, readonly number[]>> = pen.cosmetic
      ? { 1: [18, 6], 2: [3, 3], 3: [9, 6, 3, 6], 4: [9, 3, 3, 3, 3, 3] }
      : PEN_WIDTH_DASHES;
    const dashed = !(pen.logical === true && width > 1);
    const pattern = !dashed
      ? undefined
      : style === 7 && pen.userStyle !== undefined
        ? pen.userStyle.map(length => (pen.cosmetic ? length : this.deviceLength(length)))
        : dashes[style]?.map(length => length * unit);
    return {
      color: pen.color,
      width,
      ...(pattern === undefined ? {} : { dash: pattern }),
      cap: pen.cap,
      join: pen.join,
      miterLimit: this.state.miterLimit
    };
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Drawing.
  // ---------------------------------------------------------------------------------------------------------------

  moveTo(x: number, y: number): void {
    this.state.current = { x, y };
    if (this.path !== undefined) {
      this.path.push({ op: "move", ...this.device(x, y) });
    }
  }

  lineTo(x: number, y: number): void {
    const from = this.state.current;
    this.state.current = { x, y };
    if (this.path !== undefined) {
      if (this.path.length === 0) {
        this.path.push({ op: "move", ...this.device(from.x, from.y) });
      }
      this.path.push({ op: "line", ...this.device(x, y) });
      return;
    }
    this.paint(
      [
        { op: "move", ...this.device(from.x, from.y) },
        { op: "line", ...this.device(x, y) }
      ],
      false,
      true
    );
  }

  /** `Polyline`, `Polygon` and their `…To` forms. */
  poly(points: readonly DrawPoint[], closed: boolean, fromCurrent = false): void {
    if (points.length === 0) {
      return;
    }
    const all = fromCurrent ? [this.state.current, ...points] : points;
    const commands: DrawPathCommand[] = all.map((point, index) => ({
      op: index === 0 ? "move" : "line",
      ...this.device(point.x, point.y)
    }));
    if (fromCurrent && this.path !== undefined && this.path.length > 0) {
      commands.shift();
    }
    if (closed) {
      commands.push({ op: "close" });
    }
    if (fromCurrent) {
      this.state.current = points[points.length - 1]!;
    }
    this.emit(commands, closed, true);
  }

  /** `PolyPolygon` / `PolyPolyline`: several figures as one mark, so a polygon's holes are holes. */
  polyPoly(figures: readonly (readonly DrawPoint[])[], closed: boolean): void {
    const commands: DrawPathCommand[] = [];
    for (const points of figures) {
      points.forEach((point, index) =>
        commands.push({ op: index === 0 ? "move" : "line", ...this.device(point.x, point.y) })
      );
      if (closed && points.length > 0) {
        commands.push({ op: "close" });
      }
    }
    this.emit(commands, closed, true);
  }

  /** `PolyBezier` (its first point a start) and `PolyBezierTo` (from the current position). */
  polyBezier(points: readonly DrawPoint[], fromCurrent: boolean): void {
    const all = fromCurrent ? [this.state.current, ...points] : points;
    if (all.length < 4) {
      return;
    }
    const commands: DrawPathCommand[] = [];
    if (!(fromCurrent && this.path !== undefined && this.path.length > 0)) {
      commands.push({ op: "move", ...this.device(all[0]!.x, all[0]!.y) });
    }
    for (let at = 1; at + 2 < all.length; at += 3) {
      const [c1, c2, end] = [
        this.device(all[at]!.x, all[at]!.y),
        this.device(all[at + 1]!.x, all[at + 1]!.y),
        this.device(all[at + 2]!.x, all[at + 2]!.y)
      ];
      commands.push({ op: "cubic", x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y });
    }
    if (fromCurrent) {
      this.state.current = points[points.length - 1]!;
    }
    this.emit(commands, false, true);
  }

  /** `PolyDraw`: each point's type says a move (6), a line (2) or a Bézier point (4), with 1 to close the figure. */
  polyDraw(points: readonly DrawPoint[], types: readonly number[]): void {
    const commands: DrawPathCommand[] = [];
    let current = this.state.current;
    let started = false;
    for (let index = 0; index < points.length; index++) {
      const type = types[index] ?? 2;
      const point = points[index]!;
      if ((type & ~1) === 6) {
        commands.push({ op: "move", ...this.device(point.x, point.y) });
        started = true;
      } else {
        if (!started) {
          commands.push({ op: "move", ...this.device(current.x, current.y) });
          started = true;
        }
        if ((type & ~1) === 4 && index + 2 < points.length) {
          const [c1, c2, end] = [
            this.device(point.x, point.y),
            this.device(points[index + 1]!.x, points[index + 1]!.y),
            this.device(points[index + 2]!.x, points[index + 2]!.y)
          ];
          commands.push({
            op: "cubic",
            x1: c1.x,
            y1: c1.y,
            x2: c2.x,
            y2: c2.y,
            x: end.x,
            y: end.y
          });
          index += 2;
        } else {
          commands.push({ op: "line", ...this.device(point.x, point.y) });
        }
      }
      if ((types[index] ?? 0) & 1) {
        commands.push({ op: "close" });
      }
      current = points[index]!;
    }
    this.state.current = current;
    this.emit(commands, false, true);
  }

  rectangle(left: number, top: number, right: number, bottom: number): void {
    this.emit(this.rectangleCommands(left, top, right, bottom), true, true);
  }

  roundRect(
    left: number,
    top: number,
    right: number,
    bottom: number,
    width: number,
    height: number
  ): void {
    const [x0, x1] = [Math.min(left, right), Math.max(left, right)];
    const [y0, y1] = [Math.min(top, bottom), Math.max(top, bottom)];
    const rx = Math.min(Math.abs(width) / 2, (x1 - x0) / 2);
    const ry = Math.min(Math.abs(height) / 2, (y1 - y0) / 2);
    const [kx, ky] = [rx * KAPPA, ry * KAPPA];
    const logical: DrawPathCommand[] = [
      { op: "move", x: x0 + rx, y: y0 },
      { op: "line", x: x1 - rx, y: y0 },
      { op: "cubic", x1: x1 - rx + kx, y1: y0, x2: x1, y2: y0 + ry - ky, x: x1, y: y0 + ry },
      { op: "line", x: x1, y: y1 - ry },
      { op: "cubic", x1: x1, y1: y1 - ry + ky, x2: x1 - rx + kx, y2: y1, x: x1 - rx, y: y1 },
      { op: "line", x: x0 + rx, y: y1 },
      { op: "cubic", x1: x0 + rx - kx, y1: y1, x2: x0, y2: y1 - ry + ky, x: x0, y: y1 - ry },
      { op: "line", x: x0, y: y0 + ry },
      { op: "cubic", x1: x0, y1: y0 + ry - ky, x2: x0 + rx - kx, y2: y0, x: x0 + rx, y: y0 },
      { op: "close" }
    ];
    this.emit(this.toDevice(logical), true, true);
  }

  ellipse(left: number, top: number, right: number, bottom: number): void {
    const cx = (left + right) / 2;
    const cy = (top + bottom) / 2;
    const rx = Math.abs(right - left) / 2;
    const ry = Math.abs(bottom - top) / 2;
    const [kx, ky] = [rx * KAPPA, ry * KAPPA];
    const logical: DrawPathCommand[] = [
      { op: "move", x: cx + rx, y: cy },
      { op: "cubic", x1: cx + rx, y1: cy + ky, x2: cx + kx, y2: cy + ry, x: cx, y: cy + ry },
      { op: "cubic", x1: cx - kx, y1: cy + ry, x2: cx - rx, y2: cy + ky, x: cx - rx, y: cy },
      { op: "cubic", x1: cx - rx, y1: cy - ky, x2: cx - kx, y2: cy - ry, x: cx, y: cy - ry },
      { op: "cubic", x1: cx + kx, y1: cy - ry, x2: cx + rx, y2: cy - ky, x: cx + rx, y: cy },
      { op: "close" }
    ];
    this.emit(this.toDevice(logical), true, true);
  }

  /**
   * `Arc`, `ArcTo`, `Chord` and `Pie`: the part of the ellipse in the box from where the ray to `start` meets it to
   * where the ray to `end` does, in the arc direction — counter-clockwise as the device shows it unless set otherwise.
   */
  arc(
    box: { left: number; top: number; right: number; bottom: number },
    start: DrawPoint,
    end: DrawPoint,
    kind: "arc" | "arcTo" | "chord" | "pie"
  ): void {
    const cx = (box.left + box.right) / 2;
    const cy = (box.top + box.bottom) / 2;
    const rx = Math.abs(box.right - box.left) / 2;
    const ry = Math.abs(box.bottom - box.top) / 2;
    if (rx === 0 || ry === 0) {
      return;
    }
    const angleOf = (point: DrawPoint): number =>
      Math.atan2((point.y - cy) / ry, (point.x - cx) / rx);
    const from = angleOf(start);
    let to = angleOf(end);
    // In logical units with Y down, an increasing angle turns clockwise on the device unless the mapping mirrors
    // it; GDI's default direction is counter-clockwise as the device shows it.
    const m = this.transform();
    const mirrored = m.a * m.d - m.b * m.c < 0;
    const clockwiseOnDevice = this.state.arcDirection === 2;
    const increasing = clockwiseOnDevice !== mirrored;
    if (increasing) {
      while (to <= from) {
        to += Math.PI * 2;
      }
    } else {
      while (to >= from) {
        to -= Math.PI * 2;
      }
    }
    const on = (angle: number): DrawPoint => ({
      x: cx + rx * Math.cos(angle),
      y: cy + ry * Math.sin(angle)
    });
    const first = on(from);
    const logical: DrawPathCommand[] = [];
    if (kind === "pie") {
      logical.push({ op: "move", x: cx, y: cy }, { op: "line", ...first });
    } else if (kind === "arcTo") {
      logical.push({ op: "move", ...this.state.current }, { op: "line", ...first });
    } else {
      logical.push({ op: "move", ...first });
    }
    // Quarter turns at most, so each piece is one exact cubic.
    const pieces = Math.max(1, Math.ceil(Math.abs(to - from) / (Math.PI / 2)));
    let previous = first;
    for (let index = 1; index <= pieces; index++) {
      const next = on(from + ((to - from) * index) / pieces);
      logical.push(...arcToCubics(previous, rx, ry, 0, false, increasing, next));
      previous = next;
    }
    if (kind === "pie" || kind === "chord") {
      logical.push({ op: "close" });
    }
    if (kind === "arcTo") {
      this.state.current = previous;
    }
    let commands = this.toDevice(logical);
    if (kind === "arcTo" && this.path !== undefined && this.path.length > 0) {
      commands = commands.slice(1);
    }
    this.emit(commands, kind === "pie" || kind === "chord", true);
  }

  /** `AngleArc`: a line from the current position to the circle's start, then the arc, counter-clockwise for a positive sweep. */
  angleArc(
    cx: number,
    cy: number,
    radius: number,
    startDegrees: number,
    sweepDegrees: number
  ): void {
    // A sweep past a whole turn draws the same circle again: one turn is all that shows.
    const start = ((Number.isFinite(startDegrees) ? startDegrees : 0) * Math.PI) / 180;
    const sweep =
      ((Number.isFinite(sweepDegrees) ? Math.max(-360, Math.min(360, sweepDegrees)) : 0) *
        Math.PI) /
      180;
    // Counter-clockwise on a Y-down device is a decreasing angle; a clockwise arc direction mirrors the angles, as
    // LibreOffice draws `TestAngleArc.emf` (its EmfImportTest).
    const turn = this.state.arcDirection === 2 ? 1 : -1;
    const on = (angle: number): DrawPoint => ({
      x: cx + radius * Math.cos(angle),
      y: cy + turn * radius * Math.sin(angle)
    });
    const first = on(start);
    const logical: DrawPathCommand[] = [
      { op: "move", ...this.state.current },
      { op: "line", ...first }
    ];
    const pieces = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2)));
    let previous = first;
    for (let index = 1; index <= pieces; index++) {
      const next = on(start + (sweep * index) / pieces);
      logical.push(...arcToCubics(previous, radius, radius, 0, false, turn * sweep > 0, next));
      previous = next;
    }
    this.state.current = previous;
    let commands = this.toDevice(logical);
    if (this.path !== undefined && this.path.length > 0) {
      commands = commands.slice(1);
    }
    this.emit(commands, false, true);
  }

  private toDevice(commands: readonly DrawPathCommand[]): DrawPathCommand[] {
    return commands.map(command => {
      switch (command.op) {
        case "move":
        case "line":
          return { op: command.op, ...this.device(command.x, command.y) };
        case "cubic": {
          const c1 = this.device(command.x1, command.y1);
          const c2 = this.device(command.x2, command.y2);
          const end = this.device(command.x, command.y);
          return { op: "cubic", x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y };
        }
        default:
          return command;
      }
    });
  }

  /** `PatBlt`, and a blit with no source bitmap: the box filled as its raster operation says. */
  fillBox(left: number, top: number, width: number, height: number, rop: number): void {
    // The operations with no source: the brush (PATCOPY), black, white, or the destination left alone (DSTCOPY).
    // The ones that read the destination (PATINVERT, DSTINVERT, …) cannot be expressed by painting over it.
    let color: MetafileColor;
    switch (rop) {
      case 0x00f00021:
        // The brush, hatch or pattern included, as any fill with it paints.
        this.paint(this.rectangleCommands(left, top, left + width, top + height), true, false);
        return;
      case 0x00000042:
        color = BLACK;
        break;
      case 0x00ff0062:
        color = WHITE;
        break;
      case 0x00aa0029:
        return;
      default:
        this.skipped.add(
          `a fill with raster operation 0x${rop.toString(16)}, which reads what is beneath it`
        );
        return;
    }
    this.push({
      kind: "path",
      commands: this.rectangleCommands(left, top, left + width, top + height),
      fill: { color, rule: "nonzero" },
      clip: this.state.clip
    });
  }

  /** A filled box in device units, for a text's opaque background. */
  private fillDeviceBox(corners: readonly DrawPoint[], color: MetafileColor): void {
    this.push({
      kind: "path",
      commands: [
        { op: "move", ...corners[0]! },
        { op: "line", ...corners[1]! },
        { op: "line", ...corners[2]! },
        { op: "line", ...corners[3]! },
        { op: "close" }
      ],
      fill: { color, rule: "nonzero" },
      clip: this.state.clip
    });
  }

  /**
   * `FillRgn` and `PaintRgn`'s region, in device rectangles, filled with `brush` — the one `FillRgn` names, the
   * selected one for `PaintRgn`. No brush, or the null brush, fills nothing.
   */
  fillDeviceRects(
    rects: readonly { left: number; top: number; right: number; bottom: number }[],
    brush: GdiObject | undefined
  ): void {
    const fill = brush?.kind === "brush" && brush.style !== 1 ? brush.color : undefined;
    if (fill === undefined || rects.length === 0) {
      return;
    }
    this.push({
      kind: "path",
      commands: rects.flatMap(rect =>
        deviceRectangle(rect.left, rect.top, rect.right, rect.bottom)
      ),
      fill: { color: fill, rule: "nonzero" },
      clip: this.state.clip
    });
  }

  /**
   * A bitmap stretched over the logical box `(x, y, width, height)` — a negative size mirrors it, as GDI does.
   * `rop` is the raster operation; anything but a copy of the source is drawn as one.
   */
  drawBitmap(
    pixels: { width: number; height: number; rgba: Uint8Array },
    box: { x: number; y: number; width: number; height: number },
    rop: number
  ): void {
    const m = multiplyMatrix(this.transform(), {
      a: box.width,
      b: 0,
      c: 0,
      d: box.height,
      e: box.x,
      f: box.y
    });
    const blit: Blit = { pixels, transform: m, clip: this.state.clip };
    // A transparent blit is two or three of these on one box: the mask ANDed in (black where the image shows),
    // and the image ORed or XORed over it (black where it does not) — before, after, or both. Together they are
    // the image with the mask's black as its opaque part, which a page draws without reading what is beneath.
    if (rop === SRCAND || rop === SRCPAINT || rop === SRCINVERT) {
      const pending = this.pending;
      const same = pending !== undefined && sameMatrix(pending.transform, m);
      if (rop === SRCAND) {
        if (same && pending!.image !== undefined && pending!.mask === undefined) {
          pending!.mask = blit;
          return;
        }
        this.flushPending();
        this.pending = { transform: m, mask: blit };
        return;
      }
      if (same && pending!.mask !== undefined) {
        this.pending = undefined;
        this.record(maskedImage(blit, pending!.mask));
        return;
      }
      this.flushPending();
      this.pending = { transform: m, image: blit };
      return;
    }
    if (rop !== SRCCOPY && rop !== 0) {
      this.skipped.add(
        `a bitmap drawn with raster operation 0x${rop.toString(16)}, drawn as a copy`
      );
    }
    this.push({ kind: "image", ...pixels, transform: m, clip: this.state.clip });
  }

  /**
   * A mark, after any half-finished transparent blit, which is drawn as far as it went. Past `MAX_MARKS` the rest
   * are left out and said to be: a small file — a nested picture drawn many times over, each drawing another — can
   * otherwise ask for more than a page can hold.
   */
  push(mark: MetafileMark): void {
    this.flushPending();
    this.record(mark);
  }

  private record(mark: MetafileMark): void {
    if (this.drawn.length >= MAX_MARKS) {
      this.skipped.add(`marks past the first ${MAX_MARKS.toLocaleString("en-US")}`);
      return;
    }
    if (mark.kind === "image") {
      // Every bitmap is held until the page is written: a few bytes of run-length data can each ask for a large one.
      const pixels = mark.width * mark.height;
      if (this.imagePixels + pixels > MAX_IMAGE_PIXELS) {
        this.skipped.add("bitmaps past the pixels one picture holds");
        return;
      }
      this.imagePixels += pixels;
    }
    this.drawn.push(mark);
  }

  /** The marks, every blit finished. */
  finish(): MetafileMark[] {
    this.flushPending();
    return this.drawn;
  }

  /**
   * A blit whose other half never came: a mask alone is its black (AND leaves the rest as it was), an image alone its
   * non-black pixels (OR and XOR leave black alone).
   */
  private flushPending(): void {
    const pending = this.pending;
    if (pending === undefined) {
      return;
    }
    this.pending = undefined;
    if (pending.image !== undefined && pending.mask !== undefined) {
      this.record(maskedImage(pending.image, pending.mask));
    } else if (pending.mask !== undefined) {
      this.record(keyedImage(pending.mask, "white"));
    } else if (pending.image !== undefined) {
      this.record(keyedImage(pending.image, "black"));
    }
  }

  /**
   * `ExtTextOut` and `TextOut`: `text` at the logical reference point, aligned by `SetTextAlign`, each character
   * advanced by `dx` (logical units) when given. `rect`, with `ETO_OPAQUE` (2), is filled with the background
   * colour first, and with `ETO_CLIPPED` (4) clips the text.
   */
  text(
    x: number,
    y: number,
    raw: string,
    options: {
      dx?: readonly number[];
      /** With `ETO_PDY`: each character's vertical offset from the one before, upward, in logical units. */
      dy?: readonly number[];
      flags?: number;
      rect?: { left: number; top: number; right: number; bottom: number };
      /** The record's graphics mode, which an EMF text record carries itself: advanced turns text with the world. */
      advanced?: boolean;
    }
  ): void {
    const s = this.state;
    const font = s.font;
    const flags = options.flags ?? 0;
    // A string a writer ended with its null: the null is not text.
    const end = raw.indexOf("\0");
    const text = end < 0 ? raw : raw.slice(0, end);
    // A record that says nothing of the graphics mode (WMF's) is in the compatible one.
    const advanced = options.advanced ?? false;
    const updateCp = (s.textAlign & 1) !== 0;
    const origin = updateCp ? s.current : { x, y };
    if (options.rect !== undefined && (flags & 2) !== 0) {
      const r = options.rect;
      this.fillDeviceBox(
        [
          this.device(r.left, r.top),
          this.device(r.right, r.top),
          this.device(r.right, r.bottom),
          this.device(r.left, r.bottom)
        ],
        s.bkColor
      );
    }
    if (text.length === 0) {
      return;
    }
    const m = this.transform();
    // The em size: a negative height is one, a positive one the cell height, of which the em is about 87%.
    const cellToEm = 1 / 1.15;
    const emLogical =
      font.height < 0 ? -font.height : font.height === 0 ? 12 : font.height * cellToEm;
    const size = Math.hypot(m.c * emLogical, m.d * emLogical) || emLogical;
    // The baseline's direction on the device: the escapement, counter-clockwise as shown, turned with the world
    // transform when that turns text (advanced mode).
    let angle = font.escapement / 10;
    if (advanced) {
      const turned = applyMatrix(
        { ...s.world, e: 0, f: 0 },
        Math.cos((angle * Math.PI) / 180),
        -Math.sin((angle * Math.PI) / 180)
      );
      angle = (-Math.atan2(turned.y, turned.x) * 180) / Math.PI;
    }
    const radians = (angle * Math.PI) / 180;
    const along = { x: Math.cos(radians), y: -Math.sin(radians) };
    const up = { x: -Math.sin(radians), y: -Math.cos(radians) };
    const scaleX = Math.hypot(m.a, m.b) || 1;
    const scaleY = Math.hypot(m.c, m.d) || 1;
    const spaced =
      options.dx === undefined
        ? undefined
        : cumulative(options.dx.slice(0, text.length).map(value => value * scaleX));
    // Right-to-left text is one run, so its letters join and it reads in the right order; its advances still give
    // its width.
    const advances = spaced !== undefined && RIGHT_TO_LEFT.test(text) ? undefined : spaced;
    const rises =
      options.dy === undefined || advances === undefined
        ? undefined
        : [0, ...cumulative(options.dy.slice(0, text.length - 1).map(value => value * scaleY))];
    const measured =
      spaced?.[spaced.length - 1] ??
      measureTextWidthPx(text, {
        name: font.face,
        size: size * 0.75,
        bold: font.weight >= 600,
        italic: font.italic
      });
    const horizontal = s.textAlign & 6;
    const vertical = s.textAlign & 24;
    const anchor = horizontal === 6 ? "middle" : horizontal === 2 ? "end" : "start";
    // Arial's ascent and descent, as the share of the em GDI aligns a top or a bottom to.
    const ascent = size * 0.905;
    const descent = size * 0.212;
    const shift = vertical === 0 ? -ascent : vertical === 8 ? descent : 0;
    const reference = applyMatrix(m, origin.x, origin.y);
    const baseline = { x: reference.x + up.x * shift, y: reference.y + up.y * shift };
    const startOffset = anchor === "start" ? 0 : anchor === "middle" ? -measured / 2 : -measured;
    if (s.bkMode === 2 && (flags & 2) === 0) {
      const at = (offset: number, rise: number): DrawPoint => ({
        x: baseline.x + along.x * (startOffset + offset) + up.x * rise,
        y: baseline.y + along.y * (startOffset + offset) + up.y * rise
      });
      this.fillDeviceBox(
        [at(0, ascent), at(measured, ascent), at(measured, -descent), at(0, -descent)],
        s.bkColor
      );
    }
    const clip =
      options.rect !== undefined && (flags & 4) !== 0
        ? [
            ...s.clip,
            {
              commands: this.rectangleCommands(
                options.rect.left,
                options.rect.top,
                options.rect.right,
                options.rect.bottom
              ),
              rule: "nonzero" as const
            }
          ]
        : s.clip;
    this.push({
      kind: "text",
      text,
      // Explicit advances place each character from the run's start, whatever the alignment; a right-to-left run
      // spaced by them starts at its left edge.
      x: spaced === undefined ? baseline.x : baseline.x + along.x * startOffset,
      y: spaced === undefined ? baseline.y : baseline.y + along.y * startOffset,
      ...(advances === undefined ? {} : { advances: [0, ...advances.slice(0, -1)] }),
      ...(rises === undefined || rises.every(rise => rise === 0) ? {} : { rises }),
      size,
      family: font.face || "Arial",
      bold: font.weight >= 600,
      italic: font.italic,
      underline: font.underline,
      strikeout: font.strikeout,
      color: s.textColor,
      angle,
      anchor: spaced === undefined ? anchor : "start",
      clip
    });
    if (updateCp) {
      const advance = measured / scaleX;
      s.current = {
        x: origin.x + (anchor === "start" ? advance : anchor === "end" ? -advance : 0),
        y: origin.y
      };
    }
  }
}

/** `SRCCOPY`: the source, as it is. */
export const SRCCOPY = 0x00cc0020;
const SRCAND = 0x008800c6;
const SRCPAINT = 0x00ee0086;
const SRCINVERT = 0x00660046;

interface Blit {
  readonly pixels: { width: number; height: number; rgba: Uint8Array };
  readonly transform: Matrix;
  readonly clip: readonly MetafileClip[];
}

interface PendingBlit {
  readonly transform: Matrix;
  image?: Blit;
  mask?: Blit;
}

function sameMatrix(a: Matrix, b: Matrix): boolean {
  const close = (u: number, v: number): boolean =>
    Math.abs(u - v) <= 1e-6 * Math.max(1, Math.abs(u), Math.abs(v));
  return (
    close(a.a, b.a) &&
    close(a.b, b.b) &&
    close(a.c, b.c) &&
    close(a.d, b.d) &&
    close(a.e, b.e) &&
    close(a.f, b.f)
  );
}

/** The image, opaque where the mask is dark — the mask scaled to the image's size, pixel for pixel. */
function maskedImage(image: Blit, mask: Blit): MetafileMark {
  const { width, height, rgba } = image.pixels;
  const out = rgba.slice();
  const m = mask.pixels;
  for (let y = 0; y < height; y++) {
    const my = Math.min(m.height - 1, Math.floor((y * m.height) / height));
    for (let x = 0; x < width; x++) {
      const mx = Math.min(m.width - 1, Math.floor((x * m.width) / width));
      const at = (my * m.width + mx) * 4;
      const luminance = (m.rgba[at]! + m.rgba[at + 1]! + m.rgba[at + 2]!) / 3;
      out[(y * width + x) * 4 + 3] = luminance < 128 ? 255 : 0;
    }
  }
  return { kind: "image", width, height, rgba: out, transform: image.transform, clip: image.clip };
}

/** A bitmap with the pixels of one colour — the colour its raster operation leaves alone — made transparent. */
function keyedImage(blit: Blit, keyed: "white" | "black"): MetafileMark {
  const { width, height, rgba } = blit.pixels;
  const out = rgba.slice();
  for (let at = 0; at < out.length; at += 4) {
    const sum = out[at]! + out[at + 1]! + out[at + 2]!;
    if ((keyed === "white" && sum === 765) || (keyed === "black" && sum === 0)) {
      out[at + 3] = 0;
    }
  }
  return { kind: "image", width, height, rgba: out, transform: blit.transform, clip: blit.clip };
}

/**
 * The dash styles' lengths in pen widths — dash, dot, dash-dot, dash-dot-dot — as a geometric GDI pen and a GDI+
 * pen draw them.
 */
export const PEN_WIDTH_DASHES: Readonly<Record<number, readonly number[]>> = {
  1: [3, 1],
  2: [1, 1],
  3: [3, 1, 1, 1],
  4: [3, 1, 1, 1, 1, 1]
};

/** A pen style's end cap (`PS_ENDCAP_*`), as GDI's and WMF's pens both state it. */
export function penCap(style: number): "butt" | "round" | "square" {
  const cap = style & 0x0f00;
  return cap === 0x0200 ? "butt" : cap === 0x0100 ? "square" : "round";
}

/** A pen style's join (`PS_JOIN_*`). */
export function penJoin(style: number): "miter" | "round" | "bevel" {
  const join = style & 0xf000;
  return join === 0x2000 ? "miter" : join === 0x1000 ? "bevel" : "round";
}

/** Each `HS_*` hatch's lines, which GDI+'s first six hatch styles share. */
export const HATCHES: Readonly<
  Record<number, readonly ("horizontal" | "vertical" | "down" | "up")[]>
> = {
  0: ["horizontal"],
  1: ["vertical"],
  2: ["down"],
  3: ["up"],
  4: ["horizontal", "vertical"],
  5: ["down", "up"]
};

function deviceRectangle(
  left: number,
  top: number,
  right: number,
  bottom: number
): DrawPathCommand[] {
  return [
    { op: "move", x: left, y: top },
    { op: "line", x: right, y: top },
    { op: "line", x: right, y: bottom },
    { op: "line", x: left, y: bottom },
    { op: "close" }
  ];
}

/** Everywhere but the region: the region inside a box far larger than any picture, filled even-odd. */
export function complement(commands: readonly DrawPathCommand[]): MetafileClip {
  return {
    rule: "evenodd",
    commands: [...deviceRectangle(-EVERYWHERE, -EVERYWHERE, EVERYWHERE, EVERYWHERE), ...commands]
  };
}

/** Hebrew, Arabic, Syriac, Thaana, N'Ko and their presentation forms: the scripts that read right to left. */
const RIGHT_TO_LEFT = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff]/;

function cumulative(values: readonly number[]): number[] {
  let total = 0;
  return values.map(value => (total += value));
}
