/**
 * BIFF8 formatting — `Font`, `Format`, `XF`, `Style` and `Palette` records — as the cell-format table the XLSB reader
 * hands its sheets (`StyleTable`), so a cell read from a `.xls` is styled through the same rules as one read from an
 * `.xlsb` or an `.xlsx`.
 *
 * Two things differ from BIFF12 and both are handled here rather than leaking into the sheet reader:
 *
 * - **One XF list.** BIFF8 keeps style XFs and cell XFs in a single sequence told apart by `fStyle`, and a cell's
 *   `ixfe` indexes the whole sequence. The table is therefore indexed by XF position; the default cell format is the
 *   XF at `DEFAULT_CELL_XF` (`xls/biff/xf.ts`) rather than at 0 ([MS-XLS] 2.4.353, "the 16th XF record … is the default cell XF").
 * - **Colours are palette indices.** An XF has no RGB: every colour is an `Icv` into the workbook's `Palette`
 *   record, or the 56 defaults when it has none. They are resolved to ARGB here, which is the only form that says
 *   the same colour whatever palette a later writer chooses; the system colours (64, 65) and a font's "automatic"
 *   (0x7FFF) are the absence of a choice and are left out, as the XLSB reader leaves out an automatic colour.
 */

import type {
  Alignment,
  Border,
  Borders,
  Color,
  Fill,
  Font,
  Protection,
  Style
} from "@excel/types";
import { isBuiltInNumFmtId, assignNumFmtId } from "@excel/utils/num-fmt-id";
import type { BiffCursor, BiffStrings } from "@excel/xls/biff/reader";
import { HORIZONTAL_ALIGNMENT, READING_ORDER, VERTICAL_ALIGNMENT } from "@excel/xlsb/alignment";
import { borderStyleName } from "@excel/xlsb/border";
import { fillPatternName } from "@excel/xlsb/fill";
import {
  fontCharsetRead,
  INFERRED_FONT_VALUES,
  nameOf,
  UNDERLINE,
  VERTICAL_ALIGN
} from "@excel/xlsb/font";
import type { NamedStyleLike, StyleTable } from "@excel/xlsb/styles";
import type { XfFlags } from "@excel/xlsb/write/types";
import { builtinNumberFormat } from "@excel/xlsx/defaultnumformats";
import { excelNameKey } from "@utils/name-key";
import { LEGACY_INDEXED_PALETTE as DEFAULT_PALETTE } from "@utils/theme-colors";

/** Names of the built-in cell styles a `Style` record names by `istyBuiltIn` ([MS-XLS] 2.5.20). */
const BUILT_IN_STYLE_NAMES: readonly string[] = [
  "Normal",
  "RowLevel_",
  "ColLevel_",
  "Comma",
  "Currency",
  "Percent",
  "Comma [0]",
  "Currency [0]",
  "Hyperlink",
  "Followed Hyperlink"
];

/** One `XF` record, decoded but not yet resolved against fonts, formats and the palette. */
export interface XlsXf {
  readonly font: number;
  readonly format: number;
  readonly isStyle: boolean;
  readonly parent: number;
  readonly locked: boolean;
  readonly hidden: boolean;
  readonly alignment: Partial<Alignment> | undefined;
  readonly border: {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
    readonly diagonal: number;
    readonly leftColor: number;
    readonly rightColor: number;
    readonly topColor: number;
    readonly bottomColor: number;
    readonly diagonalColor: number;
    readonly diagonalDown: boolean;
    readonly diagonalUp: boolean;
  };
  readonly pattern: number;
  readonly foreground: number;
  readonly background: number;
  /** `f123Prefix` and, in BIFF8, `fSxButton`: XLSX's `quotePrefix` and `pivotButton`. */
  readonly xfFlags?: XfFlags;
  /** `fHasXFExt`: whether the XF's `XFExt` is to be applied to its fill and borders — see `applyExtensions`. */
  readonly hasExtension?: boolean;
}

/** A `Style` record: which XF a named style is, and its name. */
export interface XlsStyleRecord {
  readonly xf: number;
  readonly name: string;
  readonly builtinId?: number;
}

/** A `Font` record as the font table holds it, with its colour still an `Icv`. */
export interface XlsFont {
  readonly font: Partial<Font>;
  readonly color: number;
}

/** Decode a `Font` record ([MS-XLS] 2.4.122). BIFF5's has the same fields, its name a byte string. */
export function readXlsFont(cursor: BiffCursor, strings: BiffStrings): XlsFont {
  const height = cursor.u16();
  const flags = cursor.u16();
  const color = cursor.u16();
  const weight = cursor.u16();
  const script = cursor.u16();
  const underline = cursor.u8();
  const family = cursor.u8();
  const charset = cursor.u8();
  cursor.u8();
  const name = strings.counted(cursor, 1);
  const font: Partial<Font> = { name, size: height / 20 };
  // The `Font` record's `bls`, flag bits and `uls` are BIFF12's `BrtFont` fields, read through its tables.
  if (weight >= INFERRED_FONT_VALUES.weightBold) {
    font.bold = true;
  }
  for (const flag of ["italic", "strike", "outline", "shadow", "condense", "extend"] as const) {
    if ((flags & INFERRED_FONT_VALUES[flag]) !== 0) {
      font[flag] = true;
    }
  }
  const verticalName = nameOf(VERTICAL_ALIGN, script);
  if (verticalName === "superscript" || verticalName === "subscript") {
    font.vertAlign = verticalName;
  }
  const underlineName = nameOf(UNDERLINE, underline);
  if (underlineName !== undefined && underlineName !== "none") {
    // `true` for a single underline, as the XLSX and XLSB readers give it.
    font.underline = underlineName === "single" ? true : underlineName;
  }
  if (family !== 0) {
    font.family = family;
  }
  const readCharset = fontCharsetRead(charset, name);
  if (readCharset !== undefined) {
    font.charset = readCharset;
  }
  return { font, color };
}

/** Decode an `XF` record ([MS-XLS] 2.4.353). */
export function readXlsXf(cursor: BiffCursor): XlsXf {
  const font = cursor.u16();
  const format = cursor.u16();
  const flags = cursor.u16();
  const align = cursor.u8();
  const rotation = cursor.u8();
  const indentByte = cursor.u8();
  cursor.u8();
  const borders1 = cursor.u32();
  const borders2 = cursor.u32();
  const fill = cursor.u16();

  const alignment: Partial<Alignment> = {};
  const horizontal = HORIZONTAL_ALIGNMENT[align & 0x07];
  if (horizontal !== undefined) {
    alignment.horizontal = horizontal;
  }
  if ((align & 0x08) !== 0) {
    alignment.wrapText = true;
  }
  const vertical = VERTICAL_ALIGNMENT[(align >> 4) & 0x07];
  if (vertical !== undefined) {
    alignment.vertical = vertical;
  }
  if (rotation === 0xff) {
    alignment.textRotation = "vertical";
  } else if (rotation > 90 && rotation <= 180) {
    // 91–180 is a downward angle, which the model spells as a negative one.
    alignment.textRotation = 90 - rotation;
  } else if (rotation !== 0 && rotation <= 90) {
    alignment.textRotation = rotation;
  }
  if ((indentByte & 0x0f) !== 0) {
    alignment.indent = indentByte & 0x0f;
  }
  if ((indentByte & 0x10) !== 0) {
    alignment.shrinkToFit = true;
  }
  const readingOrder = READING_ORDER[(indentByte >> 6) & 0x03];
  if (readingOrder !== undefined) {
    alignment.readingOrder = readingOrder;
  }

  return {
    font,
    format,
    isStyle: (flags & 0x04) !== 0,
    parent: flags >> 4,
    locked: (flags & 0x01) !== 0,
    hidden: (flags & 0x02) !== 0,
    alignment: Object.keys(alignment).length === 0 ? undefined : alignment,
    border: {
      left: borders1 & 0x0f,
      right: (borders1 >>> 4) & 0x0f,
      top: (borders1 >>> 8) & 0x0f,
      bottom: (borders1 >>> 12) & 0x0f,
      leftColor: (borders1 >>> 16) & 0x7f,
      rightColor: (borders1 >>> 23) & 0x7f,
      diagonalDown: ((borders1 >>> 30) & 0x01) !== 0,
      diagonalUp: ((borders1 >>> 31) & 0x01) !== 0,
      topColor: borders2 & 0x7f,
      bottomColor: (borders2 >>> 7) & 0x7f,
      diagonalColor: (borders2 >>> 14) & 0x7f,
      diagonal: (borders2 >>> 21) & 0x0f
    },
    pattern: (borders2 >>> 26) & 0x3f,
    foreground: fill & 0x7f,
    background: (fill >>> 7) & 0x7f,
    ...xfFlagsField((flags & 0x08) !== 0, (fill & 0x4000) !== 0),
    ...(((borders2 >>> 25) & 1) !== 0 ? { hasExtension: true } : {})
  };
}

/**
 * An XF's `xfFlags`, spread into it: `f123Prefix` is bit 3 of the flags (Excel for Mac sets `0x0008` there for an
 * XLSX format with `quotePrefix`), `fSxButton` bit 14 of BIFF8's last word ([MS-XLS] 2.4.353).
 */
function xfFlagsField(quotePrefix: boolean, pivotButton: boolean): { xfFlags?: XfFlags } {
  return quotePrefix || pivotButton
    ? {
        xfFlags: {
          ...(quotePrefix ? { quotePrefix } : {}),
          ...(pivotButton ? { pivotButton } : {})
        }
      }
    : {};
}

/**
 * Decode an `XF` record as BIFF5 lays it out — sixteen bytes rather than BIFF8's twenty, with no indent, shrink, reading
 * order or diagonal border, three bits per border style, and an orientation where BIFF8 has a rotation.
 *
 * The layout is not in [MS-XLS], which documents BIFF8 only; it is the one xlrd (`formatting.py`, `handle_xf`) and
 * LibreOffice read, and every field below was checked against how Excel 16 shows the `.xls` it saved as Excel 5.0/95.
 */
export function readXlsXfBiff5(cursor: BiffCursor): XlsXf {
  const font = cursor.u16();
  const format = cursor.u16();
  const flags = cursor.u16();
  const align = cursor.u8();
  const orientation = cursor.u8() & 0x03;
  const fillAndBottom = cursor.u32();
  const edges = cursor.u32();

  const alignment: Partial<Alignment> = {};
  const horizontal = HORIZONTAL_ALIGNMENT[align & 0x07];
  if (horizontal !== undefined) {
    alignment.horizontal = horizontal;
  }
  if ((align & 0x08) !== 0) {
    alignment.wrapText = true;
  }
  const vertical = VERTICAL_ALIGNMENT[(align >> 4) & 0x07];
  if (vertical !== undefined) {
    alignment.vertical = vertical;
  }
  // 1 stacks the letters, 2 turns the text 90° counterclockwise, 3 90° clockwise.
  if (orientation === 1) {
    alignment.textRotation = "vertical";
  } else if (orientation === 2) {
    alignment.textRotation = 90;
  } else if (orientation === 3) {
    alignment.textRotation = -90;
  }

  return {
    font,
    format,
    isStyle: (flags & 0x04) !== 0,
    parent: flags >> 4,
    locked: (flags & 0x01) !== 0,
    hidden: (flags & 0x02) !== 0,
    alignment: Object.keys(alignment).length === 0 ? undefined : alignment,
    border: {
      bottom: (fillAndBottom >>> 22) & 0x07,
      bottomColor: biff5FormatColor((fillAndBottom >>> 25) & 0x7f),
      top: edges & 0x07,
      left: (edges >>> 3) & 0x07,
      right: (edges >>> 6) & 0x07,
      topColor: biff5FormatColor((edges >>> 9) & 0x7f),
      leftColor: biff5FormatColor((edges >>> 16) & 0x7f),
      rightColor: biff5FormatColor((edges >>> 23) & 0x7f),
      diagonal: 0,
      diagonalColor: 0,
      diagonalDown: false,
      diagonalUp: false
    },
    pattern: (fillAndBottom >>> 16) & 0x3f,
    foreground: biff5FormatColor(fillAndBottom & 0x7f),
    background: biff5FormatColor((fillAndBottom >>> 7) & 0x7f),
    ...xfFlagsField((flags & 0x08) !== 0, false)
  };
}

/**
 * A BIFF5 cell format's colour index as Excel reads it: 47 is shown as palette entry 22, whatever the `Palette`
 * record holds at 47. Measured in Excel 16 for Mac on a pattern's foreground, its background and each of the four
 * borders: a format of 47 shows entry 22's colour when entry 22 is changed and keeps it when entry 47 is changed,
 * while a font of colour 47 shows entry 47. Excel writes `E3E3E3` at entry 47 of the BIFF5 palettes it saves.
 */
function biff5FormatColor(icv: number): number {
  return icv === 47 ? 22 : icv;
}

/** Decode a `Style` record ([MS-XLS] 2.4.269). A user-defined style's name has an 8-bit count in BIFF5. */
export function readXlsStyle(cursor: BiffCursor, strings: BiffStrings): XlsStyleRecord {
  const field = cursor.u16();
  const xf = field & 0x0fff;
  if ((field & 0x8000) !== 0) {
    const builtinId = cursor.u8();
    const level = cursor.u8();
    const base = BUILT_IN_STYLE_NAMES[builtinId] ?? `Style ${builtinId}`;
    // `RowLevel_n` and `ColLevel_n` are numbered from one; the record counts from zero.
    const name = builtinId === 1 || builtinId === 2 ? `${base}${level + 1}` : base;
    return { xf, name, builtinId };
  }
  return { xf, name: strings.counted(cursor, strings.version === 8 ? 2 : 1) };
}

/** Decode a `Palette` record ([MS-XLS] 2.4.188): the colours for `Icv` 8 onwards, as `RRGGBB`. */
export function readXlsPalette(cursor: BiffCursor): string[] {
  const count = cursor.u16();
  const colors: string[] = [];
  for (let index = 0; index < count; index++) {
    const rgb = cursor.bytes(4);
    colors.push(
      [rgb[0], rgb[1], rgb[2]]
        .map(byte => byte.toString(16).padStart(2, "0").toUpperCase())
        .join("")
    );
  }
  return colors;
}

/** Everything {@link buildStyleTable} resolves. */
interface XlsStyleSources {
  readonly fonts: readonly XlsFont[];
  readonly formats: ReadonlyMap<number, string>;
  readonly xfs: readonly XlsXf[];
  readonly styles: readonly XlsStyleRecord[];
  /** The `Palette` record's colours, or `undefined` for the defaults. */
  readonly palette: readonly string[] | undefined;
  /** `XFExt` properties by XF index — Excel 2007+'s exact colours, applied over the palette's. */
  readonly xfExtensions?: ReadonlyMap<number, readonly XlsXfExtension[]>;
}

/** One `ExtProp` of an `XFExt` record ([MS-XLS] 2.5.108). */
export type XlsXfExtension =
  | {
      readonly kind:
        | "fillForeground"
        | "fillBackground"
        | "borderTop"
        | "borderBottom"
        | "borderLeft"
        | "borderRight"
        | "borderDiagonal"
        | "fontColor";
      readonly color: XlsFullColor;
    }
  | { readonly kind: "fontScheme"; readonly scheme: "none" | "major" | "minor" }
  | { readonly kind: "indent"; readonly indent: number }
  | { readonly kind: "gradient" };

const EXT_COLOR_KINDS: ReadonlyMap<number, XlsXfExtension["kind"]> = new Map([
  [0x04, "fillForeground"],
  [0x05, "fillBackground"],
  [0x07, "borderTop"],
  [0x08, "borderBottom"],
  [0x09, "borderLeft"],
  [0x0a, "borderRight"],
  [0x0b, "borderDiagonal"],
  [0x0d, "fontColor"]
]);

/**
 * A `FullColorExt` ([MS-XLS] 2.5.155) as stored: kept raw until the palette is known, since `Palette` follows the
 * `XFExt` records in the globals.
 */
interface XlsFullColor {
  readonly type: number;
  readonly tint: number;
  readonly value: Uint8Array;
}

function readFullColor(cursor: BiffCursor): XlsFullColor {
  const type = cursor.u16();
  const tint = cursor.i16() / 32767;
  const value = new Uint8Array(cursor.bytes(4));
  cursor.skip(8);
  return { type, tint, value };
}

/** A full colour as a model colour: automatic, a palette index, an RGB triple or a theme slot, with its tint. */
function resolveFullColor(
  { type, tint, value }: XlsFullColor,
  palette: readonly string[] | undefined
): Partial<Color> | undefined {
  // The tint as stored, a fraction of 32767 — the value Excel writes into an XLSX for it (13106 / 32767 is
  // `0.3999755851924192`), and what the colour it shows is worked from. Rounded to six places it named another tint.
  const withTint = (color: Partial<Color>): Partial<Color> =>
    tint === 0 ? color : { ...color, tint };
  switch (type) {
    case 1: {
      const color = paletteColor(value[0] | (value[1] << 8), palette);
      return color === undefined ? undefined : withTint(color);
    }
    case 2:
      return withTint({
        argb: `FF${[value[0], value[1], value[2]]
          .map(byte => byte.toString(16).padStart(2, "0").toUpperCase())
          .join("")}`
      });
    case 3:
      return withTint({ theme: value[0] | (value[1] << 8) });
    default:
      return undefined;
  }
}

/**
 * The properties of an `XFExt` record ([MS-XLS] 2.4.355), with the XF they extend. A property this reader does not
 * know is skipped by its own size.
 */
export function readXfExtension(cursor: BiffCursor): { xf: number; extensions: XlsXfExtension[] } {
  cursor.skip(12);
  cursor.u16();
  const xf = cursor.u16();
  cursor.u16();
  return { xf, extensions: readExtProps(cursor, cursor.u16()) };
}

/**
 * An `XFExtNoFRT` ([MS-XLS] 2.5.283) — the `XFExt` properties without the record header, as a conditional format's
 * `DXFN12` carries them after its `DXFN`: Excel 2007+'s exact colours for the rule's format.
 */
export function readXfExtNoFrt(cursor: BiffCursor): XlsXfExtension[] {
  cursor.skip(6);
  return readExtProps(cursor, cursor.u16());
}

/**
 * A differential format's colours with the `XFExtNoFRT` properties applied over the palette's — the counterpart of
 * what an `XFExt` does for a cell format. Only a part the format already has is recoloured, except the font colour,
 * which is a font of its own.
 */
export function applyDxfExtensions(
  style: Partial<Style> | undefined,
  extensions: readonly XlsXfExtension[],
  palette: readonly string[] | undefined
): Partial<Style> | undefined {
  const colors = extensions.filter(
    extension => extension.kind !== "fontScheme" && extension.kind !== "indent"
  );
  if (colors.length === 0) {
    return style;
  }
  const applied = applyExtensions(
    colors,
    {
      font: style?.font,
      fill: style?.fill,
      border: style?.border as Partial<Borders> | undefined,
      alignment: undefined
    },
    {},
    palette
  );
  const out: Partial<Style> = { ...style };
  if (applied.font !== undefined) {
    out.font = applied.font;
  }
  if (applied.fill !== undefined) {
    out.fill = applied.fill;
  }
  if (applied.border !== undefined) {
    out.border = applied.border as Style["border"];
  }
  return Object.keys(out).length === 0 ? undefined : out;
}

function readExtProps(cursor: BiffCursor, count: number): XlsXfExtension[] {
  const extensions: XlsXfExtension[] = [];
  for (let index = 0; index < count && cursor.remaining() >= 4; index++) {
    const type = cursor.u16();
    const size = cursor.u16();
    const body = Math.max(0, size - 4);
    const colorKind = EXT_COLOR_KINDS.get(type);
    if (colorKind !== undefined && body >= 16) {
      extensions.push({ kind: colorKind as never, color: readFullColor(cursor) });
      cursor.skip(body - 16);
    } else if (type === 0x0e && body >= 1) {
      const scheme = cursor.u8();
      extensions.push({
        kind: "fontScheme",
        scheme: scheme === 1 ? "major" : scheme === 2 ? "minor" : "none"
      });
      cursor.skip(body - 1);
    } else if (type === 0x0f && body >= 2) {
      extensions.push({ kind: "indent", indent: cursor.u16() });
      cursor.skip(body - 2);
    } else {
      if (type === 0x06) {
        extensions.push({ kind: "gradient" });
      }
      cursor.skip(Math.min(body, cursor.remaining()));
    }
  }
  return extensions;
}

/**
 * The `XFExt` properties Excel applies to an XF: its font colour and scheme always, the rest — fill and border colours
 * — only when the XF says it has an `XFExt` (`fHasXFExt`). Measured with Excel for Mac 16.115.3 on 120 cells of each:
 * with the bit clear, every font showed its `XFExt` colour and the fills and borders their palette entries.
 */
function extensionsShown(
  extensions: readonly XlsXfExtension[] | undefined,
  xf: XlsXf
): readonly XlsXfExtension[] | undefined {
  return xf.hasExtension === true || extensions === undefined
    ? extensions
    : extensions.filter(
        extension => extension.kind === "fontColor" || extension.kind === "fontScheme"
      );
}

/** `XFExt` properties applied over the facets an XF resolved to from the palette. */
function applyExtensions(
  extensions: readonly XlsXfExtension[] | undefined,
  facets: {
    font: Partial<Font> | undefined;
    fill: Fill | undefined;
    border: Partial<Borders> | undefined;
    alignment: Partial<Alignment> | undefined;
  },
  defaultFont: Partial<Font> | undefined,
  palette: readonly string[] | undefined
): typeof facets {
  if (extensions === undefined) {
    return facets;
  }
  let { font, fill, border, alignment } = facets;
  const recolor = <T extends object>(target: T, full: XlsFullColor): T => {
    const color = resolveFullColor(full, palette);
    const { color: _old, ...rest } = target as T & { color?: unknown };
    return (color === undefined ? rest : { ...rest, color }) as T;
  };
  const edges = {
    borderTop: "top",
    borderBottom: "bottom",
    borderLeft: "left",
    borderRight: "right",
    borderDiagonal: "diagonal"
  } as const;
  for (const extension of extensions) {
    switch (extension.kind) {
      case "fontColor":
        font = recolor({ ...(font ?? defaultFont) }, extension.color);
        break;
      case "fontScheme":
        font = { ...(font ?? defaultFont), scheme: extension.scheme };
        break;
      case "fillForeground":
      case "fillBackground":
        if (fill?.type === "pattern") {
          const key = extension.kind === "fillForeground" ? "fgColor" : "bgColor";
          const color = resolveFullColor(extension.color, palette);
          const { [key]: _old, ...rest } = fill;
          fill = (color === undefined ? rest : { ...rest, [key]: color }) as Fill;
        }
        break;
      case "indent":
        alignment = { ...alignment, indent: extension.indent };
        break;
      case "gradient":
        break;
      default: {
        const edge = edges[extension.kind];
        const current = border?.[edge];
        if (current !== undefined) {
          border = { ...border, [edge]: recolor({ ...current }, extension.color) };
        }
      }
    }
  }
  return { font, fill, border, alignment };
}

/**
 * An `Icv` as a model colour, or `undefined` for a system or automatic one.
 *
 * Indices 0–7 repeat the first eight palette entries; 8–63 are the palette ([MS-XLS] 2.5.161).
 */
export function paletteColor(
  icv: number,
  palette: readonly string[] | undefined
): Partial<Color> | undefined {
  const colors = palette ?? DEFAULT_PALETTE;
  const index = icv < 8 ? icv : icv - 8;
  if (icv >= 64) {
    return undefined;
  }
  const rgb = colors[index] ?? DEFAULT_PALETTE[index];
  return rgb === undefined ? undefined : { argb: `FF${rgb}` };
}

/** Resolve the decoded records into the table a sheet reader styles its cells from. */
export function buildStyleTable(sources: XlsStyleSources): StyleTable {
  const { palette } = sources;
  /** `ifnt` 4 does not exist: BIFF omits it, so an index past 3 is one past its record ([MS-XLS] 2.5.129). */
  const fontAt = (ifnt: number): Partial<Font> | undefined => {
    const record = sources.fonts[ifnt >= 4 ? ifnt - 1 : ifnt];
    if (record === undefined) {
      return undefined;
    }
    const color = record.color === 0x7fff ? undefined : paletteColor(record.color, palette);
    return color === undefined ? { ...record.font } : { ...record.font, color };
  };
  const formatAt = (id: number): string | undefined =>
    sources.formats.get(id) ?? builtinNumberFormat(id);
  // The workbook's default font is font 0 as the Normal style (XF 0) extends it: Excel 2007+ states its theme colour
  // and font scheme only in that XF's `XFExt`, leaving `Font` with the palette colour the theme colour resolves to.
  const baseFont = fontAt(0);
  const normalExtensions = sources.xfExtensions
    ?.get(0)
    ?.filter(extension => extension.kind === "fontColor" || extension.kind === "fontScheme");
  const defaultFont =
    baseFont === undefined || normalExtensions === undefined || normalExtensions.length === 0
      ? baseFont
      : applyExtensions(
          normalExtensions,
          { font: baseFont, fill: undefined, border: undefined, alignment: undefined },
          baseFont,
          palette
        ).font;

  const numberFormats: (string | undefined)[] = [];
  const numberFormatIds: (number | undefined)[] = [];
  const fonts: (Partial<Font> | undefined)[] = [];
  const fills: (Fill | undefined)[] = [];
  const borders: (Partial<Borders> | undefined)[] = [];
  const alignments: (Partial<Alignment> | undefined)[] = [];
  const protections: (Partial<Protection> | undefined)[] = [];
  const xfFlags: (XfFlags | undefined)[] = [];
  const danglingFormats: string[] = [];

  for (const [index, xf] of sources.xfs.entries()) {
    const format = formatAt(xf.format);
    if (format === undefined && xf.format >= 164) {
      danglingFormats.push(
        `XF ${index} names number format ${xf.format}, which the workbook does not define: read as General`
      );
    }
    numberFormats.push(format === "General" ? undefined : format);
    numberFormatIds.push(
      format === undefined && isBuiltInNumFmtId(xf.format) ? xf.format : undefined
    );
    const extended = applyExtensions(
      extensionsShown(sources.xfExtensions?.get(index), xf),
      {
        font: xf.font === 0 ? undefined : fontAt(xf.font),
        fill: fillOf(xf, palette),
        border: bordersOf(xf, palette),
        alignment: xf.alignment
      },
      defaultFont,
      palette
    );
    fonts.push(extended.font);
    fills.push(extended.fill);
    borders.push(extended.border);
    alignments.push(extended.alignment);
    protections.push(protectionOf(xf));
    xfFlags.push(xf.isStyle ? undefined : xf.xfFlags);
  }

  /** A style XF's format as what it sets beyond a cell with no format. */
  const styleXfFormat = (index: number): Partial<Style> | undefined => {
    const style: Partial<Style> = {};
    if (numberFormats[index] !== undefined) {
      style.numFmt = numberFormats[index];
    } else if (numberFormatIds[index] !== undefined) {
      assignNumFmtId(style, numberFormatIds[index]);
    }
    const facets = {
      font: fonts[index],
      fill: fills[index],
      border: borders[index],
      alignment: alignments[index],
      protection: protections[index]
    };
    for (const [facet, value] of Object.entries(facets)) {
      if (value !== undefined) {
        (style as Record<string, unknown>)[facet] = value;
      }
    }
    return Object.keys(style).length === 0 ? undefined : style;
  };

  // **Which named styles the workbook's own cells are based on.** Excel writes `Comma`, `Currency`, `Percent` and
  // their friends into every `.xls`, used or not — they are its boilerplate, not the author's styles — so a built-in
  // style is kept only when some cell format names it as its parent. A style the author defined is always kept.
  const usedParents = new Set(sources.xfs.filter(xf => !xf.isStyle).map(xf => xf.parent));
  const nameByXf = new Map<number, string>();
  const namedFormats = new Map<string, Partial<Style>>();
  const namedStyles: NamedStyleLike[] = [];
  for (const named of sources.styles) {
    if (named.builtinId === 0 || named.name === "Normal" || nameByXf.has(named.xf)) {
      continue;
    }
    if (named.builtinId !== undefined && !usedParents.has(named.xf)) {
      continue;
    }
    nameByXf.set(named.xf, named.name);
    namedFormats.set(excelNameKey(named.name), styleXfFormat(named.xf) ?? {});
    namedStyles.push({
      name: named.name,
      ...(named.builtinId === undefined ? {} : { builtinId: named.builtinId }),
      ...(numberFormats[named.xf] === undefined ? {} : { numFmt: numberFormats[named.xf] }),
      ...(numberFormatIds[named.xf] === undefined
        ? {}
        : { numberFormatId: numberFormatIds[named.xf] }),
      ...(fonts[named.xf] === undefined ? {} : { font: fonts[named.xf] }),
      ...(fills[named.xf] === undefined ? {} : { fill: fills[named.xf] }),
      ...(borders[named.xf] === undefined ? {} : { border: borders[named.xf] }),
      ...(alignments[named.xf] === undefined ? {} : { alignment: alignments[named.xf] }),
      ...(protections[named.xf] === undefined ? {} : { protection: protections[named.xf] })
    });
  }

  // Indexed by `ifnt`, as a rich string's runs name their fonts — which is why position 4 is a hole.
  const fontTable = Array.from(
    { length: sources.fonts.length + (sources.fonts.length >= 4 ? 1 : 0) },
    (_, ifnt) => (ifnt === 4 ? undefined : fontAt(ifnt))
  );
  return {
    numberFormats,
    numberFormatIds,
    normalFormat: styleXfFormat(0),
    styleNames: sources.xfs.map(xf => (xf.isStyle ? undefined : nameByXf.get(xf.parent))),
    namedFormats,
    dxfs: [],
    fonts,
    fills,
    borders,
    namedStyles,
    alignments,
    protections,
    xfFlags,
    unmodelledFontFlags: 0,
    dxfUnread: [],
    colorsUnread: [],
    danglingFormats,
    fontTable,
    ...(defaultFont === undefined ? {} : { defaultFont })
  };
}

function fillOf(xf: XlsXf, palette: readonly string[] | undefined): Fill | undefined {
  const pattern = fillPatternName(xf.pattern);
  if (pattern === undefined || pattern === "none") {
    return undefined;
  }
  const fill: Fill = { type: "pattern", pattern };
  const fgColor = paletteColor(xf.foreground, palette);
  const bgColor = paletteColor(xf.background, palette);
  if (fgColor !== undefined) {
    fill.fgColor = fgColor;
  }
  if (bgColor !== undefined) {
    fill.bgColor = bgColor;
  }
  return fill;
}

function bordersOf(
  xf: XlsXf,
  palette: readonly string[] | undefined
): Partial<Borders> | undefined {
  const edge = (dg: number, icv: number): Partial<Border> | undefined => {
    const style = borderStyleName(dg);
    if (style === undefined) {
      return undefined;
    }
    const color = paletteColor(icv, palette);
    return color === undefined ? { style } : { style, color };
  };
  const { border } = xf;
  const top = edge(border.top, border.topColor);
  const left = edge(border.left, border.leftColor);
  const bottom = edge(border.bottom, border.bottomColor);
  const right = edge(border.right, border.rightColor);
  const diagonalEdge = edge(border.diagonal, border.diagonalColor);
  const diagonal =
    diagonalEdge === undefined && !border.diagonalDown && !border.diagonalUp
      ? undefined
      : {
          ...(diagonalEdge ?? {}),
          ...(border.diagonalDown ? { down: true } : {}),
          ...(border.diagonalUp ? { up: true } : {})
        };
  const borders: Partial<Borders> = {
    ...(top === undefined ? {} : { top }),
    ...(left === undefined ? {} : { left }),
    ...(bottom === undefined ? {} : { bottom }),
    ...(right === undefined ? {} : { right }),
    ...(diagonal === undefined ? {} : { diagonal })
  };
  return Object.keys(borders).length === 0 ? undefined : borders;
}

function protectionOf(xf: XlsXf): Partial<Protection> | undefined {
  // Locked and not hidden is the default, so only a departure from it is reported.
  const protection: Partial<Protection> = {};
  if (!xf.locked) {
    protection.locked = false;
  }
  if (xf.hidden) {
    protection.hidden = true;
  }
  return Object.keys(protection).length === 0 ? undefined : protection;
}
