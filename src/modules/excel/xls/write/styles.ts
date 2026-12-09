/**
 * The workbook's formatting records: `Font`, `Format`, `XF`, `Style` and `Palette` ([MS-XLS] 2.4.122, 2.4.126, 2.4.353,
 * 2.4.269, 2.4.188).
 *
 * The *interning* is not done here. `CellFormatTable` — the XLSB writer's — already reduces every cell, row and
 * column format to a deduplicated table of number format, font, fill, border, alignment and protection, with the
 * inheritance from the Normal style and from named styles worked out; BIFF8's `XF` holds exactly those facets, so
 * this module only lays the table out as BIFF8 records. A second interner would be a second place for the
 * inheritance rules to be wrong.
 *
 * ## Layout
 *
 * Excel requires sixteen `XF`s before any cell's: style XFs 0–14 (Normal, then the outline styles RowLevel/ColLevel
 * that Excel writes as placeholders) and the default cell XF 15. After them come one style XF per named style, then
 * the cell XFs for the table's entries 1…n — entry 0, the default cell format, *is* XF 15.
 *
 * Font index 4 does not exist in BIFF8: the fifth `Font` record is index 5. {@link fontIndexOf} applies that.
 */
import type { Alignment, Borders, Color, Fill, Font, Protection } from "@excel/types";
import { FONT_AUTOMATIC, SYSTEM_BACKGROUND, SYSTEM_FOREGROUND } from "@excel/xls/biff/palette";
import { BiffId } from "@excel/xls/biff/record-ids";
import {
  shortXlUnicodeString,
  xlUnicodeString,
  type BiffStreamBuilder
} from "@excel/xls/biff/writer";
import { DEFAULT_CELL_XF } from "@excel/xls/biff/xf";
import type { Palette } from "@excel/xls/write/palette";
import {
  horizontalAlignmentValue,
  readingOrderValue,
  verticalAlignmentValue
} from "@excel/xlsb/alignment";
import { borderStyleValue } from "@excel/xlsb/border";
import { fillPatternValue } from "@excel/xlsb/fill";
import { DEFAULT_FONT, FONT_FLAGS, fontCharsetWritten, underlineValue } from "@excel/xlsb/font";
import { type CellFormatTable, type InternedFormat, type NamedStyleLike } from "@excel/xlsb/styles";
import type { XfFlags } from "@excel/xlsb/write/types";
import { builtinNumberFormatId } from "@excel/xlsx/defaultnumformats";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { storedTint } from "@utils/theme-colors";

/** The most `XF` records BIFF8 allows ([MS-XLS] 2.4.353: `ixfe` is 12 bits wide in a cell's parent field). */
const MAX_XF_COUNT = 4050;

/** The most `Font` records Excel 97–2003 keeps in a workbook; a format naming a later one takes the default font. */
const MAX_FONT_COUNT = 512;

/** The first custom number-format id. */
const FIRST_CUSTOM_FORMAT = 164;

/** The style XFs Excel writes before the default cell XF: Normal, then fourteen hidden outline-style placeholders. */
const BUILT_IN_STYLE_XFS = 15;

/** What the formatting records resolved to, for the records that reference them. */
export interface WrittenStyles {
  /** A `CellFormatTable` index → its `ixfe`. */
  readonly xfIndexOf: (entry: number) => number;
  /** A `CellFormatTable` font index → its `ifnt` (rich-text runs name fonts by it). */
  readonly fontIndexOf: (font: number) => number;
  /** The palette, for colours named outside an `XF` (a tab colour). */
  readonly palette: Palette;
  /** What did not fit. */
  readonly losses: readonly string[];
}

/** The formatting records, ready to append, and how to reference them. */
export interface StyleRecords extends WrittenStyles {
  /** Append `Font`, `Format`, `XF`, `Style` and `Palette` in the globals' order. */
  readonly write: (stream: BiffStreamBuilder) => void;
}

/**
 * Lay out the formatting records for a filled-in table.
 *
 * Every colour is declared to the palette first and only then indexed, so a colour the default palette already
 * holds keeps its slot and the slots left over are known before any is overridden.
 */
export function buildStyleRecords(options: {
  readonly table: CellFormatTable;
  readonly defaultFont?: Partial<Font>;
  readonly namedStyles: readonly NamedStyleLike[];
  readonly normal?: InternedFormat;
  readonly palette: Palette;
  /** Colours named outside the table — tab colours — that must be in the palette too. */
  readonly extraColors?: readonly string[];
}): StyleRecords {
  const { table, palette } = options;
  const losses: string[] = [];
  const baseFont: Partial<Font> = { ...DEFAULT_FONT, ...options.defaultFont };
  const fonts = table.fontEntries.map((font, index) =>
    index === 0 ? baseFont : withDefaults(font ?? {}, baseFont)
  );
  const namedFacets = options.namedStyles.map(named => facetsOfNamed(named));

  // Colours first: declare, then index.
  const colorsOf = (format: InternedFormat | undefined): string[] => {
    const found: string[] = [];
    const add = (rgb: string | undefined): void => {
      if (rgb !== undefined) {
        found.push(rgb);
      }
    };
    const fill = format?.fill;
    if (fill?.type === "pattern") {
      add(palette.resolve(fill.fgColor));
      add(palette.resolve(fill.bgColor));
    }
    for (const side of ["left", "right", "top", "bottom", "diagonal"] as const) {
      add(palette.resolve(format?.border?.[side]?.color));
    }
    return found;
  };
  // The colours outside an `XF` first — conditional formats and tab colours. A cell format states its exact colour in
  // its `XFExt` and a conditional format in its `CFEx`, but an application without those reads only the palette, and
  // there a conditional format's colour is the whole of what it shows: so when the 56 slots run out, it is the cell
  // colours that are approximated.
  const allColors = [
    ...(options.extraColors ?? []),
    ...fonts.map(font => palette.resolve(font.color)),
    ...table.entries.flatMap(colorsOf),
    ...namedFacets.flatMap(colorsOf),
    ...colorsOf(options.normal)
  ].filter((rgb): rgb is string => rgb !== undefined);
  for (const rgb of allColors) {
    palette.declare(rgb);
  }
  // Every slot is assigned now, before the `Palette` record is written; a colour indexed later would land in the
  // palette after the record that defines it.
  for (const rgb of allColors) {
    palette.index(rgb);
  }
  const icv = (
    color: Partial<{ argb: string; theme: number }> | undefined,
    automatic: number
  ): number => {
    const rgb = palette.resolve(color);
    return rgb === undefined ? automatic : palette.index(rgb);
  };

  // Fonts. BIFF8 has no index 4, so the fifth record is 5.
  // A font's colour as the model states it: one that states none is automatic, as Excel writes it, rather than the
  // default font's colour resolved to a palette entry.
  const fontRecords = fonts.map((font, index) =>
    encodeFont(
      font,
      icv(index === 0 ? font.color : table.fontEntries[index]?.color, FONT_AUTOMATIC)
    )
  );
  // Excel writes at least four fonts before the gap at index 4; a short table is padded with the default.
  while (fontRecords.length < 4) {
    fontRecords.push(fontRecords[0]!);
  }
  if (fontRecords.length > MAX_FONT_COUNT) {
    losses.push(
      `fonts: ${fontRecords.length} distinct fonts, more than the ${MAX_FONT_COUNT} an .xls file holds; the rest use the default font`
    );
    fontRecords.length = MAX_FONT_COUNT;
  }
  const fontIndexOf = (index: number): number =>
    index >= MAX_FONT_COUNT ? 0 : index < 4 ? index : index + 1;

  // Number formats.
  const customFormats = new Map<string, number>();
  const formatIdOf = (facets: InternedFormat | undefined): number => {
    if (facets?.numberFormat === undefined) {
      return facets?.numberFormatId ?? 0;
    }
    const code = facets.numberFormat;
    const builtIn = code === "General" ? 0 : builtinNumberFormatId(code);
    if (builtIn !== undefined) {
      return builtIn;
    }
    let id = customFormats.get(code);
    if (id === undefined) {
      id = FIRST_CUSTOM_FORMAT + customFormats.size;
      customFormats.set(code, id);
    }
    return id;
  };

  // Each XF's `XFExt`, by position: the colours as the model states them (theme slots, tints, exact RGB) and the font
  // scheme, which the palette-indexed `XF` and `Font` cannot carry.
  const xfExtensions: (Uint8Array | undefined)[] = [];
  const xf = (facets: InternedFormat | undefined, style: boolean, parent: number): Uint8Array => {
    // The font as the model states it — font 0 is the workbook's default — not merged with the default font: a
    // colour or scheme the model leaves out is not stated, as Excel states none for such a font.
    const fontIndex = table.fontIndex(facets?.font);
    const extension = encodeXfExtensions(
      fontIndex === 0 ? baseFont : (table.fontEntries[fontIndex] ?? {}),
      facets
    );
    xfExtensions.push(extension);
    return encodeXf({
      hasExtension: extension !== undefined,
      font: fontIndexOf(table.fontIndex(facets?.font)),
      format: formatIdOf(facets),
      style,
      parent,
      alignment: facets?.alignment,
      protection: facets?.protection,
      border: facets?.border,
      fill: facets?.fill,
      xfFlags: facets?.xfFlags,
      icv
    });
  };

  // Style XFs 0–14, the default cell XF 15, then the named styles, then the cells.
  const xfRecords: Uint8Array[] = [xf(options.normal, true, 0xfff)];
  for (let index = 1; index < BUILT_IN_STYLE_XFS; index++) {
    xfRecords.push(outlineStyleXf());
    xfExtensions.push(undefined);
  }
  xfRecords.push(xf(table.entries[0], false, 0));
  const namedXfStart = xfRecords.length;
  namedFacets.forEach(facets => xfRecords.push(xf(facets, true, 0xfff)));
  const parentOf = (entry: InternedFormat): number =>
    entry.parent === undefined || entry.parent === 0 ? 0 : namedXfStart + entry.parent - 1;
  const cellXfStart = xfRecords.length;
  table.entries.slice(1).forEach(entry => xfRecords.push(xf(entry, false, parentOf(entry))));
  if (xfRecords.length > MAX_XF_COUNT) {
    losses.push(
      `cell formats: ${xfRecords.length} XF records, more than the ${MAX_XF_COUNT} an .xls file holds`
    );
  }
  const xfIndexOf = (entry: number): number => {
    const index = entry === 0 ? DEFAULT_CELL_XF : cellXfStart + entry - 1;
    return index < MAX_XF_COUNT ? index : DEFAULT_CELL_XF;
  };
  if (palette.approximated > 0) {
    losses.push(
      `colors: ${palette.approximated} color(s) approximated, more distinct colors than the 56-entry .xls palette holds`
    );
  }

  const write = (stream: BiffStreamBuilder): void => {
    for (const record of fontRecords) {
      stream.append(BiffId.Font, record);
    }
    for (const [code, id] of customFormats) {
      stream.append(
        BiffId.Format,
        concatUint8Arrays([
          new BinaryWriter().writeUint16(id).toUint8Array(),
          xlUnicodeString(code)
        ])
      );
    }
    const written = xfRecords.slice(0, MAX_XF_COUNT);
    written.forEach(record => stream.append(BiffId.XF, record));
    // `XFCRC` then the `XFExt`s ([MS-XLS] 2.1.7.20.1). Excel applies an `XFExt` only when the checksum matches the
    // `XF` records it follows, so a later tool that edits the `XF`s cannot leave stale colours behind.
    if (xfExtensions.some(extension => extension !== undefined)) {
      stream.append(
        BiffId.XFCRC,
        new BinaryWriter()
          .writeUint16(BiffId.XFCRC)
          .writeUint16(0)
          .writeZeros(8)
          .writeUint16(0)
          .writeUint16(written.length)
          .writeUint32(xfChecksum(written))
          .toUint8Array()
      );
      xfExtensions.slice(0, written.length).forEach((properties, ixfe) => {
        if (properties !== undefined) {
          stream.append(
            BiffId.XFExt,
            concatUint8Arrays([
              new BinaryWriter()
                .writeUint16(BiffId.XFExt)
                .writeUint16(0)
                .writeZeros(8)
                .writeUint16(0)
                .writeUint16(ixfe)
                .writeUint16(0)
                .toUint8Array(),
              properties
            ])
          );
        }
      });
    }
    // Normal is the one built-in style every workbook declares: XF 0, built-in style 0, no outline level.
    stream.append(BiffId.Style, Uint8Array.of(0x00, 0x80, 0x00, 0xff));
    options.namedStyles.forEach((named, index) => {
      const ixf = namedXfStart + index;
      if (ixf >= MAX_XF_COUNT || named.builtinId === 0) {
        return;
      }
      if (named.builtinId !== undefined) {
        // A built-in style (Comma, Currency, Heading 1, …) is named by its number, not its text.
        stream.append(
          BiffId.Style,
          new BinaryWriter()
            .writeUint16((ixf & 0x0fff) | 0x8000)
            .writeUint8(named.builtinId)
            .writeUint8(named.outlineLevel ?? 0xff)
            .toUint8Array()
        );
        return;
      }
      stream.append(
        BiffId.Style,
        concatUint8Arrays([
          new BinaryWriter().writeUint16(ixf & 0x0fff).toUint8Array(),
          xlUnicodeString(named.name.slice(0, 255))
        ])
      );
    });
    if (palette.isCustom) {
      const payload = new BinaryWriter().writeUint16(palette.colors.length);
      for (const rgb of palette.colors) {
        const value = Number.parseInt(rgb, 16);
        payload
          .writeUint8((value >>> 16) & 0xff)
          .writeUint8((value >>> 8) & 0xff)
          .writeUint8(value & 0xff)
          .writeUint8(0);
      }
      stream.append(BiffId.Palette, payload.toUint8Array());
    }
  };

  return { write, xfIndexOf, fontIndexOf, palette, losses };
}

/** A named style's facets in the table's shape. */
function facetsOfNamed(named: NamedStyleLike): InternedFormat {
  return {
    ...(named.numFmt === undefined ? {} : { numberFormat: named.numFmt }),
    ...(named.numberFormatId === undefined ? {} : { numberFormatId: named.numberFormatId }),
    ...(named.font === undefined ? {} : { font: named.font }),
    ...(named.fill === undefined ? {} : { fill: named.fill }),
    ...(named.border === undefined ? {} : { border: named.border }),
    ...(named.alignment === undefined ? {} : { alignment: named.alignment }),
    ...(named.protection === undefined ? {} : { protection: named.protection })
  };
}

/** A `Font` record. Names longer than 255 characters cannot be stored and are cut to the first 255. */
function encodeFont(font: Partial<Font>, color: number): Uint8Array {
  let grbit = 0;
  // `Font.grbit` is `BrtFont`'s flag word, bit for bit.
  for (const [flag, bit] of Object.entries(FONT_FLAGS) as [keyof typeof FONT_FLAGS, number][]) {
    if (font[flag] === true) {
      grbit |= bit;
    }
  }
  const script = font.vertAlign === "superscript" ? 1 : font.vertAlign === "subscript" ? 2 : 0;
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(Math.round((font.size ?? 11) * 20))
      .writeUint16(grbit)
      .writeUint16(color)
      .writeUint16(font.bold === true ? 700 : 400)
      .writeUint16(script)
      .writeUint8(underlineValue(font.underline))
      .writeUint8(font.family ?? 0)
      // A font stating no charset gets the one its typeface implies, as the XLSX writer gives it and as Excel writes
      // it: 134 for 宋体.
      .writeUint8(fontCharsetWritten(font))
      .writeUint8(0)
      .toUint8Array(),
    shortXlUnicodeString((font.name ?? "Calibri").slice(0, 255))
  ]);
}

/** Style XFs 1–14 as Excel writes them: based on Normal's font, every attribute group marked "not used". */
function outlineStyleXf(): Uint8Array {
  return Uint8Array.of(
    0x01,
    0x00,
    0x00,
    0x00,
    0xf5,
    0xff,
    0x20,
    0x00,
    0x00,
    0xf4,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0xc0,
    0x20
  );
}

/** An `XF` record — twenty bytes. */
function encodeXf(options: {
  /** Whether an `XFExt` follows for this XF — `fHasXFExt`, without which Excel shows the palette's colour. */
  readonly hasExtension?: boolean;
  readonly font: number;
  readonly format: number;
  readonly style: boolean;
  readonly parent: number;
  readonly alignment?: Partial<Alignment>;
  readonly protection?: Partial<Protection>;
  readonly border?: Partial<Borders>;
  readonly fill?: Fill;
  readonly xfFlags?: XfFlags | undefined;
  readonly icv: (
    color: Partial<{ argb: string; theme: number }> | undefined,
    automatic: number
  ) => number;
}): Uint8Array {
  const { alignment, protection, border, fill, icv } = options;
  // fLocked defaults on, as in Excel: a cell is locked unless its format unlocks it.
  let flags = protection?.locked === false ? 0 : 0x0001;
  if (protection?.hidden === true) {
    flags |= 0x0002;
  }
  if (options.style) {
    flags |= 0x0004;
  }
  // `f123Prefix`: XLSX's `quotePrefix`, which Excel for Mac writes as this bit.
  if (options.xfFlags?.quotePrefix === true) {
    flags |= 0x0008;
  }
  flags |= (options.parent & 0x0fff) << 4;

  const horizontal = horizontalAlignmentValue(alignment?.horizontal);
  const vertical = verticalAlignmentValue(alignment?.vertical);
  const alignByte =
    (horizontal & 0x07) |
    (alignment?.wrapText === true ? 0x08 : 0) |
    ((vertical & 0x07) << 4) |
    (alignment?.justifyLastLine === true ? 0x80 : 0);
  const rotation = rotationOf(alignment?.textRotation);
  const readingOrder = readingOrderValue(alignment?.readingOrder);
  const indentByte =
    (Math.max(0, Math.min(15, Math.round(alignment?.indent ?? 0))) & 0x0f) |
    (alignment?.shrinkToFit === true ? 0x10 : 0) |
    (readingOrder << 6);
  // The "this group is set here" bits. A cell XF states every group, so it never depends on a parent's; a style XF
  // states them all as well, which is what Normal's XF says.
  const usedByte = options.style ? 0x00 : 0xfc;

  const side = (which: "left" | "right" | "top" | "bottom"): { style: number; color: number } => {
    const edge = border?.[which];
    const style = borderStyleValue(edge?.style);
    return { style, color: style === 0 ? 0 : icv(edge?.color, SYSTEM_FOREGROUND) };
  };
  const left = side("left");
  const right = side("right");
  const top = side("top");
  const bottom = side("bottom");
  const diagonalEdge = border?.diagonal;
  const diagonalStyle = borderStyleValue(diagonalEdge?.style);
  const diagonalDirection =
    diagonalStyle === 0
      ? 0
      : (diagonalEdge?.down === true ? 1 : 0) | (diagonalEdge?.up === true ? 2 : 0);
  const diagonalColor = diagonalStyle === 0 ? 0 : icv(diagonalEdge?.color, SYSTEM_FOREGROUND);

  let pattern = 0;
  let foreground = SYSTEM_FOREGROUND;
  let background = SYSTEM_BACKGROUND;
  if (fill?.type === "pattern" && fill.pattern !== undefined && fill.pattern !== "none") {
    pattern = fillPatternValue(fill.pattern) ?? 1;
    foreground = icv(fill.fgColor, SYSTEM_FOREGROUND);
    background = pattern === 1 ? SYSTEM_BACKGROUND : icv(fill.bgColor, SYSTEM_BACKGROUND);
  }

  return (
    new BinaryWriter()
      .writeUint16(options.font)
      .writeUint16(options.format)
      .writeUint16(flags)
      .writeUint8(alignByte)
      .writeUint8(rotation)
      .writeUint8(indentByte)
      .writeUint8(usedByte)
      .writeUint16(left.style | (right.style << 4) | (top.style << 8) | (bottom.style << 12))
      .writeUint16((left.color & 0x7f) | ((right.color & 0x7f) << 7) | (diagonalDirection << 14))
      .writeUint32(
        ((top.color & 0x7f) |
          ((bottom.color & 0x7f) << 7) |
          ((diagonalColor & 0x7f) << 14) |
          ((diagonalStyle & 0x0f) << 21) |
          // `fHasXFExt` ([MS-XLS] 2.4.353): Excel sets it on every XF it writes an `XFExt` for, and honours the
          // `XFExt` by it — with the bit clear it showed the palette's entry, the nearest colour once the 56 ran out.
          (options.hasExtension === true ? 1 << 25 : 0) |
          ((pattern & 0x3f) << 26)) >>>
          0
      )
      // `fSxButton`, bit 14: XLSX's `pivotButton`.
      .writeUint16(
        (foreground & 0x7f) |
          ((background & 0x7f) << 7) |
          (options.xfFlags?.pivotButton === true ? 0x4000 : 0)
      )
      .toUint8Array()
  );
}

/** `trot`: 0–90 counter-clockwise, 91–180 clockwise (90 + degrees), 255 stacked. */
function rotationOf(rotation: Alignment["textRotation"] | undefined): number {
  if (rotation === "vertical") {
    return 255;
  }
  if (typeof rotation !== "number" || !Number.isFinite(rotation)) {
    return 0;
  }
  if (rotation === 255) {
    return 255;
  }
  if (rotation < 0) {
    return Math.min(180, 90 - Math.round(rotation));
  }
  return Math.min(180, Math.round(rotation));
}

/** `XFCRC.crc` ([MS-XLS] 2.4.354): an MSB-first CRC with polynomial 0xAF over the `XF` records' data. */
function xfChecksum(records: readonly Uint8Array[]): number {
  const cache: number[] = [];
  for (let index = 0; index < 256; index++) {
    let value = index << 24;
    for (let bit = 0; bit < 8; bit++) {
      value = (value & 0x80000000) !== 0 ? (value << 1) ^ 0xaf : value << 1;
    }
    cache.push(value >>> 0);
  }
  let crc = 0;
  for (const record of records) {
    for (const byte of record) {
      crc = ((crc << 8) ^ cache[((crc >>> 24) ^ byte) & 0xff]!) >>> 0;
    }
  }
  return crc;
}

/** A `FullColorExt` ([MS-XLS] 2.5.155) for a model colour stated as a theme slot or an RGB, else `undefined`. */
function fullColor(
  color: Partial<{ argb: string; theme: number; tint: number }> | undefined
): Uint8Array | undefined {
  if (color === undefined) {
    return undefined;
  }
  // Truncated, as Excel stores a tint: the colour it shows is the one that stored tint gives.
  const tint = storedTint(color.tint ?? 0);
  const writer = new BinaryWriter();
  if (typeof color.theme === "number") {
    writer
      .writeUint16(3)
      .writeUint16(tint & 0xffff)
      .writeUint32(color.theme);
  } else if (typeof color.argb === "string" && /^[0-9A-Fa-f]{8}$/.test(color.argb)) {
    const value = Number.parseInt(color.argb.slice(2), 16);
    writer
      .writeUint16(2)
      .writeUint16(tint & 0xffff)
      .writeUint8((value >>> 16) & 0xff)
      .writeUint8((value >>> 8) & 0xff)
      .writeUint8(value & 0xff)
      .writeUint8(0xff);
  } else {
    return undefined;
  }
  return writer.writeZeros(8).toUint8Array();
}

/** An XF's `ExtProp`s, with their count in front, or `undefined` when it has none to state. */
function encodeXfExtensions(
  font: Partial<Font>,
  facets: InternedFormat | undefined
): Uint8Array | undefined {
  const fill = facets?.fill;
  const border = facets?.border;
  // The font scheme is deliberately not stated: it names the theme's fonts, and Excel resolves a stated `minor` against
  // a theme rather than keeping the font the record names — with no theme in the file, against its own current default
  // (Aptos Narrow, Excel 16 for Mac). Left out, the font is the one the record names whatever theme Excel reads.
  return encodeColorExtProps([
    [0x04, fill?.type === "pattern" ? fill.fgColor : undefined],
    [0x05, fill?.type === "pattern" ? fill.bgColor : undefined],
    [0x07, border?.top?.color],
    [0x08, border?.bottom?.color],
    [0x09, border?.left?.color],
    [0x0a, border?.right?.color],
    [0x0b, border?.diagonal?.color],
    [0x0d, font.color]
  ]);
}

/**
 * Colour `ExtProp`s ([MS-XLS] 2.5.108) — each a property type and the colour as a `FullColorExt` — with their count in
 * front, or `undefined` when none of the colours is a theme slot or an RGB the palette index cannot carry exactly.
 * What an `XFExt` and a conditional format's `XFExtNoFRT` hold.
 */
export function encodeColorExtProps(
  entries: readonly (readonly [number, Partial<Color> | undefined])[]
): Uint8Array | undefined {
  const properties: Uint8Array[] = [];
  for (const [type, color] of entries) {
    const body = fullColor(color);
    if (body !== undefined) {
      properties.push(
        concatUint8Arrays([
          new BinaryWriter()
            .writeUint16(type)
            .writeUint16(body.length + 4)
            .toUint8Array(),
          body
        ])
      );
    }
  }
  if (properties.length === 0) {
    return undefined;
  }
  return concatUint8Arrays([
    new BinaryWriter().writeUint16(properties.length).toUint8Array(),
    ...properties
  ]);
}

/**
 * A font with what it leaves out taken from the default font, as Excel completes a run's or a cell's font. The family
 * belongs to the default typeface, so a font naming another one does not take it: Excel writes `宋体` with no family,
 * not the default's Swiss family.
 */
function withDefaults(font: Partial<Font>, base: Partial<Font>): Partial<Font> {
  if (font.name === undefined || font.name === base.name) {
    return { ...base, ...font };
  }
  // The family, scheme and charset describe the default's typeface, not this one: a charset inherited from a default
  // `Calibri` stated `1` for an `Arial Unicode MS` that never declared one.
  const { family: _family, scheme: _scheme, charset: _charset, ...rest } = base;
  return { ...rest, ...font };
}
