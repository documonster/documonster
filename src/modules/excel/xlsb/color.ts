import type { Color } from "@excel/types";
/**
 * `BrtColor` — the eight-byte colour structure BIFF12 uses everywhere a colour appears.
 *
 * This is the one structure shared by fonts, fills, borders and differential formats, so it is
 * worth establishing once rather than four times. Its layout was read out of nine
 * Excel-authored workbooks, and what makes the reading trustworthy is that all four colour
 * *kinds* appear in that corpus and each one is internally consistent — the RGB bytes agree with
 * what the index means:
 *
 * | Bytes                     | Reading                        | Why it is not a coincidence          |
 * | ------------------------- | ------------------------------ | ------------------------------------ |
 * | `01 40 00 00 00 00 00 00` | automatic, index 64            | 64 is the automatic-colour index     |
 * | `03 08 00 00 00 00 00 ff` | indexed 8, opaque black        | palette slot 8 *is* black            |
 * | `05 ff 00 00 ff ff ff ff` | RGB, opaque white              | RGB kind carries real bytes          |
 * | `07 01 00 00 00 00 00 ff` | theme slot 1, opaque black     | theme slot 1 is the dark text colour |
 *
 * Had the field division been wrong, those four would not have agreed with each other.
 *
 * **The byte order is `R G B A`, not `A R G B`.** The model spells a colour `argb` and the file
 * spells it the other way round, which is a difference that produces a plausible-looking wrong
 * colour rather than an error.
 */
import { opaqueArgb } from "@excel/utils/argb";
import type { ColorResolver } from "@excel/utils/workbook-colors";
import { INFERRED_VALUES } from "@excel/xlsb/spec/records";
import type { BinaryReader } from "@utils/binary";
import { BinaryWriter } from "@utils/binary";
import { storedTint } from "@utils/theme-colors";

/** How the remaining fields of a `BrtColor` are to be read. */
export const COLOR_KIND = {
  /** The consumer's default text or background colour. `index` says which. */
  automatic: 0,
  /** A slot in the legacy 56-entry palette. */
  indexed: 1,
  /** The `bRed`/`bGreen`/`bBlue`/`bAlpha` bytes carry the colour. */
  rgb: 2,
  /** A slot in the document theme, which the `theme1.xml` part resolves. */
  theme: 3
} as const;

/**
 * The `fValidRGB` bit — "the four colour bytes are the colour `index` names" ([MS-XLSB] 2.4.337).
 *
 * Excel sets it on every colour it writes and caches the colour alongside: a theme slot with its tint applied
 * (`07 09 32 33 8e d9 73 ff` for accent6 lighter 40 % in the 2023 Office theme), a palette entry from the workbook's own
 * palette (`03 2c 00 00 00 b0 50 ff` for an entry 44 the workbook replaced), black for system colour 64 and white for
 * 65. So {@link encodeColor} resolves a theme or palette colour against the workbook (`workbookColorResolver`) and
 * writes what it shows. A colour that has no colour of its own (a theme index past the scheme, a system colour past 65)
 * is written with the bit clear, which the specification defines as "ignore the four bytes" — setting it there would
 * state a colour that is not the one `index` names.
 *
 * The cell order of the theme slots is not the specification's: its table puts `dk1` at 0, while Excel's own bytes
 * carry theme 1 with black and theme 9 with accent6, `lt1` first — the order a cell's `theme` index has in
 * SpreadsheetML, which the resolver uses.
 */
export const VALID_RGB = 0x01;

/** Bytes in a `BrtColor`. */
export const COLOR_SIZE = 8;

/**
 * The index Excel uses for the automatic foreground colour.
 *
 * Established from the corpus: every font with colour kind `automatic` carries exactly this.
 */
export const AUTOMATIC_INDEX = 64;

/**
 * `nTintAndShade` is a signed fraction of this, so a tint of `-1`…`1` spans the `int16` range — established from
 * Excel's own files (see `INFERRED_VALUES.colorTintScale`). Excel *truncates* a tint to it, which is what
 * {@link encodeColor} writes (`storedTint`).
 */
const TINT_SCALE = INFERRED_VALUES.colorTintScale;

/**
 * Values this module writes that the reference corpus does not contain.
 *
 * Every layout here was established from real bytes. A handful of *values* were not, because no
 * workbook in the corpus exercises them, and they are collected here so the gap is one list a
 * future reader can check against a new sample rather than a belief spread through the file.
 */

/** Read a `BrtColor` at the reader's position. */
export function readColor(reader: BinaryReader): Partial<Color> {
  const flags = reader.readUint8();
  const index = reader.readUint8();
  const tint = reader.readInt16();
  const red = reader.readUint8();
  const green = reader.readUint8();
  const blue = reader.readUint8();
  const alpha = reader.readUint8();

  const color: Partial<Color> = {};
  if (tint !== 0) {
    color.tint = tint / TINT_SCALE;
  }

  switch ((flags >> 1) & 0x7f) {
    case COLOR_KIND.indexed:
      color.indexed = index;
      break;
    case COLOR_KIND.theme:
      color.theme = index;
      break;
    case COLOR_KIND.rgb:
      color.argb = hex(alpha) + hex(red) + hex(green) + hex(blue);
      break;
    default:
      // Automatic. The index selects which default, and carries no colour of its own, so
      // there is nothing to report: an automatic colour is the absence of a choice.
      break;
  }
  return color;
}

/**
 * Encode a colour, or the automatic colour when there is nothing to say.
 *
 * A model colour can name a theme slot, a palette index and an ARGB string at once. Only one
 * fits in a `BrtColor`, so they are tried in the order Excel itself prefers: an explicit RGB
 * beats a theme reference, which beats a legacy palette index.
 */
export function encodeColor(
  color: Partial<Color> | undefined,
  resolveColor: ColorResolver
): Uint8Array {
  const writer = new BinaryWriter();
  // Truncated, as Excel stores a tint (`0.4` is 13106): the colour cached below is the one that stored tint gives.
  const tint = storedTint(color?.tint ?? 0);

  const argb = color?.argb;
  if (argb !== undefined && /^[0-9a-fA-F]{6,8}$/.test(argb)) {
    const value = Number.parseInt(opaqueArgb(argb), 16);
    return (
      writer
        .writeUint8(VALID_RGB | (COLOR_KIND.rgb << 1))
        // Excel writes 0xff here for an RGB colour — "no palette index" — in both corpus fonts
        // that carry one.
        .writeUint8(0xff)
        .writeUint16(tint & 0xffff)
        .writeUint8((value >>> 16) & 0xff)
        .writeUint8((value >>> 8) & 0xff)
        .writeUint8(value & 0xff)
        .writeUint8((value >>> 24) & 0xff)
        .toUint8Array()
    );
  }

  const kind =
    color?.theme !== undefined
      ? { type: COLOR_KIND.theme, index: color.theme }
      : color?.indexed !== undefined
        ? { type: COLOR_KIND.indexed, index: color.indexed }
        : undefined;
  if (kind === undefined) {
    // A font's absent colour, which is the shape `encodeColor` is called for. A sheet's absent tab
    // colour is spelled differently and asks for it explicitly — see `automaticColor`.
    return automaticColor(AUTOMATIC_INDEX, true);
  }
  // The colour the index names, cached beside it as Excel caches it — see `VALID_RGB`.
  const shown =
    kind.type === COLOR_KIND.theme
      ? resolveColor({
          theme: kind.index,
          ...(color?.tint === undefined ? {} : { tint: color.tint })
        })
      : (resolveColor({ indexed: kind.index }) ?? SYSTEM_COLORS_SHOWN[kind.index]);
  writer
    .writeUint8((shown === undefined ? 0 : VALID_RGB) | (kind.type << 1))
    .writeUint8(kind.index & 0xff)
    .writeUint16(tint & 0xffff);
  if (shown === undefined) {
    return writer.writeZeros(4).toUint8Array();
  }
  const value = Number.parseInt(shown, 16);
  return writer
    .writeUint8((value >>> 16) & 0xff)
    .writeUint8((value >>> 8) & 0xff)
    .writeUint8(value & 0xff)
    .writeUint8(0xff)
    .toUint8Array();
}

/** What Excel caches for the two system colours it gives one: the window's text (64) and background (65). */
const SYSTEM_COLORS_SHOWN: Readonly<Record<number, string>> = { 64: "000000", 65: "FFFFFF" };

/**
 * The automatic colour.
 *
 * `validRgb` exists because the two records that carry one disagree, and the disagreement is real
 * rather than noise: a `BrtFont`'s automatic colour is `01 40 …` with `fValidRGB` **set**, while a
 * `BrtWsProp`'s tab colour is `00 40 …` with it **clear**. Both readings hold across every sheet
 * and every font in the corpus, so this is a per-record convention and not a field this module got
 * wrong — which is the kind of thing only a byte-for-byte comparison surfaces.
 */
export function automaticColor(index: number, validRgb: boolean): Uint8Array {
  return (
    new BinaryWriter()
      .writeUint8((validRgb ? VALID_RGB : 0) | (COLOR_KIND.automatic << 1))
      .writeUint8(index)
      .writeUint16(0) // nTintAndShade
      .writeUint8(0) // bRed
      .writeUint8(0) // bGreen
      .writeUint8(0) // bBlue
      // **Zero, and deliberately.** `fValidRGB` set beside an all-zero RGBA reads as "a valid colour of fully
      // transparent black", and writing `0xff` here to resolve that was tried and is wrong: `date.xlsb`, a
      // file Excel wrote, carries exactly `01 40 00 00 00 00 00 00` for its automatic font colour. Excel does
      // not honour the flag for `xColorType` 0 — the index is what names the colour — so the apparent
      // contradiction is one Excel itself writes.
      //
      // Current Excel spells a default font's colour differently, as theme 1 with an opaque black companion
      // (`07 01 00 00 00 00 00 ff`). That is a different choice about *which* colour to name, not a different
      // encoding of this one, and both open.
      .writeUint8(0)
      .toUint8Array()
  );
}

function hex(byte: number): string {
  return byte.toString(16).padStart(2, "0").toUpperCase();
}
