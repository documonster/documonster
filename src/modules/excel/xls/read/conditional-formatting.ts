/**
 * Conditional formatting ([MS-XLS] 2.4.42 `CondFmt`, 2.4.41 `CF`, 2.4.43 `CondFmt12`, 2.4.44 `CF12`, 2.4.45 `CFEx`):
 * the BIFF8 records read into the model's `ConditionalFormattingOptions`.
 *
 * A `CondFmt` is followed by its `CF` rules — a cell-value comparison or a formula, with a differential format. Excel
 * 2007 and later add `CondFmt12` + `CF12` for what BIFF8 had no record for (colour scales, data bars, icon sets), and
 * a `CFEx` beside a plain `CF` for what that record cannot say: its priority and "stop if true".
 */

import type {
  Alignment,
  BorderDiagonal,
  Cfvo,
  CfvoTypes,
  Color,
  ConditionalFormattingRule,
  Fill,
  Font,
  GradientStop,
  IconSetTypes,
  Style
} from "@excel/types";
import { encodeRange } from "@excel/utils/address";
import { databarLengthFields } from "@excel/utils/databar-lengths";
import { BiffCursor, readXlUnicodeString, readXlUnicodeStringNoCch } from "@excel/xls/biff/reader";
import {
  decodeFormula,
  isUndecodable,
  type XlsFormulaContext
} from "@excel/xls/formula/ptg-decode";
import { applyDxfExtensions, paletteColor, readXfExtNoFrt } from "@excel/xls/read/styles";
import {
  DIFFERENTIAL_HORIZONTAL_ALIGNMENT,
  DIFFERENTIAL_READING_ORDER,
  DIFFERENTIAL_VERTICAL_ALIGNMENT,
  textRotationName
} from "@excel/xlsb/alignment";
import { borderStyleName } from "@excel/xlsb/border";
import { CFVO_TYPE_NAME, ICON_SET_NAME, OPER_BY_VALUE } from "@excel/xlsb/conditional-format";
import { fillPatternName } from "@excel/xlsb/fill";
import { nameOf, UNDERLINE } from "@excel/xlsb/font";

/** One block of rules as it is read: the rules keep their record order until `CFEx` gives them priorities. */
export interface XlsReadConditionalFormat {
  /** The `nID` a `CFEx` names its block by. */
  readonly id: number;
  readonly ref: string;
  readonly rules: ConditionalFormattingRule[];
  /** Rules this block's records named but the reader could not turn into a rule, by description. */
  readonly lost: string[];
}

/** `CondFmt` / `CondFmt12` after any `FrtRefHeaderU`: the rule count, the id, the bounds and the ranges. */
function readBlockHeader(cursor: BiffCursor): {
  count: number;
  id: number;
  ref: string;
  origin: { row: number; col: number };
} {
  const count = cursor.u16();
  const id = cursor.u16() >>> 1;
  const top = cursor.u16();
  cursor.u16();
  const left = cursor.u16();
  cursor.u16();
  const ranges: string[] = [];
  const cref = cursor.u16();
  for (let index = 0; index < cref; index++) {
    const firstRow = cursor.u16();
    const lastRow = cursor.u16();
    const firstCol = cursor.u16();
    const lastCol = cursor.u16();
    ranges.push(encodeRange({ r: firstRow, c: firstCol }, { r: lastRow, c: lastCol }));
  }
  return { count, id, ref: ranges.join(" "), origin: { row: top, col: left } };
}

/** The reader's state for the sheet's conditional formatting, fed one record at a time. */
export class XlsConditionalFormatReader {
  readonly blocks: XlsReadConditionalFormat[] = [];
  private current:
    | { block: XlsReadConditionalFormat; origin: { row: number; col: number }; remaining: number }
    | undefined;
  /** `CFEx` priorities, flags and Excel 2007 formats by block id and rule index. */
  private readonly extensions = new Map<
    string,
    { priority: number; stopIfTrue: boolean; style?: Partial<Style> | undefined }
  >();

  constructor(
    private readonly context: XlsFormulaContext,
    private readonly palette: readonly string[] | undefined
  ) {}

  condFmt(cursor: BiffCursor, twelve: boolean): void {
    if (twelve) {
      cursor.skip(12);
    }
    const header = readBlockHeader(cursor);
    const block: XlsReadConditionalFormat = { id: header.id, ref: header.ref, rules: [], lost: [] };
    this.blocks.push(block);
    this.current = { block, origin: header.origin, remaining: header.count };
  }

  cf(cursor: BiffCursor, at: string): void {
    const current = this.current;
    if (current === undefined) {
      return;
    }
    const type = cursor.u8();
    const operator = cursor.u8();
    const length1 = cursor.u16();
    const length2 = cursor.u16();
    const style = readDxfn(cursor, this.palette);
    const formulae = this.formulas(cursor, [length1, length2], current.origin, at);
    this.push(current, this.comparisonRule(type, operator, formulae, style, current.block));
  }

  cf12(cursor: BiffCursor, at: string): void {
    const current = this.current;
    if (current === undefined) {
      return;
    }
    cursor.skip(12);
    const type = cursor.u8();
    const operator = cursor.u8();
    const length1 = cursor.u16();
    const length2 = cursor.u16();
    const style = readDxfn12(cursor, this.palette, at);
    const formulae = this.formulas(cursor, [length1, length2], current.origin, at);
    // `fmlaActive`, the formula that decides whether the rule applies at all: Excel writes an empty one.
    cursor.skip(cursor.u16());
    const flags = cursor.u8();
    const priority = cursor.u16();
    cursor.u16();
    cursor.skip(1 + 16);
    let rule: ConditionalFormattingRule | undefined;
    switch (type) {
      case 1:
      case 2:
        rule = this.comparisonRule(type, operator, formulae, style, current.block);
        break;
      case 3:
        rule = this.colorScale(cursor, current.origin, at);
        break;
      case 4:
        rule = this.dataBar(cursor, current.origin, at);
        break;
      case 6:
        rule = this.iconSet(cursor, current.origin, at);
        break;
      default:
        current.block.lost.push(
          type === 5 ? "a top/bottom or average filter rule" : `a rule of type ${type}`
        );
    }
    if (rule !== undefined) {
      rule.priority = priority;
      if ((flags & 0x02) !== 0) {
        (rule as { stopIfTrue?: boolean }).stopIfTrue = true;
      }
    }
    this.push(current, rule);
  }

  /**
   * `CFEx` ([MS-XLS] 2.4.45) beside a `CF`: its priority, "stop if true", and — when `fHasDXF` is set — the rule's
   * format again as a `DXFN12`, whose `XFExtNoFRT` holds the exact colours (RGB, theme and tint) the palette-indexed
   * `CF` cannot.
   */
  cfEx(cursor: BiffCursor, at: string): void {
    cursor.skip(12);
    const isCf12 = cursor.u32() !== 0;
    const id = cursor.u16();
    if (isCf12) {
      return;
    }
    const index = cursor.u16();
    cursor.u8(); // cp
    cursor.u8(); // icfTemplate
    const priority = cursor.u16();
    const flags = cursor.u8();
    const hasDxf = cursor.u8() !== 0;
    const style = hasDxf ? readDxfn12(cursor, this.palette, at) : undefined;
    this.extensions.set(`${id}:${index}`, {
      priority,
      stopIfTrue: (flags & 0x02) !== 0,
      ...(hasDxf ? { style } : {})
    });
  }

  /** The blocks with the priorities `CFEx` gave their rules; a rule with none is numbered after the others. */
  finish(): XlsReadConditionalFormat[] {
    let next = 1;
    for (const block of this.blocks) {
      for (const rule of block.rules) {
        next = Math.max(next, (rule.priority ?? 0) + 1);
      }
    }
    for (const block of this.blocks) {
      block.rules.forEach((rule, index) => {
        const extension = this.extensions.get(`${block.id}:${index}`);
        if (extension !== undefined) {
          rule.priority = extension.priority;
          if ("style" in extension) {
            const target = rule as { style?: Partial<Style> };
            if (extension.style === undefined) {
              delete target.style;
            } else {
              target.style = extension.style;
            }
          }
          if (extension.stopIfTrue) {
            (rule as { stopIfTrue?: boolean }).stopIfTrue = true;
          }
          next = Math.max(next, extension.priority + 1);
        }
      });
    }
    for (const block of this.blocks) {
      for (const rule of block.rules) {
        if (rule.priority === undefined) {
          rule.priority = next++;
        }
      }
    }
    return this.blocks.filter(block => block.rules.length > 0 || block.lost.length > 0);
  }

  private push(
    current: NonNullable<XlsConditionalFormatReader["current"]>,
    rule: ConditionalFormattingRule | undefined
  ): void {
    if (rule !== undefined) {
      current.block.rules.push(rule);
    }
    current.remaining--;
    if (current.remaining <= 0) {
      this.current = undefined;
    }
  }

  private formulas(
    cursor: BiffCursor,
    lengths: readonly number[],
    origin: { row: number; col: number },
    at: string
  ): (string | undefined)[] {
    return lengths.map(length => {
      const rgce = cursor.bytes(length);
      return length === 0 ? undefined : this.decode(rgce, origin, at);
    });
  }

  private decode(
    rgce: Uint8Array,
    origin: { row: number; col: number },
    at: string
  ): string | undefined {
    try {
      return decodeFormula(
        rgce,
        new Uint8Array(0),
        { ...this.context, origin, role: "conditional" },
        `${at} formula`
      );
    } catch (error) {
      if (isUndecodable(error)) {
        return undefined;
      }
      throw error;
    }
  }

  private comparisonRule(
    type: number,
    operator: number,
    formulae: readonly (string | undefined)[],
    style: Partial<Style> | undefined,
    block: XlsReadConditionalFormat
  ): ConditionalFormattingRule | undefined {
    if (type === 2) {
      if (formulae[0] === undefined) {
        block.lost.push("a formula rule whose formula could not be decoded");
        return undefined;
      }
      return {
        type: "expression",
        formulae: [formulae[0]],
        ...(style === undefined ? {} : { style })
      };
    }
    const name = OPER_BY_VALUE.get(operator);
    const takesTwo = name === "between" || name === "notBetween";
    const used = takesTwo ? formulae : formulae.slice(0, 1);
    if (type !== 1 || name === undefined || used.some(formula => formula === undefined)) {
      block.lost.push("a cell-value rule whose condition could not be decoded");
      return undefined;
    }
    return {
      type: "cellIs",
      operator: name as never,
      formulae: used as string[],
      ...(style === undefined ? {} : { style })
    };
  }

  private cfvo(cursor: BiffCursor, origin: { row: number; col: number }, at: string): Cfvo {
    const type = (CFVO_TYPE_NAME[cursor.u8()] as CfvoTypes | undefined) ?? "num";
    const length = cursor.u16();
    if (length !== 0) {
      const formula = this.decode(cursor.bytes(length), origin, at);
      return { type, ...(formula === undefined ? {} : { value: formula }) };
    }
    // Only a threshold that is a number carries one: `min` and `max` have no `numValue`.
    if (type === "min" || type === "max") {
      return { type };
    }
    return { type, value: cursor.f64() };
  }

  private colorScale(
    cursor: BiffCursor,
    origin: { row: number; col: number },
    at: string
  ): ConditionalFormattingRule {
    cursor.skip(3);
    const interpolations = cursor.u8();
    const gradients = cursor.u8();
    cursor.u8();
    const cfvo: Cfvo[] = [];
    for (let index = 0; index < interpolations; index++) {
      cfvo.push(this.cfvo(cursor, origin, at));
      cursor.f64();
    }
    const color: Partial<Color>[] = [];
    for (let index = 0; index < gradients; index++) {
      cursor.f64();
      color.push(readCfColor(cursor, this.palette) ?? {});
    }
    return { type: "colorScale", cfvo, color };
  }

  private dataBar(
    cursor: BiffCursor,
    origin: { row: number; col: number },
    at: string
  ): ConditionalFormattingRule {
    cursor.skip(3);
    const flags = cursor.u8();
    const minLength = cursor.u8();
    const maxLength = cursor.u8();
    const color = readCfColor(cursor, this.palette);
    const cfvo = [this.cfvo(cursor, origin, at), this.cfvo(cursor, origin, at)];
    return {
      type: "dataBar",
      cfvo,
      // A length at its default is left out, as the XLSX and XLSB readers leave it out.
      ...databarLengthFields(minLength, maxLength),
      // Excel writes 0 for a bar that shows its value, so the bit is read as "hide it".
      ...((flags & 0x02) === 0 ? {} : { showValue: false }),
      ...((flags & 0x01) === 0 ? {} : { direction: "rightToLeft" as const }),
      ...(color === undefined ? {} : { color })
    };
  }

  private iconSet(
    cursor: BiffCursor,
    origin: { row: number; col: number },
    at: string
  ): ConditionalFormattingRule {
    cursor.skip(3);
    const states = cursor.u8();
    const iconSet = ICON_SET_NAME.get(cursor.u8());
    const flags = cursor.u8();
    const cfvo: Cfvo[] = [];
    for (let index = 0; index < states; index++) {
      cfvo.push(this.cfvo(cursor, origin, at));
      cursor.u8();
      cursor.u32();
    }
    return {
      type: "iconSet",
      cfvo,
      ...(iconSet === undefined ? {} : { iconSet: iconSet as IconSetTypes }),
      ...((flags & 0x01) === 0 ? {} : { showValue: false }),
      ...((flags & 0x04) === 0 ? {} : { reverse: true })
    };
  }
}

/** A `CFColor` ([MS-XLS] 2.5.18): automatic, indexed, RGB, theme or not set. */
function readCfColor(
  cursor: BiffCursor,
  palette: readonly string[] | undefined
): Partial<Color> | undefined {
  const type = cursor.u32();
  const value = cursor.bytes(4);
  const tint = cursor.f64();
  const withTint = (color: Partial<Color>): Partial<Color> =>
    tint === 0 ? color : ({ ...color, tint } as Partial<Color>);
  switch (type) {
    case 1:
      return paletteColor(value[0] | (value[1] << 8), palette);
    case 2: {
      const hex = [value[0], value[1], value[2]]
        .map(byte => byte.toString(16).padStart(2, "0"))
        .join("")
        .toUpperCase();
      return withTint({ argb: `FF${hex}` });
    }
    case 3:
      return withTint({ theme: value[0] | (value[1] << 8) });
    default:
      return undefined;
  }
}

/**
 * A `DXFN12` ([MS-XLS] 2.5.71): the size, then the `DXFN` and the `XFExtNoFRT` after it — or, when the size is 0, two
 * reserved bytes in their place.
 */
function readDxfn12(
  cursor: BiffCursor,
  palette: readonly string[] | undefined,
  at: string
): Partial<Style> | undefined {
  const size = cursor.u32();
  if (size === 0) {
    cursor.u16();
    return undefined;
  }
  const body = new BiffCursor([cursor.bytes(size)], at);
  const style = readDxfn(body, palette);
  // `xfext` is there when the size leaves room for it beyond the `DXFN`: its 8-byte header at least.
  if (body.remaining() < 8) {
    return style;
  }
  const xfExt = body.bytes(body.remaining());
  const applied = applyDxfExtensions(style, readXfExtNoFrt(new BiffCursor([xfExt], at)), palette);
  // A gradient replaces the solid fill the `DXFN` paints in its place for Excel 97–2003.
  const gradient = readGradientExtension(new BiffCursor([xfExt], at), palette);
  return gradient === undefined ? applied : { ...applied, fill: gradient };
}

/** The `XFExtGradient` property ([MS-XLS] 2.5.283, type 6) of an `XFExtNoFRT`, as a model gradient fill. */
function readGradientExtension(
  cursor: BiffCursor,
  palette: readonly string[] | undefined
): Fill | undefined {
  cursor.skip(6);
  const count = cursor.u16();
  for (let index = 0; index < count && cursor.remaining() >= 4; index++) {
    const type = cursor.u16();
    const size = cursor.u16();
    if (type !== 0x0006) {
      cursor.skip(Math.min(Math.max(0, size - 4), cursor.remaining()));
      continue;
    }
    const path = cursor.u32() === 1;
    const degree = cursor.f64();
    const left = cursor.f64();
    const right = cursor.f64();
    const top = cursor.f64();
    const bottom = cursor.f64();
    const stops: GradientStop[] = [];
    const stopCount = cursor.u32();
    for (let stop = 0; stop < stopCount && cursor.remaining() >= 22; stop++) {
      const colorType = cursor.u16();
      const value = cursor.u32();
      const position = cursor.f64();
      const tint = cursor.f64();
      const base: Partial<Color> | undefined =
        colorType === 3
          ? { theme: value }
          : colorType === 2
            ? {
                argb: `FF${[value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff]
                  .map(byte => byte.toString(16).padStart(2, "0"))
                  .join("")
                  .toUpperCase()}`
              }
            : colorType === 1
              ? paletteColor(value, palette)
              : undefined;
      const color: Partial<Color> = { ...base, ...(tint === 0 ? {} : { tint }) };
      stops.push({ position, color });
    }
    return path
      ? ({
          type: "gradient",
          gradient: "path",
          center: {
            left,
            top,
            ...(right === left ? {} : { right }),
            ...(bottom === top ? {} : { bottom })
          },
          stops
        } as Fill)
      : { type: "gradient", gradient: "angle", degree, stops };
  }
  return undefined;
}

/** A `DXFN` ([MS-XLS] 2.5.82): the parts of a format a rule sets, each behind its own "present" bit. */
function readDxfn(
  cursor: BiffCursor,
  palette: readonly string[] | undefined
): Partial<Style> | undefined {
  const flags = cursor.u32();
  const flags2 = cursor.u16();
  const style: Partial<Style> = {};
  if ((flags & (1 << 25)) !== 0) {
    if ((flags2 & 0x01) !== 0) {
      cursor.u16();
      const format = readXlUnicodeString(cursor, 2);
      if ((flags & (1 << 19)) === 0) {
        style.numFmt = format;
      }
    } else {
      cursor.u8();
      cursor.u8();
    }
  }
  if ((flags & (1 << 26)) !== 0) {
    const font = readDxfFont(cursor, palette);
    if (font !== undefined) {
      style.font = font;
    }
  }
  if ((flags & (1 << 27)) !== 0) {
    const alignment = readDxfAlignment(cursor, flags);
    if (alignment !== undefined) {
      style.alignment = alignment;
    }
  }
  if ((flags & (1 << 28)) !== 0) {
    const border = readDxfBorder(cursor, flags, palette);
    if (border !== undefined) {
      style.border = border;
    }
  }
  if ((flags & (1 << 29)) !== 0) {
    const first = cursor.u16();
    const second = cursor.u16();
    const pattern = (flags & (1 << 16)) === 0 ? fillPatternName(first >>> 10) : undefined;
    const fgColor = (flags & (1 << 17)) === 0 ? paletteColor(second & 0x7f, palette) : undefined;
    const bgColor =
      (flags & (1 << 18)) === 0 ? paletteColor((second >>> 7) & 0x7f, palette) : undefined;
    if (pattern !== undefined || fgColor !== undefined || bgColor !== undefined) {
      style.fill = {
        type: "pattern",
        pattern: pattern ?? "solid",
        ...(fgColor === undefined ? {} : { fgColor }),
        ...(bgColor === undefined ? {} : { bgColor })
      } as never;
    }
  }
  if ((flags & (1 << 30)) !== 0) {
    const protection = cursor.u16();
    const locked = (flags & (1 << 8)) === 0 ? (protection & 0x01) !== 0 : undefined;
    const hidden = (flags & (1 << 9)) === 0 ? (protection & 0x02) !== 0 : undefined;
    if (locked !== undefined || hidden !== undefined) {
      style.protection = {
        ...(locked === undefined ? {} : { locked }),
        ...(hidden === undefined ? {} : { hidden })
      };
    }
  }
  return Object.keys(style).length === 0 ? undefined : style;
}

/**
 * A `DXFALC` ([MS-XLS] 2.5.74), 8 bytes: each field behind its own `*Ninch` bit of the `DXFN`, and the relative
 * indent, 255 when there is none.
 */
function readDxfAlignment(cursor: BiffCursor, flags: number): Partial<Alignment> | undefined {
  const bits = cursor.u32();
  const relativeIndent = cursor.i32();
  const stated = (bit: number): boolean => (flags & (1 << bit)) === 0;
  const alignment: Partial<Alignment> = {};
  const horizontal = DIFFERENTIAL_HORIZONTAL_ALIGNMENT[bits & 0x07];
  if (stated(0) && horizontal !== undefined) {
    alignment.horizontal = horizontal;
  }
  const vertical = DIFFERENTIAL_VERTICAL_ALIGNMENT[(bits >>> 4) & 0x07];
  if (stated(1) && vertical !== undefined) {
    alignment.vertical = vertical;
  }
  if (stated(2)) {
    alignment.wrapText = (bits & 0x08) !== 0;
  }
  const rotation = textRotationName((bits >>> 8) & 0xff);
  if (stated(3) && rotation !== undefined) {
    alignment.textRotation = rotation;
  }
  if (stated(4)) {
    alignment.justifyLastLine = (bits & 0x80) !== 0;
  }
  if (stated(5)) {
    alignment.indent = (bits >>> 16) & 0x0f;
  }
  if (stated(6)) {
    alignment.shrinkToFit = (bits & (1 << 20)) !== 0;
  }
  const readingOrder = DIFFERENTIAL_READING_ORDER[(bits >>> 22) & 0x03];
  if (stated(31) && readingOrder !== undefined) {
    alignment.readingOrder = readingOrder;
  }
  if (relativeIndent >= -15 && relativeIndent <= 15) {
    alignment.relativeIndent = relativeIndent;
  }
  return Object.keys(alignment).length === 0 ? undefined : alignment;
}

/** A `DXFFntD` ([MS-XLS] 2.5.81), 118 bytes. */
function readDxfFont(
  cursor: BiffCursor,
  palette: readonly string[] | undefined
): Partial<Font> | undefined {
  const nameLength = cursor.u8();
  const nameBytes = cursor.bytes(63);
  const height = cursor.i32();
  const ts = cursor.u32();
  const weight = cursor.u16();
  cursor.u16();
  const underline = cursor.u8();
  cursor.skip(3);
  const color = cursor.u32();
  cursor.skip(4);
  const tsNinch = cursor.u32();
  cursor.u32();
  const underlineNinch = cursor.u32();
  const weightNinch = cursor.u32();
  cursor.skip(4 + 4 + 4 + 2);
  const font: Partial<Font> = {};
  if (nameLength > 0) {
    font.name = readXlUnicodeStringNoCch(new BiffCursor([nameBytes], "DXFFntD"), nameLength);
  }
  if (height !== -1) {
    font.size = height / 20;
  }
  if ((tsNinch & 0x02) === 0) {
    font.italic = (ts & 0x02) !== 0;
  }
  if ((tsNinch & 0x80) === 0) {
    font.strike = (ts & 0x80) !== 0;
  }
  if (weightNinch === 0) {
    font.bold = weight >= 700;
  }
  if (underlineNinch === 0) {
    // As the font record reads it, and as XLSX gives it: `true` for a single underline.
    const value = nameOf(UNDERLINE, underline);
    if (value !== undefined) {
      font.underline = value === "none" ? false : value === "single" ? true : value;
    }
  }
  if (color !== 0xffffffff) {
    const resolved = paletteColor(color, palette);
    if (resolved !== undefined) {
      font.color = resolved;
    }
  }
  return Object.keys(font).length === 0 ? undefined : font;
}

/** A `DXFBdr` ([MS-XLS] 2.5.79): four sides, each set only when its `glXxxNinch` bit is clear. */
function readDxfBorder(
  cursor: BiffCursor,
  flags: number,
  palette: readonly string[] | undefined
):
  | Partial<Record<"left" | "right" | "top" | "bottom" | "diagonal", Partial<BorderDiagonal>>>
  | undefined {
  const first = cursor.u32();
  const second = cursor.u32();
  const sides = [
    ["left", first & 0x0f, (first >>> 16) & 0x7f, 10],
    ["right", (first >>> 4) & 0x0f, (first >>> 23) & 0x7f, 11],
    ["top", (first >>> 8) & 0x0f, second & 0x7f, 12],
    ["bottom", (first >>> 12) & 0x0f, (second >>> 7) & 0x7f, 13]
  ] as const;
  const border: Partial<
    Record<"left" | "right" | "top" | "bottom" | "diagonal", Partial<BorderDiagonal>>
  > = {};
  for (const [side, dg, icv, ninchBit] of sides) {
    if ((flags & (1 << ninchBit)) !== 0) {
      continue;
    }
    const style = borderStyleName(dg);
    const color = paletteColor(icv, palette);
    border[side] = {
      ...(style === undefined ? {} : { style }),
      ...(style === undefined || color === undefined ? {} : { color })
    };
  }
  // The diagonal has no `*Ninch` of its own, only its two directions: a line is drawn by them, so it is read with them.
  const down = (flags & (1 << 14)) === 0 ? ((first >>> 30) & 0x01) !== 0 : undefined;
  const up = (flags & (1 << 15)) === 0 ? ((first >>> 31) & 0x01) !== 0 : undefined;
  const diagonalStyle = borderStyleName((second >>> 21) & 0x0f);
  if (up !== undefined || down !== undefined || diagonalStyle !== undefined) {
    const color = paletteColor((second >>> 14) & 0x7f, palette);
    border.diagonal = {
      ...(diagonalStyle === undefined ? {} : { style: diagonalStyle }),
      ...(diagonalStyle === undefined || color === undefined ? {} : { color }),
      ...(up === undefined ? {} : { up }),
      ...(down === undefined ? {} : { down })
    };
  }
  return Object.keys(border).length === 0 ? undefined : border;
}
