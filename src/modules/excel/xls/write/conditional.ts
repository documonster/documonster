/**
 * Conditional formatting: a `CondFmt` record per formatted range set, followed by up to three `CF` rules
 * ([MS-XLS] 2.4.56, 2.4.42), each with its differential format as a `DXFN` (2.5.70) — font, alignment, border, fill
 * and protection.
 *
 * BIFF8 expresses two rule kinds, a comparison of the cell's value (`cellIs`) and a formula (`expression`), and at
 * most three rules per range, which is the limit Excel 97–2003 had.
 *
 * Colour scales, data bars and icon sets are Excel 2007 rules, written as Excel writes them: a `CondFmt12` (2.4.57)
 * for the range set followed by one `CF12` (2.4.43) per rule, carrying a `CFGradient`, `CFDatabar` or `CFMultistate`
 * with its thresholds (`CFVO`) and colours (`CFColor`). Excel 97–2003 skips these records. What else Excel 2007 added
 * — top-N, above-average, text and date rules, a number format in the differential format, a fourth rule — is
 * reported as lost.
 *
 * What Excel 2007 added to a rule BIFF8 can express is written as Excel writes it, in a `CFEx` (2.4.45) after all the
 * `CondFmt` blocks, one per `CF`: the rule's priority across the sheet, "stop if true", and its format again as a
 * `DXFN12` whose `XFExtNoFRT` states the exact colours — RGB, theme slot and tint — the `CF`'s palette indices
 * cannot. Excel 97–2003 reads the `CF` alone, with its colours from the palette.
 *
 * A rule's formula is written once for its whole range, so its relative references are offsets from the top-left
 * cell of the range set (`PtgRefN` / `PtgAreaN`), as for a data validation.
 */
import type { WorksheetModel } from "@excel/core/worksheet";
import type { Alignment, BorderStyle, Cfvo, Color, Fill, Font, Style } from "@excel/types";
import { DATABAR_MAX_LENGTH, DATABAR_MIN_LENGTH } from "@excel/utils/databar-lengths";
import { refuseDifferentialNumFmtId } from "@excel/utils/num-fmt-id";
import { BiffId } from "@excel/xls/biff/record-ids";
import { xlUnicodeStringNoCch } from "@excel/xls/biff/writer";
import {
  BIFF8_MAX_COLUMNS,
  BIFF8_MAX_ROWS,
  encodeBiff8Formula,
  type Biff8FormulaContext
} from "@excel/xls/formula/ptg-encode";
import type { Palette } from "@excel/xls/write/palette";
import { encodeColorExtProps, type WrittenStyles } from "@excel/xls/write/styles";
import {
  DIFFERENTIAL_HORIZONTAL_ALIGNMENT,
  DIFFERENTIAL_READING_ORDER,
  DIFFERENTIAL_VERTICAL_ALIGNMENT,
  textRotationValue
} from "@excel/xlsb/alignment";
import { boundingTopLeft, tryDecodeRange, type BiffRange } from "@excel/xlsb/binary";
import { borderStyleValue } from "@excel/xlsb/border";
import { CF_OPER, CFVO_TYPE, ICON_SET } from "@excel/xlsb/conditional-format";
import { fillPatternValue } from "@excel/xlsb/fill";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

const MAX_RULES = 3;

type Side = "left" | "right" | "top" | "bottom";

interface PreparedRule {
  readonly type: 1 | 2;
  readonly operator: number;
  readonly formulas: readonly Uint8Array[];
  readonly style: Partial<Style> | undefined;
  readonly stopIfTrue: boolean;
  /** The model's priority, and the rule's place in the model, which together order the sheet's rules. */
  readonly modelPriority: number;
  readonly order: number;
  /** What the loss report calls the rule's range. */
  readonly label: string;
}

/** An Excel 2007 rule: its `ct` and `icfTemplate`, and the rule-specific bytes after the template parameters. */
interface PreparedRule12 {
  readonly type: 3 | 4 | 6;
  readonly template: 2 | 3 | 4;
  readonly body: Uint8Array;
  readonly stopIfTrue: boolean;
  readonly modelPriority: number;
  readonly order: number;
}

interface PreparedBlock {
  readonly ranges: readonly BiffRange[];
  readonly rules: readonly PreparedRule[];
}

interface PreparedBlock12 {
  readonly ranges: readonly BiffRange[];
  readonly rules: readonly PreparedRule12[];
}

/** A sheet's conditional formats, visited; the colours they name, so the palette can hold them. */
export interface PreparedConditionalFormats {
  readonly colors: readonly string[];
  /** `CondFmt` / `CF` / `CFEx` payloads in order, once the palette is laid out. */
  records(styles: WrittenStyles): {
    readonly id: "CondFmt" | "CF" | "CondFmt12" | "CF12" | "CFEx";
    readonly payload: Uint8Array;
  }[];
  /**
   * The rules whose colours the palette could only approximate, once it is laid out: Excel 2007 and later read their
   * exact colours from the `CFEx`, earlier applications show the nearest palette entry.
   */
  approximated(palette: Palette): string[];
}

export function prepareConditionalFormats(
  worksheet: WorksheetModel,
  formula: Biff8FormulaContext,
  palette: Palette,
  lose: (what: string) => void
): PreparedConditionalFormats {
  const blocks: PreparedBlock[] = [];
  const blocks12: PreparedBlock12[] = [];
  const colors: string[] = [];
  let order = 0;
  const formattings = (worksheet.conditionalFormattings ?? []) as unknown as readonly {
    ref?: string;
    rules?: readonly Record<string, unknown>[];
  }[];
  for (const formatting of formattings) {
    const references = (formatting.ref ?? "").split(/\s+/).filter(Boolean);
    const ranges = references
      .map(reference => tryDecodeRange(reference))
      .filter((range): range is BiffRange => range !== undefined)
      .filter(range => range.firstRow < BIFF8_MAX_ROWS && range.firstColumn < BIFF8_MAX_COLUMNS)
      .map(range => ({
        ...range,
        lastRow: Math.min(range.lastRow, BIFF8_MAX_ROWS - 1),
        lastColumn: Math.min(range.lastColumn, BIFF8_MAX_COLUMNS - 1)
      }));
    const label = `${formatting.ref ?? ""}: conditional formatting`;
    if (ranges.length === 0) {
      lose(`${label} (range beyond the edge of an .xls sheet)`);
      continue;
    }
    const template: Biff8FormulaContext = {
      ptg: { ...formula.ptg, origin: boundingTopLeft(ranges), relativeToOrigin: true },
      addins: formula.addins
    };
    const rules: PreparedRule[] = [];
    const rules12: PreparedRule12[] = [];
    const sorted = [...(formatting.rules ?? [])].sort(
      (left, right) => Number(left.priority ?? 0) - Number(right.priority ?? 0)
    );
    for (const rule of sorted) {
      const type = String(rule.type);
      if (type === "colorScale" || type === "dataBar" || type === "iconSet") {
        // A threshold's formula is a position, not a template: Excel writes `$H$1` in one as a plain reference.
        const thresholds: Biff8FormulaContext = {
          ptg: { ...formula.ptg, role: "conditional" },
          addins: formula.addins
        };
        const body = graphicalRule(
          type,
          rule,
          thresholds,
          `${references.join(" ")} conditional format`,
          what => lose(`${label} rule "${type}" ${what}`)
        );
        if (body !== undefined) {
          rules12.push({
            ...body,
            stopIfTrue: rule.stopIfTrue === true,
            modelPriority: Number(rule.priority ?? 0),
            order: order++
          });
        }
        continue;
      }
      if (type !== "cellIs" && type !== "expression") {
        lose(`${label} rule "${type}" (an Excel 2007 rule this writer cannot express in an .xls)`);
        continue;
      }
      if (rules.length === MAX_RULES) {
        lose(`${label} rule beyond the third (an .xls range holds three)`);
        continue;
      }
      const operator = type === "cellIs" ? CF_OPER[String(rule.operator ?? "equal")] : 0;
      if (operator === undefined) {
        lose(`${label} rule operator "${String(rule.operator)}"`);
        continue;
      }
      const texts = ((rule.formulae as readonly unknown[] | undefined) ?? []).map(String);
      const needed = type === "expression" ? 1 : operator <= 2 ? 2 : 1;
      if (texts.length < needed) {
        lose(`${label} rule without its formula`);
        continue;
      }
      let formulas: Uint8Array[];
      try {
        formulas = texts.slice(0, needed).map(text => {
          const encoded = encodeBiff8Formula(
            text.startsWith("=") ? text.slice(1) : text,
            template,
            `${references.join(" ")} conditional format`,
            "conditional"
          );
          if (encoded.extra.length > 0) {
            throw new Error("an array constant");
          }
          return encoded.rgce;
        });
      } catch (cause) {
        lose(
          `${label} rule formula (${cause instanceof Error ? ((cause as { reason?: string }).reason ?? cause.message) : "not expressible in BIFF8"})`
        );
        continue;
      }
      const style = rule.style as Partial<Style> | undefined;
      if (style?.numFmt !== undefined) {
        lose(`${label} rule number format (an Excel 2007 addition)`);
      }
      if (style?.border?.vertical !== undefined || style?.border?.horizontal !== undefined) {
        lose(`${label} rule inner border (a DXFN has the four outer edges and the diagonal only)`);
      }
      for (const color of styleColors(style)) {
        const rgb = palette.resolve(color);
        if (rgb !== undefined) {
          colors.push(rgb);
        }
      }
      rules.push({
        type: type === "cellIs" ? 1 : 2,
        operator,
        formulas,
        style,
        stopIfTrue: rule.stopIfTrue === true,
        modelPriority: Number(rule.priority ?? 0),
        order: order++,
        label
      });
    }
    if (rules.length > 0) {
      blocks.push({ ranges, rules });
    }
    if (rules12.length > 0) {
      blocks12.push({ ranges, rules: rules12 });
    }
  }
  // Priorities 1…n across the sheet, in the model's order of priority — a tie kept in the order the model lists the
  // rules — as Excel numbers them: the model's own numbers need not be distinct or start at 1.
  const ranked = [
    ...blocks.flatMap(block => block.rules),
    ...blocks12.flatMap(block => block.rules)
  ].sort((left, right) => left.modelPriority - right.modelPriority || left.order - right.order);
  const priorityOf = new Map<PreparedRule | PreparedRule12, number>(
    ranked.map((rule, index) => [rule, index + 1])
  );
  return {
    colors,
    approximated: palette => {
      const out: string[] = [];
      for (const rule of ranked) {
        if (!("label" in rule)) {
          // An Excel 2007 rule states its colours exactly, with no palette.
          continue;
        }
        const inexact = styleColors(rule.style)
          .map(color => palette.resolve(color))
          .filter((rgb): rgb is string => rgb !== undefined && !palette.isExact(rgb));
        for (const rgb of new Set(inexact)) {
          out.push(
            `${rule.label} rule color #${rgb} (approximated by the 56-color palette for Excel 97-2003; exact in Excel 2007 and later)`
          );
        }
      }
      return out;
    },
    records: styles => {
      const out: {
        id: "CondFmt" | "CF" | "CondFmt12" | "CF12" | "CFEx";
        payload: Uint8Array;
      }[] = [];
      const extensions: Uint8Array[] = [];
      // Excel numbers the blocks across both kinds, its Excel 2007 blocks first, and writes them in that order.
      let id = 0;
      for (const block of blocks12) {
        id++;
        const bound = boundOf(block.ranges);
        out.push({
          id: "CondFmt12",
          payload: concatUint8Arrays([
            new BinaryWriter()
              .writeUint16(BiffId.CondFmt12)
              .writeUint16(1) // fFrtRef: the header names a range
              .writeBytes(ref8(bound))
              .toUint8Array(),
            // fToughRecalc set, as Excel sets it on every Excel 2007 block.
            condFmtBody(block.ranges, bound, block.rules.length, (id << 1) | 1)
          ])
        });
        for (const rule of block.rules) {
          out.push({ id: "CF12", payload: cf12Payload(rule, priorityOf.get(rule)!) });
        }
      }
      for (const block of blocks) {
        id++;
        const bound = boundOf(block.ranges);
        out.push({
          id: "CondFmt",
          payload: condFmtBody(block.ranges, bound, block.rules.length, id << 1)
        });
        block.rules.forEach((rule, position) => {
          out.push({ id: "CF", payload: cfPayload(rule, styles) });
          extensions.push(cfExPayload(rule, bound, id, position, priorityOf.get(rule)!, styles));
        });
      }
      // After every block, as Excel writes them.
      for (const payload of extensions) {
        out.push({ id: "CFEx", payload });
      }
      return out;
    }
  };
}

function boundOf(ranges: readonly BiffRange[]): BiffRange {
  return {
    firstRow: Math.min(...ranges.map(range => range.firstRow)),
    lastRow: Math.max(...ranges.map(range => range.lastRow)),
    firstColumn: Math.min(...ranges.map(range => range.firstColumn)),
    lastColumn: Math.max(...ranges.map(range => range.lastColumn))
  };
}

/** The `CondFmt` fields `CondFmt12` repeats after its header: the rule count, `nID`, the bounds and the ranges. */
function condFmtBody(
  ranges: readonly BiffRange[],
  bound: BiffRange,
  count: number,
  idAndFlags: number
): Uint8Array {
  const head = new BinaryWriter()
    .writeUint16(count)
    .writeUint16(idAndFlags)
    .writeBytes(ref8(bound))
    .writeUint16(ranges.length);
  for (const range of ranges) {
    head.writeBytes(ref8(range));
  }
  return head.toUint8Array();
}

/**
 * A `CF12` ([MS-XLS] 2.4.43) for a colour scale, data bar or icon set: an `FrtRefHeader` naming no range, the rule
 * type, no operator, no formulas and no differential format, an empty `fmlaActive`, the flags and priority, the
 * template with its 16 parameter bytes — zeros — and then the rule's own structure.
 */
function cf12Payload(rule: PreparedRule12, priority: number): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(BiffId.CF12)
      .writeUint16(0) // fFrtRef clear
      .writeZeros(8)
      .writeUint8(rule.type)
      .writeUint8(0) // cp
      .writeUint16(0) // cce1
      .writeUint16(0) // cce2
      .writeUint32(0) // DXFN12: cbdxf 0 …
      .writeUint16(0) // … and its two reserved bytes
      .writeUint16(0) // fmlaActive: no formula
      .writeUint8(0x01 | (rule.stopIfTrue ? 0x02 : 0))
      .writeUint16(priority)
      .writeUint16(rule.template)
      .writeUint8(16)
      .writeZeros(16)
      .toUint8Array(),
    rule.body
  ]);
}

/**
 * The structure after a graphical `CF12`'s template: `CFGradient` (2.5.20), `CFDatabar` (2.5.19) or `CFMultistate`
 * (2.5.23), laid out as Excel lays them out. `undefined`, with the reason given to `lose`, when the rule has nothing
 * a reader could draw from.
 */
function graphicalRule(
  type: "colorScale" | "dataBar" | "iconSet",
  rule: Record<string, unknown>,
  context: Biff8FormulaContext,
  where: string,
  lose: (what: string) => void
): Pick<PreparedRule12, "type" | "template" | "body"> | undefined {
  const thresholds = (rule.cfvo as readonly Cfvo[] | undefined) ?? [];
  const colorValue = rule.color as Partial<Color> | readonly Partial<Color>[] | undefined;
  const colors: readonly (Partial<Color> | undefined)[] = Array.isArray(colorValue)
    ? colorValue
    : colorValue === undefined
      ? []
      : [colorValue as Partial<Color>];
  let encoded: Uint8Array[];
  try {
    encoded = thresholds.map(threshold => cfvo(threshold, context, where));
  } catch (cause) {
    lose(
      `threshold formula (${cause instanceof Error ? ((cause as { reason?: string }).reason ?? cause.message) : "not expressible in BIFF8"})`
    );
    return undefined;
  }
  if (type === "colorScale") {
    const count = Math.min(thresholds.length, colors.length);
    if (count < 2 || count > 3) {
      lose("(a colour scale needs two or three thresholds, each with a colour)");
      return undefined;
    }
    const domain = (index: number): number => index / (count - 1);
    const out = new BinaryWriter()
      .writeZeros(3) // unused, reserved
      .writeUint8(count) // cInterpCurve
      .writeUint8(count) // cGradientCurve
      .writeUint8(0x03); // fClamp, fBackground — as Excel writes them
    for (let index = 0; index < count; index++) {
      out.writeBytes(encoded[index]!).writeFloat64(domain(index));
    }
    for (let index = 0; index < count; index++) {
      out.writeFloat64(domain(index)).writeBytes(cfColor(colors[index]));
    }
    return { type: 3, template: 2, body: out.toUint8Array() };
  }
  if (type === "dataBar") {
    if (thresholds.length !== 2) {
      lose("(a data bar needs two thresholds)");
      return undefined;
    }
    const bar = rule as {
      minLength?: number;
      maxLength?: number;
      showValue?: boolean;
      direction?: string;
    };
    return {
      type: 4,
      template: 3,
      body: concatUint8Arrays([
        new BinaryWriter()
          .writeZeros(3)
          .writeUint8(
            (bar.direction === "rightToLeft" ? 0x01 : 0) | (bar.showValue === false ? 0x02 : 0)
          )
          .writeUint8(percent(bar.minLength, DATABAR_MIN_LENGTH))
          .writeUint8(percent(bar.maxLength, DATABAR_MAX_LENGTH))
          .toUint8Array(),
        cfColor(colors[0]),
        encoded[0]!,
        encoded[1]!
      ])
    };
  }
  const icons = rule as { iconSet?: string; showValue?: boolean; reverse?: boolean };
  const name = icons.iconSet ?? "3TrafficLights1";
  const set = ICON_SET[name];
  if (
    set === undefined ||
    set === 0xffffffff ||
    ["3Stars", "3Triangles", "5Boxes"].includes(name)
  ) {
    lose(`(the icon set ${name}, which an .xls cannot name)`);
    return undefined;
  }
  const states = Number(/^\d/.exec(name)?.[0] ?? thresholds.length);
  if (thresholds.length !== states) {
    lose(`(${states} icons need ${states} thresholds, got ${thresholds.length})`);
    return undefined;
  }
  const out = new BinaryWriter()
    .writeZeros(3)
    .writeUint8(states)
    .writeUint8(set)
    .writeUint8((icons.showValue === false ? 0x01 : 0) | (icons.reverse === true ? 0x04 : 0));
  thresholds.forEach((threshold, index) => {
    // fEqual: "greater than or equal", which is what Excel writes and what the model means by a threshold.
    out
      .writeBytes(encoded[index]!)
      .writeUint8((threshold as { gte?: boolean }).gte === false ? 0 : 1)
      .writeZeros(4);
  });
  return { type: 6, template: 4, body: out.toUint8Array() };
}

/**
 * A `CFVO` ([MS-XLS] 2.5.21): its type, then a formula, or a number for a type that takes one — `min` and `max`
 * have neither.
 */
function cfvo(threshold: Cfvo, context: Biff8FormulaContext, where: string): Uint8Array {
  const type = CFVO_TYPE[threshold.type] ?? CFVO_TYPE.num!;
  const head = new BinaryWriter().writeUint8(type);
  if (type === CFVO_TYPE.min || type === CFVO_TYPE.max) {
    return head.writeUint16(0).toUint8Array();
  }
  const value = threshold.value;
  const number = typeof value === "number" ? value : value === undefined ? 0 : Number(value);
  if (type !== CFVO_TYPE.formula && Number.isFinite(number)) {
    return head.writeUint16(0).writeFloat64(number).toUint8Array();
  }
  const text = String(value ?? "");
  const encoded = encodeBiff8Formula(
    text.startsWith("=") ? text.slice(1) : text,
    context,
    where,
    "conditional"
  );
  if (encoded.extra.length > 0) {
    throw new Error("an array constant");
  }
  return head.writeUint16(encoded.rgce.length).writeBytes(encoded.rgce).toUint8Array();
}

/** A `CFColor` ([MS-XLS] 2.5.18): automatic, indexed, RGB or theme, with its tint. */
function cfColor(color: Partial<Color> | undefined): Uint8Array {
  const tint = typeof color?.tint === "number" ? color.tint : 0;
  const out = new BinaryWriter();
  if (typeof color?.argb === "string" && /^[0-9a-f]{6,8}$/i.test(color.argb)) {
    const hex = color.argb.slice(-6);
    out
      .writeUint32(2)
      .writeUint8(parseInt(hex.slice(0, 2), 16))
      .writeUint8(parseInt(hex.slice(2, 4), 16))
      .writeUint8(parseInt(hex.slice(4, 6), 16))
      .writeUint8(0xff);
  } else if (typeof color?.theme === "number") {
    out.writeUint32(3).writeUint32(color.theme);
  } else if (typeof (color as { indexed?: number } | undefined)?.indexed === "number") {
    out.writeUint32(1).writeUint32((color as { indexed: number }).indexed);
  } else {
    out.writeUint32(0).writeUint32(0);
  }
  return out.writeFloat64(tint).toUint8Array();
}

/** A data bar length, a percentage in one byte. */
function percent(value: number | undefined, fallback: number): number {
  return value === undefined || !Number.isFinite(value)
    ? fallback
    : Math.max(0, Math.min(100, Math.round(value)));
}

/**
 * A `CFEx` for a `CF` ([MS-XLS] 2.4.45, `CFExNonCF12` 2.5.41): the block's bounds in its `FrtRefHeaderU`, the block's
 * `nID`, the rule's index in it, its operator and template, its priority and flags, then the format as a `DXFN12`
 * with its exact colours, and the template's 16 parameter bytes — all of which Excel writes, and zeros for a value
 * or formula rule.
 */
function cfExPayload(
  rule: PreparedRule,
  bound: BiffRange,
  id: number,
  index: number,
  priority: number,
  styles: WrittenStyles
): Uint8Array {
  const format = dxfn(rule.style, styles);
  const extension = withExtProps(
    encodeColorExtProps(dxfColorEntries(rule.style)),
    gradientExtension(rule.style?.fill)
  );
  // A format that changes nothing — `dxfn`'s flags and no block — is not written, as Excel writes no `DXFN12` for a
  // rule without one.
  const hasDxf = format.length > DXFN_HEADER_LENGTH || extension !== undefined;
  const parts: Uint8Array[] = [
    new BinaryWriter()
      .writeUint16(BiffId.CFEx)
      .writeUint16(1) // fFrtRef: the header names a range
      .writeBytes(ref8(bound))
      .writeUint32(0) // fIsCF12
      .writeUint16(id)
      .writeUint16(index)
      .writeUint8(rule.type === 1 ? rule.operator : 0)
      .writeUint8(rule.type === 1 ? 0 : 1) // icfTemplate: cell value, formula
      .writeUint16(priority)
      .writeUint8(0x01 | (rule.stopIfTrue ? 0x02 : 0)) // fActive, fStopIfTrue
      .writeUint8(hasDxf ? 1 : 0) // fHasDXF
      .toUint8Array()
  ];
  if (hasDxf) {
    const xfExt =
      extension === undefined
        ? new Uint8Array(0)
        : concatUint8Arrays([
            // `XFExtNoFRT`: two reserved words, 0 and 0xFFFF, a third, then the properties with their count.
            new BinaryWriter().writeUint16(0).writeUint16(0xffff).writeUint16(0).toUint8Array(),
            extension
          ]);
    parts.push(
      new BinaryWriter().writeUint32(format.length + xfExt.length).toUint8Array(),
      format,
      xfExt
    );
  }
  parts.push(new BinaryWriter().writeUint8(16).writeZeros(16).toUint8Array());
  return concatUint8Arrays(parts);
}

/** Extension properties, their count in front, with `extra` after the colours `encodeColorExtProps` gave. */
function withExtProps(
  colors: Uint8Array | undefined,
  extra: Uint8Array | undefined
): Uint8Array | undefined {
  if (extra === undefined) {
    return colors;
  }
  const count =
    colors === undefined ? 0 : new DataView(colors.buffer, colors.byteOffset).getUint16(0, true);
  return concatUint8Arrays([
    new BinaryWriter().writeUint16(count + 1).toUint8Array(),
    colors?.subarray(2) ?? new Uint8Array(0),
    extra
  ]);
}

/**
 * An `XFExtGradient` `ExtProp` ([MS-XLS] 2.5.283, type 6): the `GradientFill` (2.5.155) — its kind, angle and the
 * path's rectangle — then the stops (`GradStop`, 2.5.157), each a colour, a position and a tint. Laid out as Excel
 * writes it into a conditional format's `DXFN12`.
 */
function gradientExtension(fill: Fill | undefined): Uint8Array | undefined {
  if (fill?.type !== "gradient") {
    return undefined;
  }
  const path = fill.gradient === "path";
  const center = (
    fill as { center?: { left?: number; top?: number; right?: number; bottom?: number } }
  ).center;
  const left = path ? (center?.left ?? 0) : 0;
  const top = path ? (center?.top ?? 0) : 0;
  const body = new BinaryWriter()
    .writeUint32(path ? 1 : 0)
    .writeFloat64(path ? 0 : ((fill as { degree?: number }).degree ?? 0))
    .writeFloat64(left)
    .writeFloat64(path ? (center?.right ?? left) : 0)
    .writeFloat64(top)
    .writeFloat64(path ? (center?.bottom ?? top) : 0)
    .writeUint32(fill.stops?.length ?? 0);
  for (const stop of fill.stops ?? []) {
    const color = stop.color ?? {};
    if (typeof color.theme === "number") {
      body.writeUint16(3).writeUint32(color.theme);
    } else if (typeof color.argb === "string" && /^[0-9A-Fa-f]{8}$/.test(color.argb)) {
      const value = Number.parseInt(color.argb.slice(2), 16);
      body
        .writeUint16(2)
        .writeUint8((value >>> 16) & 0xff)
        .writeUint8((value >>> 8) & 0xff)
        .writeUint8(value & 0xff)
        .writeUint8(0xff);
    } else if (typeof color.indexed === "number") {
      body.writeUint16(1).writeUint32(color.indexed);
    } else {
      body.writeUint16(0).writeUint32(0);
    }
    body.writeFloat64(stop.position).writeFloat64(color.tint ?? 0);
  }
  const bytes = body.toUint8Array();
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(0x0006)
      .writeUint16(bytes.length + 4)
      .toUint8Array(),
    bytes
  ]);
}

/** The `ExtProp` types of a differential format's colours, as the `DXFN` paints them. */
function dxfColorEntries(
  style: Partial<Style> | undefined
): (readonly [number, Partial<Color> | undefined])[] {
  const fill = style?.fill as { fgColor?: Partial<Color>; bgColor?: Partial<Color> } | undefined;
  const border = style?.border as
    | Partial<Record<Side, { color?: Partial<Color> } | undefined>>
    | undefined;
  return [
    // As `dxfn` states them: a solid differential fill is painted in its background colour.
    [0x04, fill?.fgColor],
    [0x05, fill?.bgColor ?? fill?.fgColor],
    [0x07, border?.top?.color],
    [0x08, border?.bottom?.color],
    [0x09, border?.left?.color],
    [0x0a, border?.right?.color],
    [
      0x0b,
      (style?.border as { diagonal?: { color?: Partial<Color> } } | undefined)?.diagonal?.color
    ],
    [0x0d, style?.font?.color]
  ];
}

function cfPayload(rule: PreparedRule, styles: WrittenStyles): Uint8Array {
  const [first = new Uint8Array(0), second = new Uint8Array(0)] = rule.formulas;
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint8(rule.type)
      .writeUint8(rule.operator)
      .writeUint16(first.length)
      .writeUint16(second.length)
      .toUint8Array(),
    dxfn(rule.style, styles),
    first,
    second
  ]);
}

/**
 * `DXFN`: which parts of the format are present (`ibitAtr*`), which of their fields are left unspecified (the
 * `*Ninch` bits, set by default), then the font, alignment, border, fill and protection blocks that are present, in
 * that order.
 */
/** The length of a `DXFN` that holds its flags and nothing else. */
const DXFN_HEADER_LENGTH = 6;

function dxfn(style: Partial<Style> | undefined, styles: WrittenStyles): Uint8Array {
  refuseDifferentialNumFmtId(style);
  // Every field "not specified": bits 0–21, and `iReadingOrderNinch`, bit 31.
  let flags = 0x803fffff;
  const blocks: Uint8Array[] = [];
  const icv = (color: Partial<Color> | undefined): number | undefined => {
    const rgb = styles.palette.resolve(color);
    return rgb === undefined ? undefined : styles.palette.index(rgb) & 0x7f;
  };
  const font = style?.font;
  if (font !== undefined && Object.keys(font).length > 0) {
    flags |= 1 << 26;
    blocks.push(fontBlock(font, icv(font.color)));
  }
  const alignment = style?.alignment;
  if (alignment !== undefined && Object.keys(alignment).length > 0) {
    flags |= 1 << 27;
    const block = alignmentBlock(alignment);
    flags &= ~block.stated;
    blocks.push(block.bytes);
  }
  const border = style?.border as Partial<Record<Side | "diagonal", unknown>> | undefined;
  if (border !== undefined && Object.keys(border).length > 0) {
    flags |= 1 << 28;
    const sides: readonly [Side, number][] = [
      ["left", 10],
      ["right", 11],
      ["top", 12],
      ["bottom", 13]
    ];
    const edge = (side: Side): { style: number; color: number } => {
      const value = border[side] as { style?: BorderStyle; color?: Partial<Color> } | undefined;
      return {
        style: borderStyleValue(value?.style),
        color: icv(value?.color) ?? 0x40
      };
    };
    for (const [side, bit] of sides) {
      if (border[side] !== undefined) {
        flags &= ~(1 << bit);
      }
    }
    const left = edge("left");
    const right = edge("right");
    const top = edge("top");
    const bottom = edge("bottom");
    // The diagonal is drawn by its two directions, each behind its own `*Ninch`; its line goes with them.
    const diagonal = border.diagonal as
      | { style?: BorderStyle; color?: Partial<Color>; up?: boolean; down?: boolean }
      | undefined;
    if (diagonal?.down !== undefined) {
      flags &= ~(1 << 14);
    }
    if (diagonal?.up !== undefined) {
      flags &= ~(1 << 15);
    }
    blocks.push(
      new BinaryWriter()
        .writeUint32(
          (left.style |
            (right.style << 4) |
            (top.style << 8) |
            (bottom.style << 12) |
            (left.color << 16) |
            (right.color << 23) |
            (diagonal?.down === true ? 1 << 30 : 0) |
            (diagonal?.up === true ? 1 << 31 : 0)) >>>
            0
        )
        .writeUint32(
          (top.color |
            (bottom.color << 7) |
            ((icv(diagonal?.color) ?? 0x40) << 14) |
            (borderStyleValue(diagonal?.style) << 21)) >>>
            0
        )
        .toUint8Array()
    );
  }
  const fill = style?.fill as
    | (Fill & { pattern?: string; fgColor?: Partial<Color>; bgColor?: Partial<Color> })
    | undefined;
  if (fill?.type === "gradient") {
    // A gradient is the `XFExtGradient` of the `CFEx`'s `DXFN12` (`gradientExtension`); here, for Excel 97–2003 and as
    // the fallback, it is solid in its first stop's colour — what Excel writes.
    flags |= 1 << 29;
    flags &= ~((1 << 16) | (1 << 17) | (1 << 18));
    const background = icv(fill.stops?.[0]?.color) ?? 0x41;
    blocks.push(
      new BinaryWriter()
        .writeUint16(1 << 10)
        .writeUint16((0x40 | (background << 7)) & 0x3fff)
        .toUint8Array()
    );
  }
  if (fill !== undefined && fill.type === "pattern") {
    flags |= 1 << 29;
    const pattern = fillPatternValue(fill.pattern ?? "solid") ?? 1;
    // A solid differential fill is painted in its background colour, as XLSX's `<dxf>` states it.
    const background = icv(fill.bgColor ?? fill.fgColor);
    // The foreground only when the model states one: Excel leaves it unspecified for a fill that names only its
    // background, and a reader would otherwise find a colour the rule never had.
    const foreground = icv(fill.fgColor);
    flags &= ~(1 << 16);
    if (foreground !== undefined) {
      flags &= ~(1 << 17);
    }
    if (background !== undefined) {
      flags &= ~(1 << 18);
    }
    blocks.push(
      new BinaryWriter()
        .writeUint16(pattern << 10)
        .writeUint16(((foreground ?? 0x40) | ((background ?? 0x41) << 7)) & 0x3fff)
        .toUint8Array()
    );
  }
  const protection = style?.protection;
  if (protection?.locked !== undefined || protection?.hidden !== undefined) {
    flags |= 1 << 30;
    if (protection.locked !== undefined) {
      flags &= ~(1 << 8);
    }
    if (protection.hidden !== undefined) {
      flags &= ~(1 << 9);
    }
    blocks.push(
      new BinaryWriter()
        .writeUint16(
          (protection.locked === true ? 0x01 : 0) | (protection.hidden === true ? 0x02 : 0)
        )
        .toUint8Array()
    );
  }
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint32(flags >>> 0)
      .writeUint16(0x8002)
      .toUint8Array(),
    ...blocks
  ]);
}

/**
 * `DXFALC` ([MS-XLS] 2.5.74): the fields the alignment states, and the `DXFN` `*Ninch` bits to clear for them —
 * `iReadingOrderNinch` is bit 31, the rest are bits 0–6.
 */
function alignmentBlock(alignment: Partial<Alignment>): { bytes: Uint8Array; stated: number } {
  let stated = 0;
  let bits = 0;
  const horizontal =
    alignment.horizontal === undefined
      ? -1
      : DIFFERENTIAL_HORIZONTAL_ALIGNMENT.indexOf(alignment.horizontal);
  if (horizontal >= 0) {
    stated |= 1 << 0;
    bits |= horizontal;
  }
  const vertical =
    alignment.vertical === undefined
      ? -1
      : DIFFERENTIAL_VERTICAL_ALIGNMENT.indexOf(alignment.vertical);
  if (vertical >= 0) {
    stated |= 1 << 1;
    bits |= vertical << 4;
  }
  if (alignment.wrapText !== undefined) {
    stated |= 1 << 2;
    bits |= alignment.wrapText ? 0x08 : 0;
  }
  const rotation =
    alignment.textRotation === undefined ? undefined : textRotationValue(alignment.textRotation);
  if (rotation !== undefined) {
    stated |= 1 << 3;
    bits |= rotation << 8;
  }
  if (alignment.justifyLastLine !== undefined) {
    stated |= 1 << 4;
    bits |= alignment.justifyLastLine ? 0x80 : 0;
  }
  const indent = alignment.indent;
  if (indent !== undefined && Number.isInteger(indent) && indent >= 0 && indent <= 15) {
    stated |= 1 << 5;
    bits |= indent << 16;
  }
  if (alignment.shrinkToFit !== undefined) {
    stated |= 1 << 6;
    bits |= alignment.shrinkToFit ? 1 << 20 : 0;
  }
  const readingOrder =
    alignment.readingOrder === undefined
      ? -1
      : DIFFERENTIAL_READING_ORDER.indexOf(alignment.readingOrder);
  if (readingOrder >= 0) {
    stated |= 1 << 31;
    bits |= readingOrder << 22;
  }
  const relative = alignment.relativeIndent;
  const relativeIndent =
    relative !== undefined && Number.isInteger(relative) && relative >= -15 && relative <= 15
      ? relative
      : 255;
  return {
    bytes: new BinaryWriter()
      .writeUint32(bits >>> 0)
      .writeInt32(relativeIndent)
      .toUint8Array(),
    stated: stated >>> 0
  };
}

/** `DXFFntD`: 118 bytes; a field the format leaves alone is marked in `tsNinch` / `f*Ninch` or set to −1. */
function fontBlock(font: Partial<Font>, color: number | undefined): Uint8Array {
  const name = font.name ?? "";
  const nameBytes = new Uint8Array(63);
  if (name !== "" && name.length <= 31) {
    nameBytes.set(xlUnicodeStringNoCch(name).subarray(0, 63));
  }
  let ts = 0;
  ts |= font.italic === true ? 0x02 : 0;
  ts |= font.strike === true ? 0x80 : 0;
  const tsNinch = (font.italic === undefined ? 0x02 : 0) | (font.strike === undefined ? 0x80 : 0);
  const underline =
    font.underline === true || font.underline === "single"
      ? 1
      : font.underline === "double"
        ? 2
        : 0;
  const script = font.vertAlign === "superscript" ? 1 : font.vertAlign === "subscript" ? 2 : 0;
  return new BinaryWriter()
    .writeUint8(name !== "" && name.length <= 31 ? name.length : 0)
    .writeBytes(nameBytes)
    .writeInt32(typeof font.size === "number" ? Math.round(font.size * 20) : -1)
    .writeUint32(ts)
    .writeUint16(font.bold === true ? 700 : 400)
    .writeUint16(script)
    .writeUint8(underline)
    .writeUint8(0)
    .writeUint16(0)
    .writeInt32(color ?? -1)
    .writeUint32(0)
    .writeUint32(tsNinch)
    .writeUint32(font.vertAlign === undefined ? 1 : 0)
    .writeUint32(font.underline === undefined ? 1 : 0)
    .writeUint32(font.bold === undefined ? 1 : 0)
    .writeUint32(0)
    .writeInt32(-1)
    .writeInt32(-1)
    .writeUint16(1)
    .toUint8Array();
}

function styleColors(style: Partial<Style> | undefined): Partial<Color>[] {
  const out: (Partial<Color> | undefined)[] = [style?.font?.color];
  const fill = style?.fill as { fgColor?: Partial<Color>; bgColor?: Partial<Color> } | undefined;
  out.push(fill?.fgColor, fill?.bgColor);
  const border = style?.border as
    | Record<string, { color?: Partial<Color> } | undefined>
    | undefined;
  for (const side of ["left", "right", "top", "bottom", "diagonal"]) {
    out.push(border?.[side]?.color);
  }
  // A gradient's `DXFN` is painted solid in its first stop's colour (see `dxfn`).
  if (style?.fill?.type === "gradient") {
    out.push(style.fill.stops?.[0]?.color);
  }
  return out.filter((color): color is Partial<Color> => color !== undefined);
}

function ref8(range: BiffRange): Uint8Array {
  return new BinaryWriter()
    .writeUint16(range.firstRow)
    .writeUint16(range.lastRow)
    .writeUint16(range.firstColumn)
    .writeUint16(range.lastColumn)
    .toUint8Array();
}
