/**
 * Conditional formatting in the `x14` extension: the records Excel keeps among a sheet's future records.
 *
 * ```text
 * BrtFRTBegin
 *   BrtBeginConditionalFormattings
 *     BrtBeginConditionalFormatting14   FRTHeader (the range, as an FRTSqref), ccf, fPivot
 *       BrtBeginCFRule14                FRTHeader (the formulas), iType … flags, cbFmla1..3, unused, guid, fGuid,
 *                                       strParam
 *         BrtBeginDXFs BrtDXF BrtEndDXFs   the rule's format, each payload led by an FRTBlank
 *         BrtBeginColorScale14 | BrtBeginDatabar14 | BrtBeginIconSet14
 *           BrtCFVO14 …  BrtColor14 …  BrtCFIcon …
 *         BrtEnd…14
 *       BrtEndCFRule14
 *     BrtEndConditionalFormatting14
 *   BrtEndConditionalFormattings
 * BrtFRTEnd
 * ```
 *
 * It is the XLSB form of XLSX's `x14:conditionalFormattings`, and holds the same two kinds of rule:
 *
 * - **A rule of its own** (`iPri` > 0): what the classic records cannot hold — a formula naming another sheet, a
 *   threshold naming one, a custom icon set, an icon set Excel 2007 did not have.
 * - **The `x14` half of a classic data bar** (`iPri` -1): the settings Excel 2010 added, paired with its classic
 *   `BrtBeginCFRule` by the GUID a `BrtCFRuleExt` inside that rule states.
 *
 * Both are read into the shape the XLSX reader gives the same rule, and merged with the classic rules by
 * `mergeConditionalFormattings` as the XLSX reader merges them — so a workbook reads the same from either container.
 * None of it was read: the wrapper's contents were skipped, and every rule in it was lost with nothing reported.
 *
 * Layouts are MS-XLSB's (2.4.24, 2.4.35, 2.4.44, 2.4.92, 2.4.332, 2.4.333, 2.4.335, 2.4.338), checked against Excel's
 * own files; two details are not in the specification and come from those files: the differential format sits inside
 * the rule, and `strParam` is absent when the rule has no search string.
 */
import { withKeptAttributes } from "@excel/core/kept-attributes";
import { XlsbParseError } from "@excel/errors";
import type { Cfvo, Color, Style } from "@excel/types";
import {
  databarLengthFields,
  databarLengths,
  isFullLengthDatabar
} from "@excel/utils/databar-lengths";
import type { ColorResolver } from "@excel/utils/workbook-colors";
import {
  isPivotBlock,
  x14DataBarColors,
  x14DataBarSettings,
  type X14DataBarColorSlot,
  type X14Placement
} from "@excel/utils/x14-conditional-formats";
import {
  encodeNullableWideString,
  rangeReference,
  readNullableWideString,
  XlsbReader,
  type BiffRange
} from "@excel/xlsb/binary";
import { encodeColor, readColor } from "@excel/xlsb/color";
import {
  CF_TEMPLATE,
  CF_TYPE,
  cfRuleFromFields,
  encodeGuid,
  encodeRuleCondition,
  encodeThreshold,
  mergeByRange,
  NO_DXF,
  readCfRuleFields,
  ruleFormulaText,
  sqrefRanges,
  thresholdFormula,
  type CfLoss,
  type ReadConditionalFormatting,
  type RuleCondition,
  type SheetCfRule,
  type SheetConditionalFormatting,
  withThresholdGte
} from "@excel/xlsb/conditional-format";
import { encodeDxf } from "@excel/xlsb/dxf";
import { formulaTablesCheckpoint, type PtgContext } from "@excel/xlsb/formula/ptg";
import { encodeFrtHeader, frtProductVersion, readFrtHeader } from "@excel/xlsb/frt-header";
import { record, type Emitted } from "@excel/xlsb/write/emit";
import { builtinNumberFormatId } from "@excel/xlsx/defaultnumformats";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/**
 * A block with its `fPivot` as the XLSX readers hold `pivot`: kept on the block (`conditionalFormatting`), and only
 * when set, its default being off.
 */
export function withPivot<T extends object>(block: T, pivot: boolean): T {
  return pivot ? withKeptAttributes(block, "conditionalFormatting", { pivot: "1" }) : block;
}

/** `KPISets14` (MS-XLSB 2.5.87): `KPISets` and the three sets Excel 2010 added. */
const ICON_SET_14: ReadonlyMap<number, string> = new Map([
  [0xffffffff, "NoIcons"],
  [0x00, "3Arrows"],
  [0x01, "3ArrowsGray"],
  [0x02, "3Flags"],
  [0x03, "3TrafficLights1"],
  [0x04, "3TrafficLights2"],
  [0x05, "3Signs"],
  [0x06, "3Symbols"],
  [0x07, "3Symbols2"],
  [0x08, "4Arrows"],
  [0x09, "4ArrowsGray"],
  [0x0a, "4RedToBlack"],
  [0x0b, "4Rating"],
  [0x0c, "4TrafficLights"],
  [0x0d, "5Arrows"],
  [0x0e, "5ArrowsGray"],
  [0x0f, "5Rating"],
  [0x10, "5Quarters"],
  [0x11, "3Stars"],
  [0x12, "3Triangles"],
  [0x13, "5Boxes"]
]);

/** `CFVOType14` (MS-XLSB 2.5.20), by the model's spelling — XLSX's `ST_CfvoType` in the `x14` namespace. */
const CFVO_TYPE_14: Readonly<Record<number, Cfvo["type"]>> = {
  1: "num",
  2: "min",
  3: "max",
  4: "percent",
  5: "percentile",
  7: "formula",
  8: "autoMin",
  9: "autoMax"
} as Readonly<Record<number, Cfvo["type"]>>;

/** `bAxisPosType` and `bDirection` of a `BrtBeginDatabar14`, in the model's spelling. */
const AXIS_POSITION = ["auto", "middle", "none"] as const;
const DIRECTION = ["context", "leftToRight", "rightToLeft"] as const;

/** A rule read from `x14`, with what the reader still has to resolve. */
export type SheetCfRule14 = SheetCfRule & {
  x14Id?: string;
  /** The rule's own `BrtDXF`, its `FRTBlank` removed — resolved against the styles part by the package reader. */
  inlineDxf?: Uint8Array;
};

/**
 * A GUID as XLSX writes an `x14Id`: `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`, upper case, its first three fields
 * little-endian (MS-DTYP 2.3.4). Excel's `{3F2A0C11-0000-4000-8000-0000000000B1}` is stored `110c2a3f 0000 0040 8000…`.
 */
export function formatGuid(bytes: Uint8Array): string {
  const hex = (from: number, to: number, reverse: boolean): string => {
    const part = Array.from(bytes.subarray(from, to));
    return (reverse ? part.reverse() : part)
      .map(byte => byte.toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  };
  return `{${hex(0, 4, true)}-${hex(4, 6, true)}-${hex(6, 8, true)}-${hex(8, 10, false)}-${hex(10, 16, false)}}`;
}

/**
 * Read a `BrtBeginConditionalFormatting14`: its range, from the `FRTHeader`'s one `FRTSqref`. Throws when the record
 * does not decode, so the reader can report the block it could not read.
 */
export function readConditionalFormatting14(
  payload: Uint8Array,
  part: string
): ReadConditionalFormatting {
  const reader = new XlsbReader(payload, 0, part);
  const ranges: readonly BiffRange[] =
    readFrtHeader(reader, "BrtBeginConditionalFormatting14").sqrefs[0] ?? [];
  reader.readUint32(); // ccf
  const pivot = reader.readUint32() !== 0;
  if (ranges.length === 0) {
    throw new XlsbParseError(part, "BrtBeginConditionalFormatting14 applies to no range");
  }
  return withPivot({ ref: ranges.map(range => rangeReference(range)).join(" "), rules: [] }, pivot);
}

/**
 * Read a `BrtBeginCFRule14` into the model's rule shape, as {@link readCfRule} reads a `BrtBeginCFRule`: the same
 * fields, with the formulas in the `FRTHeader` and the rule's GUID as its `x14Id`.
 *
 * @throws XlsbParseError when a formula the rule depends on cannot be decoded.
 */
export function readCfRule14(
  payload: Uint8Array,
  part: string,
  context: PtgContext,
  ref: string | undefined
): SheetCfRule14 | undefined {
  const reader = new XlsbReader(payload, 0, part);
  const { formulas } = readFrtHeader(reader, "BrtBeginCFRule14");
  const fields = readCfRuleFields(reader);
  // cbFmla1..3 say which formula slot each of the `FRTHeader`'s formulas fills; the formulas themselves are there.
  reader.readUint32();
  reader.readUint32();
  reader.readUint32();
  reader.readUint32(); // unused1
  const guid = reader.readBytes(16);
  const hasGuid = reader.readUint32() !== 0;
  // `strParam`, which Excel leaves out — rather than writing a null string — when there is no search string.
  const text = reader.remaining >= 4 ? readNullableWideString(reader, part) : undefined;
  const rule = cfRuleFromFields({
    ...fields,
    // Its format is the rule's own `BrtDXF`; `dxfId` repeats it as an index into the styles part.
    dxfId: NO_DXF,
    // -1: the `x14` half of a classic data bar, whose priority is the classic rule's.
    priority: fields.priority === -1 ? undefined : fields.priority,
    text,
    formulas: () =>
      formulas
        .filter(formula => formula.rgce.length > 0)
        .map(formula => ruleFormulaText(formula.rgce, formula.extra, part, context, ref))
  }) as SheetCfRule14 | undefined;
  if (rule === undefined) {
    return undefined;
  }
  if (hasGuid) {
    rule.x14Id = formatGuid(guid);
  }
  // The styles part's copy of the format, for a rule whose own `BrtDXF` is missing.
  if (fields.dxfId !== NO_DXF && fields.priority > 0) {
    (rule as { dxfId?: number }).dxfId = fields.dxfId;
  }
  return rule;
}

/** The `x14Id` a `BrtCFRuleExt` gives the classic rule it sits in: its `FRTHeader`, then the GUID. */
export function readCfRuleExt(payload: Uint8Array, part: string): string | undefined {
  const reader = new XlsbReader(payload, 0, part);
  readFrtHeader(reader, "BrtCFRuleExt");
  return reader.remaining < 16 ? undefined : formatGuid(reader.readBytes(16));
}

/**
 * Read a `BrtBeginDatabar14` into the model's data-bar settings — the fields XLSX's `x14:dataBar` states — and the
 * colour slots the `BrtColor14` records after it fill.
 *
 * `standalone` is whether the rule is one of its own (`iPri` > 0) rather than a classic bar's extension: only then is
 * the positive colour here, and the value shown or not.
 */
export function readDatabar14(
  payload: Uint8Array,
  standalone: boolean
):
  | {
      readonly settings: Record<string, unknown>;
      /** Which of the five optional slots each `BrtColor14` after the record fills, in order. */
      readonly colors: readonly X14DataBarColorSlot[];
    }
  | undefined {
  if (payload.length < 11) {
    return undefined;
  }
  const view = new DataView(payload.buffer, payload.byteOffset, payload.byteLength);
  const min = view.getUint8(4);
  const max = view.getUint8(5);
  const showValue = view.getUint8(6) !== 0;
  const direction = DIRECTION[view.getUint8(7)] ?? "context";
  const axisPosition = AXIS_POSITION[view.getUint8(8)] ?? "auto";
  const flags = view.getUint16(9, true);
  const border = (flags & 1) !== 0;
  const gradient = (flags & (1 << 1)) !== 0;
  const customNegativeFill = (flags & (1 << 2)) !== 0;
  const customNegativeBorder = (flags & (1 << 3)) !== 0;
  const settings = {
    // A bar of its own has its lengths here; the classic kind's are read from its classic half but for 0% and 100%,
    // which only this record can state — as `x14:dataBar` reads.
    ...(standalone
      ? databarLengthFields(min, max)
      : isFullLengthDatabar(min, max)
        ? { minLength: min, maxLength: max }
        : {}),
    ...(standalone && !showValue ? { showValue: false } : {}),
    border,
    gradient,
    negativeBarColorSameAsPositive: !customNegativeFill,
    negativeBarBorderColorSameAsPositive: !customNegativeBorder,
    axisPosition,
    direction
  };
  // The colours that follow, by the same rule the writers follow.
  const colors = x14DataBarColors(settings, standalone).map(entry => entry.slot);
  return { settings, colors };
}

/** Read a `BrtBeginIconSet14`: the set, whether its icons are custom, and the two display bits. */
export function readIconSet14(payload: Uint8Array): Record<string, unknown> | undefined {
  if (payload.length < 10) {
    return undefined;
  }
  const view = new DataView(payload.buffer, payload.byteOffset, payload.byteLength);
  const flags = view.getUint16(8, true);
  return {
    iconSet: ICON_SET_14.get(view.getUint32(4, true)) ?? "3TrafficLights1",
    // `fReverse` is ignored for a custom set, whose icons are in the order the `BrtCFIcon`s give them.
    reverse: (flags & 1) === 0 && (flags & (1 << 2)) !== 0,
    showValue: (flags & (1 << 1)) === 0
  };
}

/** Read a `BrtCFIcon`: one icon of a custom set, by its set and its index there. */
export function readCfIcon(
  payload: Uint8Array
): { readonly iconSet: string; readonly iconId: number } | undefined {
  if (payload.length < 12) {
    return undefined;
  }
  const view = new DataView(payload.buffer, payload.byteOffset, payload.byteLength);
  const iconSet = ICON_SET_14.get(view.getUint32(4, true));
  // `NoIcons` takes index -1, and XLSX writes it with `iconId` 0.
  return iconSet === undefined
    ? undefined
    : { iconSet, iconId: Math.max(0, view.getInt32(8, true)) };
}

/**
 * Read a `BrtCFVO14`: a threshold, its formula in the `FRTHeader`. `undefined` when it does not decode — an unknown
 * type, a formula that does not — which the reader reports, with the rule it belongs to.
 */
export function readCfvo14(
  payload: Uint8Array,
  part: string,
  context: PtgContext,
  ref: string | undefined
): Cfvo | undefined {
  const reader = new XlsbReader(payload, 0, part);
  const { formulas } = readFrtHeader(reader, "BrtCFVO14");
  const type = CFVO_TYPE_14[reader.readUint32()];
  if (type === undefined) {
    return undefined;
  }
  if (type === "min" || type === "max" || type === "autoMin" || type === "autoMax") {
    return { type } as Cfvo;
  }
  const number = reader.readFloat64();
  const saveGte = reader.readUint32() !== 0;
  const gte = reader.readUint32() !== 0;
  const formula = formulas[0];
  let threshold: Cfvo;
  if (formula !== undefined && formula.rgce.length > 0) {
    const value = thresholdFormula(formula.rgce, formula.extra, part, context, ref);
    if (value === undefined) {
      return undefined;
    }
    threshold = { type, value } as Cfvo;
  } else {
    threshold = { type, value: number } as Cfvo;
  }
  return withThresholdGte(threshold, saveGte, gte);
}

/** Read a `BrtColor14`: an `FRTBlank`, then a `BrtColor`. */
export function readColor14(payload: Uint8Array, part: string): Partial<Color> | undefined {
  return payload.length < 12 ? undefined : readColor(new XlsbReader(payload, 4, part));
}

// =============================================================================
// Writing
// =============================================================================

/** `KPISets14` by name, for the writer. */
const ICON_SET_14_ID: ReadonlyMap<string, number> = new Map(
  [...ICON_SET_14].map(([id, name]) => [name, id] as const)
);

/** `CFVOType14` by the model's spelling, for the writer. */
const CFVO_TYPE_14_ID: Readonly<Record<string, number>> = Object.fromEntries(
  Object.entries(CFVO_TYPE_14).map(([id, name]) => [name, Number(id)])
);

type RuleRecord = SheetCfRule & {
  readonly x14Id?: string;
  readonly cfvo?: readonly Cfvo[];
  readonly color?: Partial<Color> | readonly Partial<Color>[];
  readonly icons?: readonly { readonly iconSet?: string; readonly iconId?: number }[];
  readonly [key: string]: unknown;
};

/**
 * The sheet's `x14` conditional formatting — `BrtBeginConditionalFormattings` in its wrapper — what could not be
 * written, and the GUID of each classic data bar whose `x14` half was: every rule `planX14` places in `x14`,
 * alone or as a half, in its block. Empty when there are none.
 *
 * Run before the classic records, which name a bar's half only when it was written (`halves`): a bar whose half
 * failed is written as a classic bar alone, rather than as one naming a GUID nothing defines.
 *
 * Laid out as Excel 365 lays it out, record for record (`x14-corpus.node.test.ts` compares the two): a
 * `BrtBeginConditionalFormatting14` per block; per rule its `BrtBeginCFRule14`, its format inline as a
 * `BrtBeginDXFs` of one, and its graphical collection.
 */
export function conditionalFormatting14Records(
  blocks: readonly SheetConditionalFormatting[],
  dxf: {
    readonly indexOf: (style: unknown) => number;
    readonly isLost: (style: unknown) => boolean;
  },
  context: PtgContext,
  priorityOf: (rule: object) => number,
  resolveColor: ColorResolver,
  plan: ReadonlyMap<object, { readonly placement: X14Placement; readonly x14Id?: string }>
): {
  readonly records: readonly Emitted[];
  readonly lost: readonly string[];
  readonly halves: ReadonlyMap<object, string>;
} {
  const body: Emitted[] = [];
  const lost: string[] = [];
  const halves = new Map<object, string>();
  for (const block of mergeByRange(blocks)) {
    const rules = ((block.rules ?? []) as readonly RuleRecord[]).filter(
      rule => (plan.get(rule)?.placement ?? "classic") !== "classic"
    );
    if (rules.length === 0) {
      continue;
    }
    const ranges = sqrefRanges(block.ref);
    if (ranges === undefined) {
      // Reported once, by the classic writer, when the block has classic rules too.
      if (rules.every(rule => plan.get(rule)!.placement === "x14")) {
        lost.push(`conditional formatting on ${block.ref ?? "an unnamed range"}`);
      }
      continue;
    }
    const encoded: Emitted[][] = [];
    for (const rule of rules) {
      const { placement, x14Id } = plan.get(rule)!;
      const half = placement === "both";
      // A rule is written whole or not at all, and one that is not leaves no table entry behind for its formulas.
      const rollback = formulaTablesCheckpoint(context);
      const result = encodeRule14(
        { ...rule, ...(rule.ref === undefined ? { ref: block.ref } : {}) } as RuleRecord,
        x14Id!,
        half,
        dxf,
        context,
        half ? -1 : priorityOf(rule),
        resolveColor
      );
      if ("reason" in result) {
        rollback();
        lost.push(
          half
            ? `conditional formatting data bar on ${block.ref ?? "an unnamed range"}: its Excel 2010 settings (${result.reason})`
            : result.reason
        );
        continue;
      }
      if (!half && rule.style !== undefined && dxf.isLost(rule.style)) {
        lost.push(`conditional formatting format on ${block.ref ?? "an unnamed range"}`);
      }
      if (half) {
        halves.set(rule, x14Id!);
      }
      encoded.push(result.records);
    }
    if (encoded.length === 0) {
      continue;
    }
    body.push(
      record(
        "BrtBeginConditionalFormatting14",
        concatUint8Arrays([
          encodeFrtHeader({ sqrefs: [ranges] }),
          new BinaryWriter()
            .writeUint32(encoded.length)
            .writeUint32(isPivotBlock(block) ? 1 : 0)
            .toUint8Array()
        ])
      ),
      ...encoded.flat(),
      record("BrtEndConditionalFormatting14")
    );
  }
  if (body.length === 0) {
    return { records: [], lost, halves };
  }
  return {
    records: [
      record("BrtFRTBegin", frtProductVersion()),
      record("BrtBeginConditionalFormattings"),
      ...body,
      record("BrtEndConditionalFormattings"),
      record("BrtFRTEnd")
    ],
    lost,
    halves
  };
}

/**
 * One rule's records: `BrtBeginCFRule14`, its format, its graphical collection, `BrtEndCFRule14`.
 *
 * @param half - Whether this is the `x14` half of a classic data bar. Its priority is the classic rule's (`iPri` -1)
 *   and its template 0, as Excel writes it; its `dxfId` is 0 rather than the graphical types' 0xFFFFFFFF, also as
 *   Excel writes it — the half has no condition of its own, so nothing reads either.
 */
function encodeRule14(
  rule: RuleRecord,
  guid: string,
  half: boolean,
  dxf: { readonly indexOf: (style: unknown) => number },
  context: PtgContext,
  priority: number,
  resolveColor: ColorResolver
): { readonly records: Emitted[] } | CfLoss {
  const condition: RuleCondition | CfLoss = half
    ? {
        shape: { type: CF_TYPE.databar, template: 0, param: 0, formulaCount: 0 },
        flags: 0,
        tokens: [],
        graphical: true
      }
    : encodeRuleCondition(rule, context, true);
  if ("reason" in condition) {
    return condition;
  }
  const { shape, flags, tokens, graphical } = condition;
  const head = concatUint8Arrays([
    encodeFrtHeader(tokens.length === 0 ? {} : { formulas: tokens }),
    new BinaryWriter()
      .writeUint32(shape.type)
      .writeUint32(shape.template)
      .writeUint32(half ? 0 : graphical ? NO_DXF : dxf.indexOf(rule.style))
      .writeInt32(priority)
      .writeUint32(shape.param)
      .writeUint32(0)
      .writeUint32(0)
      .writeUint16(flags)
      // Each formula's `cce`, as the specification has it. Excel's own value is sometimes two more (its
      // `A1>Sheet2!$A$1` states 19 for 17 bytes, its `Sheet2!$A$1` 9 for 9); the formulas are in the `FRTHeader`,
      // and nothing reads these but as "present".
      .writeUint32(tokens[0]?.rgce.length ?? 0)
      .writeUint32(tokens[1]?.rgce.length ?? 0)
      .writeUint32(0)
      .writeUint32(0) // unused1
      .toUint8Array(),
    encodeGuid(guid),
    new BinaryWriter().writeUint32(1).toUint8Array(), // fGuid
    // `strParam`: only a text rule has one, and Excel leaves the field out otherwise.
    shape.template === CF_TEMPLATE.containsText
      ? encodeNullableWideString(rule.text)
      : new Uint8Array(0)
  ]);
  const records: Emitted[] = [record("BrtBeginCFRule14", head)];
  const inline = graphical || rule.style === undefined ? undefined : inlineDxf(rule.style);
  if (inline !== undefined) {
    records.push(
      record(
        "BrtBeginDXFs",
        concatUint8Arrays([encodeFrtHeader(), new BinaryWriter().writeUint32(1).toUint8Array()])
      ),
      record("BrtDXF", concatUint8Arrays([encodeFrtHeader(), inline])),
      record("BrtEndDXFs")
    );
  }
  if (graphical) {
    const collection = graphicalCollection14(rule, half, context, resolveColor);
    if ("reason" in collection) {
      return collection;
    }
    records.push(...collection);
  }
  records.push(record("BrtEndCFRule14"));
  return { records };
}

/**
 * A rule's format as the rule holds it, when it can: the styles part's `BrtDXF` for it, which `dxfId` also names.
 *
 * A format with a custom number format is left to `dxfId` alone — the form Excel 2010 writes (MS-XLSB 2.4.24, note 8):
 * that format's identifier is the styles part's to allocate, and a streamed sheet is written before it exists.
 */
function inlineDxf(style: Partial<Style>): Uint8Array | undefined {
  let custom = false;
  const { payload } = encodeDxf(style, code => {
    const id = code === "General" ? 0 : builtinNumberFormatId(code);
    if (id === undefined) {
      custom = true;
      return 0;
    }
    return id;
  });
  return custom ? undefined : payload;
}

/** The graphical collection of an `x14` rule, or why a threshold or an icon cannot be written. */
function graphicalCollection14(
  rule: RuleRecord,
  half: boolean,
  context: PtgContext,
  resolveColor: ColorResolver
): Emitted[] | CfLoss {
  const thresholds = (rule.cfvo ?? []) as readonly Cfvo[];
  const forIconSet = rule.type === "iconSet";
  const cfvo: Emitted[] = [];
  for (const threshold of thresholds) {
    const payload = encodeCfvo14(threshold, forIconSet, context, rule.ref);
    if ("reason" in payload) {
      return payload;
    }
    cfvo.push(record("BrtCFVO14", payload));
  }
  const color14 = (color: Partial<Color> | undefined): Emitted =>
    record("BrtColor14", concatUint8Arrays([encodeFrtHeader(), encodeColor(color, resolveColor)]));
  if (rule.type === "colorScale") {
    const colors = Array.isArray(rule.color)
      ? rule.color
      : rule.color === undefined
        ? []
        : [rule.color];
    return [
      record("BrtBeginColorScale14"),
      ...cfvo,
      ...(colors as readonly Partial<Color>[]).map(color14),
      record("BrtEndColorScale14")
    ];
  }
  if (rule.type === "dataBar") {
    const { min, max } = databarLengths(rule as { minLength?: number; maxLength?: number });
    const settings = x14DataBarSettings(rule);
    const border = settings.border;
    const customNegativeFill = !settings.negativeBarColorSameAsPositive;
    const customNegativeBorder = !settings.negativeBarBorderColorSameAsPositive;
    const axis = Math.max(0, AXIS_POSITION.indexOf((rule.axisPosition ?? "auto") as never));
    const direction = Math.max(0, DIRECTION.indexOf((rule.direction ?? "context") as never));
    const flags =
      (border ? 1 : 0) |
      (rule.gradient === false ? 0 : 1 << 1) |
      (customNegativeFill ? 1 << 2 : 0) |
      (customNegativeBorder ? 1 << 3 : 0);
    const colors = x14DataBarColors(
      { ...rule, color: Array.isArray(rule.color) ? rule.color[0] : rule.color },
      !half
    ).map(entry => entry.color);
    return [
      record(
        "BrtBeginDatabar14",
        concatUint8Arrays([
          encodeFrtHeader(),
          new BinaryWriter()
            .writeUint8(Math.max(0, Math.min(100, min)))
            .writeUint8(Math.max(0, Math.min(100, max)))
            // The half of a classic bar repeats the classic record's, as Excel writes it.
            .writeUint8(rule.showValue === false ? 0 : 1)
            .writeUint8(direction)
            .writeUint8(axis)
            .writeUint16(flags)
            .toUint8Array()
        ])
      ),
      ...cfvo,
      ...colors.map(color14),
      record("BrtEndDatabar14")
    ];
  }
  if (rule.type === "iconSet") {
    const icons = rule.icons ?? [];
    const custom = icons.length > 0;
    // `fCustom` promises one `BrtCFIcon` per threshold.
    if (custom && icons.length !== thresholds.length) {
      return {
        reason: `conditional formatting icon set on ${rule.ref ?? "an unnamed range"}: ${icons.length} custom icon(s) for ${thresholds.length} threshold(s)`
      };
    }
    // Bits 3–6 are `unused`, and Excel leaves whatever it had in them (`0x28`, `0x38`, `0x7e` in its own files); this
    // leaves them clear.
    const flags =
      (custom ? 1 : 0) |
      (rule.showValue === false ? 1 << 1 : 0) |
      (rule.reverse === true ? 1 << 2 : 0);
    return [
      record(
        "BrtBeginIconSet14",
        concatUint8Arrays([
          encodeFrtHeader(),
          new BinaryWriter()
            .writeUint32(ICON_SET_14_ID.get(String(rule.iconSet ?? "3TrafficLights1")) ?? 3)
            .writeUint16(flags)
            .toUint8Array()
        ])
      ),
      ...cfvo,
      ...icons.map((icon, slot) => {
        const set = ICON_SET_14_ID.get(icon.iconSet ?? "") ?? 0xffffffff;
        return record(
          "BrtCFIcon",
          concatUint8Arrays([
            encodeFrtHeader(),
            new BinaryWriter()
              .writeUint32(set)
              // An icon that states no position takes its slot's, as the XLSX writer has it.
              .writeInt32(set === 0xffffffff ? -1 : (icon.iconId ?? slot))
              .toUint8Array()
          ])
        );
      }),
      record("BrtEndIconSet14")
    ];
  }
  return { reason: `conditional formatting rule of type ${JSON.stringify(rule.type)}` };
}

/** `BrtCFVO14`: the threshold's formula in the `FRTHeader`, then `iType`, `numParam`, `fSaveGTE`, `fGTE`, `cbFmla`. */
function encodeCfvo14(
  threshold: Cfvo,
  forIconSet: boolean,
  context: PtgContext,
  ref: string | undefined
): Uint8Array | CfLoss {
  const encoded = encodeThreshold(threshold, context, ref, true);
  if ("reason" in encoded) {
    return encoded;
  }
  const { value, formula, gte } = encoded;
  return concatUint8Arrays([
    encodeFrtHeader(formula === undefined ? {} : { formulas: [formula] }),
    new BinaryWriter()
      .writeUint32(CFVO_TYPE_14_ID[threshold.type] ?? 1)
      .writeFloat64(value)
      .writeUint32(forIconSet ? 1 : 0)
      .writeUint32(forIconSet && gte ? 1 : 0)
      // Here, unlike `BrtBeginCFRule14`, Excel states the formula's `cce` itself.
      .writeUint32(formula?.rgce.length ?? 0)
      .toUint8Array()
  ]);
}
