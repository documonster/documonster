import { keptAttributesOf } from "@excel/core/kept-attributes";
import type { Color, ConditionalFormattingRule } from "@excel/types";
import { isFullLengthDatabar, databarLengths } from "@excel/utils/databar-lengths";
import { parseXsdBoolean } from "@utils/xsd-boolean";

function mergeRule<T extends object>(rule: T, extRule: T): void {
  (Object.keys(extRule) as (keyof T)[]).forEach(key => {
    const value = rule[key];
    const extValue = extRule[key];
    if (value === undefined && extValue !== undefined) {
      rule[key] = extValue;
    }
  });
}

/** A CF rule carrying the transient x14Id used to pair classic and ext rules. */
type MergeableCfRule = ConditionalFormattingRule & { x14Id?: string };
type MergeableCf = { ref: string; rules: MergeableCfRule[] };

/**
 * A sheet's conditional formats from its classic records and from the `x14` extension, as one model.
 *
 * Both containers store them in two places — `<conditionalFormatting>` and `x14:conditionalFormattings` in XLSX,
 * `BrtBeginConditionalFormatting` and `BrtBeginConditionalFormatting14` in XLSB — and a data bar is split across
 * both, its halves paired by `x14Id`. A rule with a classic half takes from its `x14` half only what it does not
 * state itself; a rule in `x14` alone is added to the block with its range. Both readers merge here, so a workbook
 * reads the same from either container.
 */
export function mergeConditionalFormattings(
  model: MergeableCf[] | undefined,
  extModel: MergeableCf[] | undefined
): MergeableCf[] | undefined {
  if (!extModel || !extModel.length) {
    return model;
  }
  model ??= [];

  // Blocks by range and pivot scope — a rule of the extension joins the classic block that covers the same cells in
  // the same scope — and classic rules by the GUID their `x14` half names.
  const cfMap = new Map<string, MergeableCf>();
  const ruleMap = new Map<string, MergeableCfRule>();
  model.forEach(cf => {
    if (!cfMap.has(blockKey(cf))) {
      cfMap.set(blockKey(cf), cf);
    }
    cf.rules.forEach(rule => {
      const id = rule.x14Id === undefined ? undefined : parseGuid(rule.x14Id);
      if (id !== undefined && !ruleMap.has(id)) {
        ruleMap.set(id, rule);
      }
    });
  });

  extModel.forEach(extCf => {
    extCf.rules.forEach(extRule => {
      const id = extRule.x14Id === undefined ? undefined : parseGuid(extRule.x14Id);
      const rule = id === undefined ? undefined : ruleMap.get(id);
      if (rule) {
        // Each classic rule takes one half: a second half naming the same GUID is a rule of its own.
        ruleMap.delete(id!);
        // A data bar's thresholds are the extension's when it states them: the classic element cannot say
        // `autoMin` / `autoMax`, and Excel writes `min` / `max` there for them.
        if (rule.type === "dataBar" && (extRule as { cfvo?: unknown[] }).cfvo !== undefined) {
          (rule as { cfvo?: unknown[] }).cfvo = (extRule as { cfvo?: unknown[] }).cfvo;
        }
        if (
          rule.type === "dataBar" &&
          (rule.minLength !== undefined || rule.maxLength !== undefined)
        ) {
          // The classic element stated lengths of its own, and Excel then ignores the `x14` ones.
          const {
            minLength: _min,
            maxLength: _max,
            ...rest
          } = extRule as typeof extRule & {
            minLength?: number;
            maxLength?: number;
          };
          mergeRule(rule, rest as MergeableCfRule);
        } else {
          mergeRule(rule, extRule);
        }
      } else if (extRule.priority === undefined) {
        // The half of a classic rule that is not there — one the reader dropped, or a file's that never had it. A rule
        // with neither a priority nor a classic rule naming its id "MUST be ignored" (MS-XLSX 2.6.27): kept, it came
        // back as a rule of its own, a bar the reader had reported dropped.
      } else if (cfMap.has(blockKey(extCf))) {
        cfMap.get(blockKey(extCf))!.rules.push(extRule);
      } else {
        // A new block, with what the extension's element kept (`pivot`).
        const { rules: _rules, ...block } = extCf;
        const created = { ...block, rules: [extRule] };
        cfMap.set(blockKey(extCf), created);
        model.push(created);
      }
    });
  });

  return model;
}

/**
 * A block's range and pivot scope: two blocks with the same are one collection of rules, as both readers merge them
 * and both writers write them. Blocks on the same cells in different scopes are two.
 */
export function blockKey(block: { readonly ref?: string }): string {
  return `${isPivotBlock(block) ? "pivot" : "cells"} ${block.ref ?? ""}`;
}

/** Whether a block applies to a pivot table: `pivot`, kept as read by both readers (`fPivot` in XLSB). */
export function isPivotBlock(block: object): boolean {
  return parseXsdBoolean(keptAttributesOf(block, "conditionalFormatting")?.pivot) === true;
}

/**
 * An `x14Id` in the one spelling a GUID has — `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`, upper case — or `undefined`
 * when it is not a GUID, or is the nil GUID, which pairs nothing. Ids compare in this form: `ST_Guid` is case
 * insensitive, and XLSB stores the 16 bytes rather than the text.
 */
export function parseGuid(id: string): string | undefined {
  const match = /^\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?$/i.exec(
    id.trim()
  );
  if (match === null || /^[0-]+$/.test(match[1]!)) {
    return undefined;
  }
  return `{${match[1]!.toUpperCase()}}`;
}

/** Icon sets Excel 2007 does not have, which only the `x14` element can name. */
const EXT_ICON_SETS: ReadonlySet<string> = new Set(["3Triangles", "3Stars", "5Boxes", "NoIcons"]);

interface PlacedRule {
  readonly type?: string;
  readonly x14Id?: string;
  readonly custom?: unknown;
  readonly icons?: unknown;
  readonly iconSet?: string;
  readonly formulae?: readonly unknown[];
  readonly cfvo?: readonly { readonly type?: string; readonly value?: unknown }[];
  readonly [key: string]: unknown;
}

/**
 * Where a conditional-formatting rule is written: the classic element alone (`<cfRule>`, `BrtBeginCFRule`), the
 * `x14` extension alone (`x14:cfRule`, `BrtBeginCFRule14`), or — a data bar only — both, its halves paired by GUID.
 * Both writers of both containers ask this, so a rule is never written twice or left out of both, and lands where
 * Excel puts it:
 *
 * - **`x14` alone**: a rule the classic element cannot hold — one whose formula or threshold names a sheet (the
 *   classic `CFParsedFormula` and `CFVOParsedFormula` may not contain a 3D reference, MS-XLSB 2.5.98.6 and 2.5.98.7,
 *   so Excel 2007 could not refer to another sheet at all), and an icon set using an icon Excel 2007 does not have,
 *   or custom icons — and any other rule read from `x14` but a data bar: only a data bar's classic element points
 *   at an `x14` one, so such a rule has an `x14Id` and no classic half.
 * - **Both**: a data bar that has an `x14` half — one read with it (`x14Id`), or one stating something only that half
 *   can hold (see {@link statesX14DataBarSettings}).
 * - **Classic alone**: everything else, an Excel 2007 data bar included. Excel saves a bar it read without an `x14`
 *   half without one, because adding it changes the picture — an axis, a solid negative bar — and so does this.
 *
 * Decided by what the rule states rather than by a flag it carries, so a rule made through the API lands where Excel
 * would put it, and a rule read from either container goes back where it came from.
 */
export type X14Placement = "classic" | "x14" | "both";

export function decideX14Placement(
  rule: PlacedRule,
  namesAnotherSheet: SheetNamePredicate
): X14Placement {
  // Custom icons: the rule's `icons`, which both writers write, or `custom`, which has always asked for the extension.
  const customIcons = rule.custom === true || (Array.isArray(rule.icons) && rule.icons.length > 0);
  if (rule.type === "iconSet" && (customIcons || EXT_ICON_SETS.has(rule.iconSet ?? ""))) {
    return "x14";
  }
  if (namesASheet(rule, namesAnotherSheet)) {
    return "x14";
  }
  if (rule.type === "dataBar") {
    return rule.x14Id !== undefined || statesX14DataBarSettings(rule) ? "both" : "classic";
  }
  return rule.x14Id === undefined ? "classic" : "x14";
}

/** The data-bar settings only the `x14` half holds, by the model's names. Any of them stated asks for the half. */
const X14_DATA_BAR_FIELDS = [
  "border",
  "borderColor",
  "negativeBarColorSameAsPositive",
  "negativeBarBorderColorSameAsPositive",
  "negativeFillColor",
  "negativeBorderColor",
  "axisPosition",
  "axisColor",
  "direction"
] as const;

/**
 * Whether a data bar states a setting only its `x14` half can hold: one of {@link X14_DATA_BAR_FIELDS}, a solid fill
 * (`gradient: false`; the classic bar is always a gradient), the full 0%–100% length (the classic one is 10%–90% at
 * most), or an automatic threshold (`autoMin` / `autoMax`, which the classic element spells `min` / `max`).
 */
export function statesX14DataBarSettings(rule: PlacedRule): boolean {
  if (X14_DATA_BAR_FIELDS.some(field => rule[field] !== undefined) || rule.gradient === false) {
    return true;
  }
  const { min, max } = databarLengths(rule as { minLength?: number; maxLength?: number });
  return (
    isFullLengthDatabar(min, max) ||
    (rule.cfvo ?? []).some(
      threshold => threshold.type === "autoMin" || threshold.type === "autoMax"
    )
  );
}

/** Whether a formula or a threshold of the rule names a sheet. */
function namesASheet(rule: PlacedRule, namesAnotherSheet: SheetNamePredicate): boolean {
  return [...(rule.formulae ?? []), ...(rule.cfvo ?? []).map(threshold => threshold.value)].some(
    formula => typeof formula === "string" && namesAnotherSheet(formula)
  );
}

/**
 * Whether a formula's text names a sheet — `namesAnotherSheet` in `utils/sheet-references.ts`, which parses it. Taken
 * as an argument rather than imported, so the formula parser is loaded only by a writer that has a formula to ask
 * about: the XLSX writer loads it with the rest of its formula checks, behind an `import()` (`verify:treeshake`).
 */
export type SheetNamePredicate = (formula: string) => boolean;

/**
 * Every rule's placement and, for each with an `x14` part, its GUID — decided once per write, in the sheet's order.
 *
 * A rule's own `x14Id` is kept, in {@link parseGuid}'s spelling, unless it would pair the wrong rules. A GUID pairs a
 * classic data bar with its `x14` half, so a bar's must be its own: a bar whose GUID an earlier bar has — a rule read
 * from a file and added again on another range keeps the id it was read with — and a rule of `x14` alone naming a
 * bar's GUID are renumbered. Rules of `x14` alone pair with nothing and keep a GUID they share, as Excel keeps it.
 * A rule with no id, or one that is not a GUID, is numbered `{00000000-0001-0000-0000-000000000001}` and on, the
 * pattern Excel numbers its own with, skipping the ids kept; a random id made each save of an unchanged workbook a
 * different file.
 */
export function planX14(
  blocks: readonly { readonly rules?: readonly object[] }[],
  namesAnotherSheet: SheetNamePredicate
): ReadonlyMap<object, { readonly placement: X14Placement; readonly x14Id?: string }> {
  const placements = new Map<object, X14Placement>();
  for (const block of blocks) {
    for (const rule of block.rules ?? []) {
      placements.set(rule, decideX14Placement(rule as PlacedRule, namesAnotherSheet));
    }
  }
  const statedId = (rule: object) => {
    const stated = (rule as PlacedRule).x14Id;
    return stated === undefined ? undefined : parseGuid(stated);
  };
  const kept = new Map<object, string>();
  const pairing = new Set<string>();
  for (const [rule, placement] of placements) {
    const id = placement === "both" ? statedId(rule) : undefined;
    if (id !== undefined && !pairing.has(id)) {
      pairing.add(id);
      kept.set(rule, id);
    }
  }
  const taken = new Set(pairing);
  for (const [rule, placement] of placements) {
    const id = placement === "x14" ? statedId(rule) : undefined;
    if (id !== undefined && !pairing.has(id)) {
      taken.add(id);
      kept.set(rule, id);
    }
  }
  let next = 0;
  const plan = new Map<object, { placement: X14Placement; x14Id?: string }>();
  for (const [rule, placement] of placements) {
    if (placement === "classic") {
      plan.set(rule, { placement });
      continue;
    }
    let id = kept.get(rule);
    while (id === undefined) {
      next++;
      const candidate = `{00000000-0001-0000-0000-${next.toString(16).toUpperCase().padStart(12, "0")}}`;
      if (!taken.has(candidate)) {
        taken.add(candidate);
        id = candidate;
      }
    }
    plan.set(rule, { placement, x14Id: id });
  }
  return plan;
}

/**
 * A rule's placement as the XLSX writer stamped it on its copy of the rule (`x14Placement`, from {@link planX14}). A
 * rule no plan has seen — an xform rendered on its own — is placed as if none of its formulas named a sheet.
 */
export function x14PlacementOf(rule: PlacedRule): X14Placement {
  const stamped = rule.x14Placement as X14Placement | undefined;
  return stamped ?? decideX14Placement(rule, () => false);
}

/** A colour slot of an Excel 2010 data bar, by the model's name for it. */
export type X14DataBarColorSlot =
  | "color"
  | "borderColor"
  | "negativeFillColor"
  | "negativeBorderColor"
  | "axisColor";

/** Excel's colours for a slot the bar has but the rule gives no colour for — what its UI starts a new bar with. */
const DEFAULT_DATA_BAR_COLORS: Readonly<Partial<Record<X14DataBarColorSlot, Partial<Color>>>> = {
  negativeFillColor: { argb: "FFFF0000" },
  negativeBorderColor: { argb: "FFFF0000" },
  axisColor: { argb: "FF000000" }
};

/**
 * The colours an Excel 2010 data bar carries, in their order — `x14:dataBar`'s children and `BrtBeginDatabar14`'s
 * `BrtColor14`s alike — with the colour each is written with.
 *
 * Each is there exactly when the bar's settings call for it (MS-XLSX 2.6.30, "MUST exist if and only if"; MS-XLSB
 * 2.4.35's flags say the same of the records): the fill only for a bar of its own, whose classic half would otherwise
 * hold it; the border colour with a border; the negative fill unless negative bars take the positive colour; the
 * negative border with a border unless it takes the positive one; the axis colour unless there is no axis. A colour
 * the rule states for a slot the bar does not have is not written — the file would contradict itself — and one the
 * bar has but the rule does not state is Excel's: the bar's own colour for its border, red for the negative ones,
 * black for the axis. So both writers write the same bar, and a read gives back the colour Excel would draw.
 */
export function x14DataBarColors(
  rule: { readonly [key: string]: unknown },
  standalone: boolean
): readonly { readonly slot: X14DataBarColorSlot; readonly color: Partial<Color> }[] {
  const own = (rule.color ?? undefined) as Partial<Color> | undefined;
  const stated = (slot: X14DataBarColorSlot) =>
    (rule[slot] as Partial<Color> | undefined) ?? DEFAULT_DATA_BAR_COLORS[slot] ?? own ?? {};
  const settings = x14DataBarSettings(rule);
  const slots: X14DataBarColorSlot[] = [
    ...(standalone ? (["color"] as const) : []),
    ...(settings.border ? (["borderColor"] as const) : []),
    ...(settings.negativeBarColorSameAsPositive ? [] : (["negativeFillColor"] as const)),
    ...(settings.border && !settings.negativeBarBorderColorSameAsPositive
      ? (["negativeBorderColor"] as const)
      : []),
    ...(settings.axisPosition === "none" ? [] : (["axisColor"] as const))
  ];
  return slots.map(slot => ({ slot, color: slot === "color" ? (own ?? {}) : stated(slot) }));
}

/**
 * A data bar's Excel 2010 switches as both writers write them. A switch the rule states is the rule's; an unstated
 * one is `CT_DataBar`'s default — no border, negative bars in a colour of their own (red, as Excel creates a bar), the
 * negative border in the positive one, an automatic axis — unless the rule gives a colour only the other setting
 * draws: a `borderColor` asks for a border, a `negativeBorderColor` for a negative border of its own. Otherwise such a
 * colour, stated, was never written, and never reported.
 */
export function x14DataBarSettings(rule: { readonly [key: string]: unknown }): {
  readonly border: boolean;
  readonly negativeBarColorSameAsPositive: boolean;
  readonly negativeBarBorderColorSameAsPositive: boolean;
  readonly axisPosition: string;
} {
  const flag = (name: string): boolean | undefined =>
    typeof rule[name] === "boolean" ? (rule[name] as boolean) : undefined;
  return {
    border: flag("border") ?? rule.borderColor !== undefined,
    negativeBarColorSameAsPositive: flag("negativeBarColorSameAsPositive") ?? false,
    negativeBarBorderColorSameAsPositive:
      flag("negativeBarBorderColorSameAsPositive") ?? rule.negativeBorderColor === undefined,
    axisPosition: typeof rule.axisPosition === "string" ? rule.axisPosition : "auto"
  };
}
