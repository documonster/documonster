// The derived formulas live in `core/conditional-formula.ts` so the XLSB writer can reach them too — it
// emitted these rules with no formula at all while this one had them, which is a rule that never fires.
import {
  textRuleFormula as getTextFormula,
  textRuleHasSearchString,
  textRuleKind,
  timePeriodRuleFormula as getTimePeriodFormula,
  type TextRuleKind
} from "@excel/core/conditional-formula";
import { x14PlacementOf } from "@excel/utils/x14-conditional-formats";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { ColorScaleXform } from "@excel/xlsx/xform/sheet/cf/color-scale-xform";
import { DatabarXform } from "@excel/xlsx/xform/sheet/cf/databar-xform";
import { ExtLstRefXform } from "@excel/xlsx/xform/sheet/cf/ext-lst-ref-xform";
import { FormulaXform } from "@excel/xlsx/xform/sheet/cf/formula-xform";
import { IconSetXform } from "@excel/xlsx/xform/sheet/cf/icon-set-xform";
import type { ParseOpenTag } from "@xml/types";

function opType(attributes) {
  const { type, operator } = attributes;
  switch (type) {
    case "containsText":
    case "containsBlanks":
    case "notContainsBlanks":
    case "containsErrors":
    case "notContainsErrors":
      return {
        type: "containsText",
        operator: type
      };

    default:
      // `notContainsText`, `beginsWith` and `endsWith` keep the XLSX spelling — type and operator attribute —
      // which is the shape readers have always returned for them (see `ContainsTextRuleType`).
      return { type, operator };
  }
}

/** CT_CfRule's `operator` attribute for a text condition: only the four with a search string have one. */
export const TEXT_OPERATOR_ATTRIBUTE: Partial<Record<TextRuleKind, string>> = {
  containsText: "containsText",
  notContainsText: "notContains",
  beginsWith: "beginsWith",
  endsWith: "endsWith"
};

/**
 * The condition a rule's attributes state, as the model holds it.
 *
 * `CT_CfRule` in the `x14` namespace has the classic element's attributes, less `dxfId` — its format is a child — so
 * both readers take them from here and a rule reads the same from either.
 */
export function cfRuleAttributes(attributes: ParseOpenTag["attributes"]) {
  return {
    ...opType(attributes),
    priority: BaseXform.toIntValue(attributes.priority),
    ...(attributes.stopIfTrue === undefined
      ? {}
      : { stopIfTrue: BaseXform.toBoolValue(attributes.stopIfTrue) }),
    timePeriod: attributes.timePeriod,
    percent: BaseXform.toBoolValue(attributes.percent),
    bottom: BaseXform.toBoolValue(attributes.bottom),
    rank: BaseXform.toIntValue(attributes.rank),
    aboveAverage: BaseXform.toBoolValue(attributes.aboveAverage),
    // Three attributes this did not read, so a text rule came back without its search string and an average
    // rule without `equalAverage` or `stdDev`. Added only when the markup has them, so a rule without them has
    // exactly the fields it always had.
    ...(attributes.text === undefined ? {} : { text: attributes.text }),
    ...(attributes.equalAverage === undefined
      ? {}
      : { equalAverage: BaseXform.toBoolValue(attributes.equalAverage) }),
    ...(attributes.stdDev === undefined ? {} : { stdDev: BaseXform.toIntValue(attributes.stdDev) })
  };
}

/** The rule types this writer knows. Another is written nowhere, as before. */
const RENDERED_TYPES: ReadonlySet<string> = new Set([
  "expression",
  "cellIs",
  "top10",
  "aboveAverage",
  "dataBar",
  "colorScale",
  "iconSet",
  "uniqueValues",
  "duplicateValues",
  "timePeriod",
  "containsText",
  "notContainsText",
  "beginsWith",
  "endsWith",
  "containsBlanks",
  "notContainsBlanks",
  "containsErrors",
  "notContainsErrors"
]);

/** The rules that draw a picture — a bar, a colour, an icon — rather than apply a format. */
const GRAPHICAL_TYPES: ReadonlySet<string> = new Set(["dataBar", "colorScale", "iconSet"]);

/** The rules whose condition is their attributes alone — no formula, no picture — written as an empty element. */
const LEAF_TYPES: ReadonlySet<string> = new Set([
  "top10",
  "aboveAverage",
  "uniqueValues",
  "duplicateValues"
]);

/**
 * The attributes stating a rule's condition, for the rule types that have each — the classic `<cfRule>`'s and the
 * `x14:cfRule`'s alike, so the two cannot write one condition two ways.
 */
export function cfRuleConditionAttributes(model): Record<string, unknown> {
  const kind = textRuleKind(model);
  if (kind !== undefined) {
    // Per ECMA-376 (CT_CfRule / ST_ConditionalFormattingOperator), only the four conditions with a search string
    // carry an `operator` attribute, and each has its own value — `notContainsText` is `notContains`. The blank and
    // error tests never take one: `type="containsBlanks" operator="containsBlanks"` names an operator that is not
    // in the enumeration, and strict readers reject the whole worksheet for it.
    return {
      operator: TEXT_OPERATOR_ATTRIBUTE[kind],
      // **The search string itself.** CT_CfRule carries it on `text`; the formula written with it is the
      // *evaluation* of the rule, not its statement, and Excel reads the attribute rather than the formula.
      // Omitting it made Excel discard the rule outright — converting a workbook written here to XLSB kept
      // four of five rules and dropped this one.
      text: textRuleHasSearchString(kind) ? model.text : undefined
    };
  }
  switch (model.type) {
    case "cellIs":
      return { operator: model.operator };
    case "top10":
      return {
        percent: BaseXform.toBoolAttribute(model.percent, false),
        bottom: BaseXform.toBoolAttribute(model.bottom, false),
        rank: BaseXform.toIntValue(model.rank, 10)
      };
    case "aboveAverage":
      return {
        // Written whenever the model states it, `true` included: CT_CfRule defaults the attribute to true, but a
        // model that says so explicitly reads back the same way rather than as `undefined`.
        aboveAverage: BaseXform.toBoolAttribute(model.aboveAverage),
        equalAverage: BaseXform.toBoolAttribute(model.equalAverage, false),
        stdDev: model.stdDev
      };
    case "timePeriod":
      return { timePeriod: model.timePeriod };
    default:
      return {};
  }
}

/** A rule's formulas: what it states, or what its condition derives — for either element. */
export function cfRuleFormulas(model): string[] {
  if (textRuleKind(model) !== undefined) {
    const formula = getTextFormula(model);
    return formula ? [formula] : [];
  }
  switch (model.type) {
    case "expression":
      return model.formulae?.length ? [model.formulae[0]] : [];
    case "cellIs":
      return model.formulae ?? [];
    case "timePeriod": {
      const formula = getTimePeriodFormula(model);
      return formula ? [formula] : [];
    }
    default:
      return [];
  }
}

class CfRuleXform extends CompositeXform {
  databarXform: DatabarXform;
  extLstRefXform: ExtLstRefXform;
  formulaXform: FormulaXform;
  colorScaleXform: ColorScaleXform;
  iconSetXform: IconSetXform;

  constructor() {
    super();

    this.map = {
      dataBar: (this.databarXform = new DatabarXform()),
      extLst: (this.extLstRefXform = new ExtLstRefXform()),
      formula: (this.formulaXform = new FormulaXform()),
      colorScale: (this.colorScaleXform = new ColorScaleXform()),
      iconSet: (this.iconSetXform = new IconSetXform())
    };
  }

  get tag() {
    return "cfRule";
  }

  /** Whether the rule has a classic `<cfRule>` — see `decideX14Placement` in `utils/x14-conditional-formats.ts`. */
  static isPrimitive(rule) {
    return x14PlacementOf(rule) !== "x14";
  }

  render(xmlStream, model) {
    // The text family in either spelling — `{ type: "beginsWith" }` or `{ type: "containsText", operator:
    // "beginsWith" }`. Only the second was rendered; the first wrote nothing at all.
    const type = textRuleKind(model) ?? model.type;
    if (!RENDERED_TYPES.has(type)) {
      return;
    }
    const graphical = GRAPHICAL_TYPES.has(type);
    const formulas = cfRuleFormulas(model);
    const attributes = {
      type,
      // A graphical rule draws its own picture and has no format.
      dxfId: graphical ? undefined : model.dxfId,
      priority: model.priority,
      stopIfTrue: BaseXform.toBoolAttribute(model.stopIfTrue, false),
      ...cfRuleConditionAttributes(model)
    };
    if (LEAF_TYPES.has(type)) {
      xmlStream.leafNode(this.tag, attributes);
      return;
    }
    xmlStream.openNode(this.tag, attributes);
    formulas.forEach(formula => this.formulaXform.render(xmlStream, formula));
    if (type === "dataBar") {
      this.databarXform.render(xmlStream, model);
      this.extLstRefXform.render(xmlStream, model);
    } else if (type === "colorScale") {
      this.colorScaleXform.render(xmlStream, model);
    } else if (type === "iconSet") {
      this.iconSetXform.render(xmlStream, model);
    }
    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag) {
    return {
      ...cfRuleAttributes(attributes),
      dxfId: BaseXform.toIntValue(attributes.dxfId)
    };
  }

  onParserClose(name, parser) {
    switch (name) {
      case "dataBar":
      case "extLst":
      case "colorScale":
      case "iconSet":
        // merge parser model with ours
        Object.assign(this.model, parser.model);
        break;

      case "formula":
        // except - formula is a string and appends to formulae
        this.model.formulae = this.model.formulae ?? [];
        this.model.formulae.push(parser.model);
        break;
    }
  }
}

export { CfRuleXform };
