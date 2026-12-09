import { missingRuleFormula } from "@excel/core/conditional-formula";
import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import type { ConditionalFormattingOptions, ConditionalFormattingRule } from "@excel/types";
import type { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { CfRuleXform } from "@excel/xlsx/xform/sheet/cf/cf-rule-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

const MODELLED = new Set(["sqref"]);

class ConditionalFormattingXform extends CompositeXform<ConditionalFormattingOptions> {
  constructor() {
    super();

    this.map = {
      cfRule: new CfRuleXform()
    };
  }

  get tag(): string {
    return "conditionalFormatting";
  }

  render(xmlStream: XmlSink, model: ConditionalFormattingOptions): void {
    // A rule that states its condition only through formulas and has none is left out rather than written as a
    // `<cfRule>` that tests nothing; the package writer reports it (see `missingRuleFormula`).
    const rules = model.rules.filter(
      rule => CfRuleXform.isPrimitive(rule) && missingRuleFormula(rule) === undefined
    );
    // A `<conditionalFormatting>` needs at least one rule.
    if (rules.length === 0) {
      return;
    }

    xmlStream.openNode(
      this.tag,
      addKeptAttributes({ sqref: model.ref }, model, "conditionalFormatting")
    );

    rules.forEach(rule => {
      (rule as ConditionalFormattingRule & { ref?: string }).ref = model.ref;
      this.map!.cfRule.render(xmlStream, rule);
    });

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag): ConditionalFormattingOptions {
    return withKeptAttributes(
      { ref: attributes.sqref, rules: [] },
      "conditionalFormatting",
      // `pivot` is kept as read.
      keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.conditionalFormatting)
    );
  }

  onParserClose(name: string, parser: BaseXform): void {
    this.model!.rules.push(parser.model as ConditionalFormattingRule);
  }
}

export { ConditionalFormattingXform };
