import { missingRuleFormula } from "@excel/core/conditional-formula";
import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { CfRuleExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform";
import { SqrefExtXform } from "@excel/xlsx/xform/sheet/cf-ext/sqref-ext-xform";
import type { ParseOpenTag } from "@xml/types";

const NONE: ReadonlySet<string> = new Set();

class ConditionalFormattingExtXform extends CompositeXform {
  sqRef: SqrefExtXform;
  cfRule: CfRuleExtXform;

  constructor() {
    super();

    this.map = {
      "xm:sqref": (this.sqRef = new SqrefExtXform()),
      "x14:cfRule": (this.cfRule = new CfRuleExtXform())
    };
  }

  get tag() {
    return "x14:conditionalFormatting";
  }

  /**
   * The rules written here. One that states its condition only through formulas and has none is left out, as the
   * classic writer leaves it out, and the package writer reports it (see `missingRuleFormula`).
   */
  static writtenRules(model) {
    return model.rules.filter(
      rule => CfRuleExtXform.isExt(rule) && missingRuleFormula(rule) === undefined
    );
  }

  render(xmlStream, model) {
    const rules = ConditionalFormattingExtXform.writtenRules(model);
    if (rules.length === 0) {
      return;
    }

    // `pivot` is the block's, as on `<conditionalFormatting>` — kept from either element under the same name.
    xmlStream.openNode(this.tag, {
      ...addKeptAttributes({}, model, "conditionalFormatting"),
      "xmlns:xm": "http://schemas.microsoft.com/office/excel/2006/main"
    });

    rules.forEach(rule => {
      // A derived formula is written relative to the range's top-left cell, as the classic writer writes it.
      rule.ref = model.ref;
      this.cfRule.render(xmlStream, rule);
    });

    // for some odd reason, Excel needs the <xm:sqref> node to be after the rules
    this.sqRef.render(xmlStream, model.ref);

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag) {
    // `pivot` — the block applies to a pivot table — kept as the classic element keeps it. Not read, so an `x14`
    // block scoped to a pivot table came back as one scoped to its cells.
    return withKeptAttributes(
      { rules: [] },
      "conditionalFormatting",
      keepAttributes(attributes, NONE, KEPT_ATTRIBUTE_DEFAULTS.conditionalFormatting)
    );
  }

  onParserClose(name, parser) {
    switch (name) {
      case "xm:sqref":
        this.model.ref = parser.model;
        break;

      case "x14:cfRule":
        this.model.rules.push(parser.model);
        break;
    }
  }
}

export { ConditionalFormattingExtXform };
