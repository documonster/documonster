import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { CfRuleExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform";
import { ConditionalFormattingExtXform } from "@excel/xlsx/xform/sheet/cf-ext/conditional-formatting-ext-xform";

class ConditionalFormattingsExtXform extends CompositeXform {
  cfXform: ConditionalFormattingExtXform;

  constructor() {
    super();

    this.map = {
      "x14:conditionalFormatting": (this.cfXform = new ConditionalFormattingExtXform())
    };
  }

  get tag() {
    return "x14:conditionalFormattings";
  }

  hasContent(model) {
    if (model.hasExtContent === undefined) {
      model.hasExtContent = model.some(cf => cf.rules.some(CfRuleExtXform.isExt));
    }
    return model.hasExtContent;
  }

  /**
   * Give every rule that needs an `x14` section the id that pairs its two halves. One the rule already has is kept;
   * one it lacks is numbered in the sheet's order — `{00000000-0001-0000-0000-000000000001}` and on, the pattern
   * Excel numbers its own with — so the same workbook is written the same way every time. A random id made each save
   * of an unchanged workbook a different file.
   */
  prepare(model) {
    const taken = new Set(model.flatMap(cf => cf.rules.map(rule => rule.x14Id).filter(Boolean)));
    let next = 0;
    const nextId = () => {
      let id;
      do {
        next++;
        id = `{00000000-0001-0000-0000-${next.toString(16).toUpperCase().padStart(12, "0")}}`;
      } while (taken.has(id));
      taken.add(id);
      return id;
    };
    model.forEach(cf => {
      cf.rules.forEach(rule => {
        if (CfRuleExtXform.isExt(rule) && !rule.x14Id) {
          rule.x14Id = nextId();
        }
      });
      this.cfXform.prepare(cf);
    });
  }

  render(xmlStream, model) {
    if (this.hasContent(model)) {
      xmlStream.openNode(this.tag);
      model.forEach(cf => this.cfXform.render(xmlStream, cf));
      xmlStream.closeNode();
    }
  }

  createNewModel() {
    return [];
  }

  onParserClose(name, parser) {
    // model is array of conditional formatting objects
    this.model.push(parser.model);
  }
}

export { ConditionalFormattingsExtXform };
