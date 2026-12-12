import { textRuleKind } from "@excel/core/conditional-formula";
import { x14PlacementOf } from "@excel/utils/x14-conditional-formats";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { ColorScaleExtXform } from "@excel/xlsx/xform/sheet/cf-ext/color-scale-ext-xform";
import { DatabarExtXform } from "@excel/xlsx/xform/sheet/cf-ext/databar-ext-xform";
import { FExtXform } from "@excel/xlsx/xform/sheet/cf-ext/f-ext-xform";
import { IconSetExtXform } from "@excel/xlsx/xform/sheet/cf-ext/icon-set-ext-xform";
import {
  cfRuleAttributes,
  cfRuleConditionAttributes,
  cfRuleFormulas
} from "@excel/xlsx/xform/sheet/cf/cf-rule-xform";
import { DxfXform } from "@excel/xlsx/xform/style/dxf-xform";
import type { ParseOpenTag } from "@xml/types";

/**
 * `x14:cfRule` — a rule in the worksheet's `<extLst>`.
 *
 * Its content is the classic `<cfRule>`'s, spelled for the extension: the same attributes less `dxfId`, the formulas
 * as `xm:f`, and the format inline as `x14:dxf` rather than an index into `<dxfs>`. Only the data bar and icon set
 * children were read, so every other rule Excel keeps here — an expression referring to another sheet first among
 * them — came back with neither its formula nor its format.
 */
class CfRuleExtXform extends CompositeXform {
  databarXform: DatabarExtXform;
  iconSetXform: IconSetExtXform;
  colorScaleXform: ColorScaleExtXform;
  formulaXform: FExtXform;
  dxfXform: DxfXform;

  constructor() {
    super();

    this.map = {
      "xm:f": (this.formulaXform = new FExtXform()),
      "x14:colorScale": (this.colorScaleXform = new ColorScaleExtXform()),
      "x14:dataBar": (this.databarXform = new DatabarExtXform()),
      "x14:iconSet": (this.iconSetXform = new IconSetExtXform()),
      "x14:dxf": (this.dxfXform = new DxfXform("x14:dxf"))
    };
  }

  get tag() {
    return "x14:cfRule";
  }

  /** Whether the rule has an `x14:cfRule` — see `decideX14Placement` in `utils/x14-conditional-formats.ts`. */
  static isExt(rule) {
    return x14PlacementOf(rule) !== "classic";
  }

  render(xmlStream, model) {
    if (!CfRuleExtXform.isExt(model)) {
      return;
    }

    if (model.type === "dataBar") {
      this.renderDataBar(xmlStream, model);
    } else {
      this.renderRule(xmlStream, model);
    }
  }

  /** A data bar: the `x14` half of a classic one, or — one the classic element cannot hold — a rule of its own. */
  renderDataBar(xmlStream, model) {
    const standalone = x14PlacementOf(model) === "x14";
    xmlStream.openNode(this.tag, {
      type: "dataBar",
      // Only a bar of its own has a priority here; the half of a classic bar has the classic rule's.
      priority: standalone ? model.priority : undefined,
      id: model.x14Id
    });

    this.databarXform.render(xmlStream, model, standalone);

    xmlStream.closeNode();
  }

  /** A rule written in `x14` alone: its condition, its formulas, its graphic and its format, in `CT_CfRule`'s order. */
  renderRule(xmlStream, model) {
    const kind = textRuleKind(model);
    xmlStream.openNode(this.tag, {
      type: kind ?? model.type,
      priority: model.priority,
      stopIfTrue: BaseXform.toBoolAttribute(model.stopIfTrue, false),
      ...cfRuleConditionAttributes(model),
      id: model.x14Id
    });

    cfRuleFormulas(model).forEach(formula => this.formulaXform.render(xmlStream, formula));
    if (model.type === "colorScale") {
      this.colorScaleXform.render(xmlStream, model);
    }
    if (model.type === "iconSet") {
      this.iconSetXform.render(xmlStream, model);
    }
    // Prepared by `ConditionalFormattingsXform.prepare`, with its number format registered in `<numFmts>`.
    if (model.x14Dxf) {
      this.dxfXform.render(xmlStream, model.x14Dxf);
    }

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag) {
    return {
      ...cfRuleAttributes(attributes),
      x14Id: attributes.id
    };
  }

  onParserClose(name, parser) {
    switch (name) {
      case "xm:f":
        this.model.formulae = this.model.formulae ?? [];
        this.model.formulae.push(parser.model);
        break;
      case "x14:dxf":
        this.model.style = parser.model;
        break;
      case "x14:dataBar": {
        // A bar with a priority here has no classic half, so its lengths are the ones stated here — the paired kind's
        // are ignored but for 0% and 100% (see `DatabarExtXform`).
        const { minLength: _min, maxLength: _max, ...bar } = parser.model;
        Object.assign(
          this.model,
          this.model.priority === undefined
            ? parser.model
            : { ...bar, ...this.databarXform.standaloneLengths() }
        );
        break;
      }
      default:
        Object.assign(this.model, parser.model);
        break;
    }
  }
}

export { CfRuleExtXform };
