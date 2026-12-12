import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { FExtXform } from "@excel/xlsx/xform/sheet/cf-ext/f-ext-xform";

function cfvoNumberOrFormula(text: string): number | string {
  const trimmed = text.trim();
  const number = trimmed === "" ? Number.NaN : Number(trimmed);
  return Number.isFinite(number) ? number : text;
}

const MODELLED = new Set(["type"]);

/**
 * `x14:cfvo` — a threshold, its value or formula as `xm:f`. `gte` is kept under the classic `<cfvo>`'s name, so a
 * threshold reads and writes the same in either element and keeps it when its rule moves between them.
 */
class CfvoExtXform extends CompositeXform {
  fExtXform: FExtXform;

  constructor() {
    super();

    this.map = {
      "xm:f": (this.fExtXform = new FExtXform())
    };
  }

  get tag() {
    return "x14:cfvo";
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, addKeptAttributes({ type: model.type }, model, "cfvo"));
    if (model.value !== undefined) {
      this.fExtXform.render(xmlStream, model.value);
    }
    xmlStream.closeNode();
  }

  createNewModel(node) {
    return withKeptAttributes(
      { type: node.attributes.type },
      "cfvo",
      keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.cfvo)
    );
  }

  onParserClose(name, parser) {
    switch (name) {
      case "xm:f":
        // A number, or a formula — `Settings!$A$1` is what puts a threshold in `x14` — which `parseFloat` turned
        // into `NaN`. Read as the classic `val` is; `xm:f` has already decoded the text.
        this.model.value = parser.model ? cfvoNumberOrFormula(parser.model) : 0;
        break;
    }
  }
}

export { CfvoExtXform };
