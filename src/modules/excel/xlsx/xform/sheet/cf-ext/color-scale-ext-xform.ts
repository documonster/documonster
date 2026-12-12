import type { Cfvo, Color } from "@excel/types";
import type { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { CfvoExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cfvo-ext-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface ColorScaleModel {
  cfvo: Cfvo[];
  color: Partial<Color>[];
}

/** `x14:colorScale`: the classic `<colorScale>` with thresholds that may be formulas (`x14:cfvo` / `xm:f`). */
class ColorScaleExtXform extends CompositeXform<ColorScaleModel> {
  cfvoXform: CfvoExtXform;
  colorXform: ColorXform;

  constructor() {
    super();

    this.map = {
      "x14:cfvo": (this.cfvoXform = new CfvoExtXform()),
      "x14:color": (this.colorXform = new ColorXform("x14:color"))
    };
  }

  get tag(): string {
    return "x14:colorScale";
  }

  render(xmlStream: XmlSink, model: ColorScaleModel): void {
    xmlStream.openNode(this.tag);
    (model.cfvo ?? []).forEach(cfvo => this.cfvoXform.render(xmlStream, cfvo));
    (model.color ?? []).forEach(color => this.colorXform.render(xmlStream, color));
    xmlStream.closeNode();
  }

  createNewModel(_node?: ParseOpenTag): ColorScaleModel {
    return { cfvo: [], color: [] };
  }

  onParserClose(name: string, parser: BaseXform): void {
    if (name === "x14:color") {
      this.model!.color.push(parser.model as Partial<Color>);
    } else {
      this.model!.cfvo.push(parser.model as Cfvo);
    }
  }
}

export { ColorScaleExtXform };
