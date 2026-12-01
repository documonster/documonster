import {
  DATABAR_MAX_LENGTH,
  DATABAR_MIN_LENGTH,
  databarLengths,
  isFullLengthDatabar
} from "@excel/utils/databar-lengths";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { CfvoExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cfvo-ext-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import type { ParseOpenTag } from "@xml/types";

class DatabarExtXform extends CompositeXform {
  cfvoXform: CfvoExtXform;
  borderColorXform: ColorXform;
  negativeBorderColorXform: ColorXform;
  negativeFillColorXform: ColorXform;
  axisColorXform: ColorXform;

  constructor() {
    super();

    this.map = {
      "x14:cfvo": (this.cfvoXform = new CfvoExtXform()),
      "x14:borderColor": (this.borderColorXform = new ColorXform("x14:borderColor")),
      "x14:negativeBorderColor": (this.negativeBorderColorXform = new ColorXform(
        "x14:negativeBorderColor"
      )),
      "x14:negativeFillColor": (this.negativeFillColorXform = new ColorXform(
        "x14:negativeFillColor"
      )),
      "x14:axisColor": (this.axisColorXform = new ColorXform("x14:axisColor"))
    };
  }

  static isExt(_rule) {
    // All data bars require an ext section for proper rendering in modern Excel
    // (Excel 2010+). Without the ext section, data bars may not display or Excel
    // may show a repair dialog. The ext section carries additional formatting
    // attributes (minLength, maxLength, border, gradient, axis, etc.) that the
    // primary <dataBar> element does not support.
    return true;
  }

  get tag() {
    return "x14:dataBar";
  }

  render(xmlStream, model) {
    // Excel repeats the classic element's lengths here, leaving out a default as that element does.
    const { min, max } = databarLengths(model);
    xmlStream.openNode(this.tag, {
      minLength: BaseXform.toIntAttribute(min, DATABAR_MIN_LENGTH),
      maxLength: BaseXform.toIntAttribute(max, DATABAR_MAX_LENGTH),
      border: BaseXform.toBoolAttribute(model.border, false),
      gradient: BaseXform.toBoolAttribute(model.gradient, true),
      negativeBarColorSameAsPositive: BaseXform.toBoolAttribute(
        model.negativeBarColorSameAsPositive,
        true
      ),
      negativeBarBorderColorSameAsPositive: BaseXform.toBoolAttribute(
        model.negativeBarBorderColorSameAsPositive,
        true
      ),
      axisPosition: BaseXform.toAttribute(model.axisPosition, "auto"),
      direction: BaseXform.toAttribute(model.direction, "leftToRight")
    });

    model.cfvo.forEach(cfvo => {
      this.cfvoXform.render(xmlStream, cfvo);
    });

    // `CT_DataBar` ([MS-XLSX] §5.4): cfvo, fillColor, borderColor, negativeFillColor, negativeBorderColor,
    // axisColor. The negative fill was written after the negative border, which Excel repairs.
    this.borderColorXform.render(xmlStream, model.borderColor);
    this.negativeFillColorXform.render(xmlStream, model.negativeFillColor);
    this.negativeBorderColorXform.render(xmlStream, model.negativeBorderColor);
    this.axisColorXform.render(xmlStream, model.axisColor);

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag) {
    // Excel takes a bar's lengths from the classic `<dataBar>` and reads these only when they are 0% and 100%, the
    // lengths it states here alone; any others are ignored, as Excel ignores them.
    const min = BaseXform.toIntValue(attributes.minLength, DATABAR_MIN_LENGTH);
    const max = BaseXform.toIntValue(attributes.maxLength, DATABAR_MAX_LENGTH);
    return {
      cfvo: [],
      ...(isFullLengthDatabar(min, max) ? { minLength: min, maxLength: max } : {}),
      border: BaseXform.toBoolValue(attributes.border, false),
      gradient: BaseXform.toBoolValue(attributes.gradient, true),
      negativeBarColorSameAsPositive: BaseXform.toBoolValue(
        attributes.negativeBarColorSameAsPositive,
        true
      ),
      negativeBarBorderColorSameAsPositive: BaseXform.toBoolValue(
        attributes.negativeBarBorderColorSameAsPositive,
        true
      ),
      axisPosition: BaseXform.toStringValue(attributes.axisPosition, "auto"),
      direction: BaseXform.toStringValue(attributes.direction, "leftToRight")
    };
  }

  onParserClose(name, parser) {
    const [, prop] = name.split(":");
    switch (prop) {
      case "cfvo":
        this.model.cfvo.push(parser.model);
        break;

      default:
        this.model[prop] = parser.model;
        break;
    }
  }
}

export { DatabarExtXform };
