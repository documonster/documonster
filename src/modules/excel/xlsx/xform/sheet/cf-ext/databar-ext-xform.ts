import {
  DATABAR_MAX_LENGTH,
  DATABAR_MIN_LENGTH,
  databarLengthFields,
  databarLengths,
  isFullLengthDatabar
} from "@excel/utils/databar-lengths";
import { x14DataBarColors, x14DataBarSettings } from "@excel/utils/x14-conditional-formats";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { CfvoExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cfvo-ext-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import type { ParseOpenTag } from "@xml/types";

class DatabarExtXform extends CompositeXform {
  cfvoXform: CfvoExtXform;
  fillColorXform: ColorXform;
  borderColorXform: ColorXform;
  negativeBorderColorXform: ColorXform;
  negativeFillColorXform: ColorXform;
  axisColorXform: ColorXform;

  constructor() {
    super();

    this.map = {
      "x14:cfvo": (this.cfvoXform = new CfvoExtXform()),
      // The positive colour, which a bar of its own states here — one with a classic half states it there, and Excel
      // writes it only on a rule with a priority. Not read, so such a bar lost its colour.
      "x14:fillColor": (this.fillColorXform = new ColorXform("x14:fillColor")),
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

  get tag() {
    return "x14:dataBar";
  }

  /**
   * @param standalone - Whether the bar is one of its own, with no classic half (`decideX14Placement` in `utils/x14-conditional-formats.ts`). Its positive
   *   colour is then here — `fillColor` MUST exist exactly when the rule has a priority ([MS-XLSX] 2.6.29) — and so
   *   is whether the value shows.
   */
  render(xmlStream, model, standalone = false) {
    // Excel repeats the classic element's lengths here, leaving out a default as that element does.
    const { min, max } = databarLengths(model);
    // The switches as both writers resolve them (`x14DataBarSettings`), against `CT_DataBar`'s own defaults ([MS-XLSX]
    // 2.6.30): a negative bar has a colour of its own and the direction follows the sheet unless stated. Written
    // against `true` and `leftToRight` instead, an explicit `true` and `leftToRight` were left out — and read back by
    // Excel as their opposites.
    const settings = x14DataBarSettings(model);
    xmlStream.openNode(this.tag, {
      minLength: BaseXform.toIntAttribute(min, DATABAR_MIN_LENGTH),
      maxLength: BaseXform.toIntAttribute(max, DATABAR_MAX_LENGTH),
      showValue: standalone ? BaseXform.toBoolAttribute(model.showValue, true) : undefined,
      border: BaseXform.toBoolAttribute(settings.border, false),
      gradient: BaseXform.toBoolAttribute(model.gradient, true),
      negativeBarColorSameAsPositive: BaseXform.toBoolAttribute(
        settings.negativeBarColorSameAsPositive,
        false
      ),
      negativeBarBorderColorSameAsPositive: BaseXform.toBoolAttribute(
        settings.negativeBarBorderColorSameAsPositive,
        true
      ),
      axisPosition: BaseXform.toAttribute(model.axisPosition, "auto"),
      direction: BaseXform.toAttribute(model.direction, "context")
    });

    model.cfvo.forEach(cfvo => {
      this.cfvoXform.render(xmlStream, cfvo);
    });

    // `CT_DataBar` ([MS-XLSX] §5.4): cfvo, fillColor, borderColor, negativeFillColor, negativeBorderColor,
    // axisColor — each exactly when the settings call for it (`x14DataBarColors`). The negative fill was written
    // after the negative border, which Excel repairs; and an axis or a border was written with no colour for it.
    const colorXforms = {
      color: this.fillColorXform,
      borderColor: this.borderColorXform,
      negativeFillColor: this.negativeFillColorXform,
      negativeBorderColor: this.negativeBorderColorXform,
      axisColor: this.axisColorXform
    };
    for (const { slot, color } of x14DataBarColors(model, standalone)) {
      colorXforms[slot].render(xmlStream, color);
    }

    xmlStream.closeNode();
  }

  /**
   * The lengths as stated, for a bar with no classic half — whose lengths are these, whatever they are. See
   * {@link standaloneLengths}.
   */
  declare private stated: { min: number; max: number };

  /** A bar of its own's lengths, as the model holds them: a default left out, as the classic element leaves it. */
  standaloneLengths(): { minLength?: number; maxLength?: number } {
    return databarLengthFields(this.stated.min, this.stated.max);
  }

  createNewModel({ attributes }: ParseOpenTag) {
    // Excel takes a bar's lengths from the classic `<dataBar>` and reads these only when they are 0% and 100%, the
    // lengths it states here alone; any others are ignored, as Excel ignores them.
    const min = BaseXform.toIntValue(attributes.minLength, DATABAR_MIN_LENGTH);
    const max = BaseXform.toIntValue(attributes.maxLength, DATABAR_MAX_LENGTH);
    this.stated = { min, max };
    return {
      cfvo: [],
      ...(isFullLengthDatabar(min, max) ? { minLength: min, maxLength: max } : {}),
      border: BaseXform.toBoolValue(attributes.border, false),
      gradient: BaseXform.toBoolValue(attributes.gradient, true),
      // `CT_DataBar`'s defaults ([MS-XLSX] 2.6.29) — see `render`.
      negativeBarColorSameAsPositive: BaseXform.toBoolValue(
        attributes.negativeBarColorSameAsPositive,
        false
      ),
      negativeBarBorderColorSameAsPositive: BaseXform.toBoolValue(
        attributes.negativeBarBorderColorSameAsPositive,
        true
      ),
      // `automatic` is the file's spelling of the model's `auto`.
      axisPosition:
        attributes.axisPosition === "automatic"
          ? "auto"
          : BaseXform.toStringValue(attributes.axisPosition, "auto"),
      direction: BaseXform.toStringValue(attributes.direction, "context"),
      // Only a bar of its own states it here; one with a classic half states it there.
      ...(attributes.showValue === undefined || BaseXform.toBoolValue(attributes.showValue, true)
        ? {}
        : { showValue: false })
    };
  }

  onParserClose(name, parser) {
    const [, prop] = name.split(":");
    switch (prop) {
      case "cfvo":
        this.model.cfvo.push(parser.model);
        break;

      case "fillColor":
        this.model.color = parser.model;
        break;

      default:
        this.model[prop] = parser.model;
        break;
    }
  }
}

export { DatabarExtXform };
