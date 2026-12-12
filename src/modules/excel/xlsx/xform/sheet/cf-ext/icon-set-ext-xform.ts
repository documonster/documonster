import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { CfIconExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cf-icon-ext-xform";
import { CfvoExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cfvo-ext-xform";
import type { ParseOpenTag } from "@xml/types";

const MODELLED = new Set(["iconSet", "reverse", "showValue", "custom"]);

class IconSetExtXform extends CompositeXform {
  cfvoXform: CfvoExtXform;
  cfIconXform: CfIconExtXform;

  constructor() {
    super();

    this.map = {
      "x14:cfvo": (this.cfvoXform = new CfvoExtXform()),
      "x14:cfIcon": (this.cfIconXform = new CfIconExtXform())
    };
  }

  get tag() {
    return "x14:iconSet";
  }

  render(xmlStream, model) {
    // `percent` is kept under the classic `<iconSet>`'s name, as `gte` is on a threshold.
    xmlStream.openNode(
      this.tag,
      addKeptAttributes(
        {
          iconSet: BaseXform.toStringAttribute(model.iconSet),
          reverse: BaseXform.toBoolAttribute(model.reverse, false),
          showValue: BaseXform.toBoolAttribute(model.showValue, true),
          custom: BaseXform.toBoolAttribute(model.icons, false)
        },
        model,
        "iconSet"
      )
    );

    model.cfvo.forEach(cfvo => {
      this.cfvoXform.render(xmlStream, cfvo);
    });

    if (model.icons) {
      // An icon's `iconId` is its index in the set it names, as read — not its slot in this rule — and the rule's own
      // icons are not edited to write it. Only an icon that states none takes its slot.
      model.icons.forEach((icon, i) => {
        this.cfIconXform.render(xmlStream, { ...icon, iconId: icon.iconId ?? i });
      });
    }

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag) {
    return withKeptAttributes(
      {
        cfvo: [],
        // `CT_IconSet`'s default ([MS-XLSX] 2.6.47): `3TrafficLights` names no icon set.
        iconSet: BaseXform.toStringValue(attributes.iconSet, "3TrafficLights1"),
        reverse: BaseXform.toBoolValue(attributes.reverse, false),
        showValue: BaseXform.toBoolValue(attributes.showValue, true)
      },
      "iconSet",
      keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.iconSet)
    );
  }

  onParserClose(name, parser) {
    const [, prop] = name.split(":");
    switch (prop) {
      case "cfvo":
        this.model.cfvo.push(parser.model);
        break;

      case "cfIcon":
        if (!this.model.icons) {
          this.model.icons = [];
        }
        this.model.icons.push(parser.model);
        break;

      default:
        this.model[prop] = parser.model;
        break;
    }
  }
}

export { IconSetExtXform };
