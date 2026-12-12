import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import type { Cfvo, IconSetTypes } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { CfvoXform } from "@excel/xlsx/xform/sheet/cf/cfvo-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface IconSetModel {
  iconSet?: IconSetTypes;
  reverse?: boolean;
  showValue?: boolean;
  cfvo: Cfvo[];
}

const MODELLED = new Set(["iconSet", "reverse", "showValue"]);

class IconSetXform extends CompositeXform<IconSetModel> {
  cfvoXform: CfvoXform;

  constructor() {
    super();

    this.map = {
      cfvo: (this.cfvoXform = new CfvoXform())
    };
  }

  get tag(): string {
    return "iconSet";
  }

  render(xmlStream: XmlSink, model: IconSetModel): void {
    xmlStream.openNode(
      this.tag,
      addKeptAttributes(
        {
          // `CT_IconSet`'s default is `3TrafficLights1`; `3TrafficLights` names no icon set.
          iconSet: BaseXform.toStringAttribute(model.iconSet, "3TrafficLights1"),
          reverse: BaseXform.toBoolAttribute(model.reverse, false),
          showValue: BaseXform.toBoolAttribute(model.showValue, true)
        },
        model,
        "iconSet"
      )
    );

    model.cfvo.forEach(cfvo => {
      this.cfvoXform.render(xmlStream, cfvo);
    });

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag): IconSetModel {
    return withKeptAttributes(
      {
        iconSet: BaseXform.toStringValue(attributes.iconSet, "3TrafficLights1") as IconSetTypes,
        reverse: BaseXform.toBoolValue(attributes.reverse),
        showValue: BaseXform.toBoolValue(attributes.showValue),
        cfvo: []
      },
      "iconSet",
      // `percent` is kept as read.
      keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.iconSet)
    );
  }

  onParserClose(_name: string, _parser: BaseXform): void {
    // The only child xform is `cfvo`; append its precisely-typed model.
    this.model!.cfvo.push(this.cfvoXform.model!);
  }
}

export { IconSetXform };
