import type { Color, Cfvo } from "@excel/types";
import {
  DATABAR_MAX_LENGTH,
  DATABAR_MIN_LENGTH,
  databarLengthFields,
  databarLengths,
  isFullLengthDatabar
} from "@excel/utils/databar-lengths";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CompositeXform } from "@excel/xlsx/xform/composite-xform";
import { CfvoXform } from "@excel/xlsx/xform/sheet/cf/cfvo-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface DatabarModel {
  cfvo: Cfvo[];
  color?: Partial<Color>;
  minLength?: number;
  maxLength?: number;
  showValue?: boolean;
}

function classicThreshold(cfvo: Cfvo): Cfvo {
  return cfvo.type === "autoMin"
    ? { ...cfvo, type: "min" }
    : cfvo.type === "autoMax"
      ? { ...cfvo, type: "max" }
      : cfvo;
}

class DatabarXform extends CompositeXform<DatabarModel> {
  cfvoXform: CfvoXform;
  colorXform: ColorXform;

  constructor() {
    super();

    this.map = {
      cfvo: (this.cfvoXform = new CfvoXform()),
      color: (this.colorXform = new ColorXform())
    };
  }

  get tag(): string {
    return "dataBar";
  }

  render(xmlStream: XmlSink, model: DatabarModel): void {
    // A 0–100% bar is stated in the `x14` part alone, as Excel states it; any other lengths go here too.
    const { min, max } = databarLengths(model);
    const full = isFullLengthDatabar(min, max);
    xmlStream.openNode(this.tag, {
      minLength: full ? undefined : BaseXform.toIntAttribute(min, DATABAR_MIN_LENGTH),
      maxLength: full ? undefined : BaseXform.toIntAttribute(max, DATABAR_MAX_LENGTH),
      showValue: BaseXform.toBoolAttribute(model.showValue, true)
    });

    // `autoMin` and `autoMax` are the `x14` half's: the classic `ST_CfvoType` has neither, and Excel writes `min` and
    // `max` here for them — a bar naming either has that half (`statesX14DataBarSettings`).
    model.cfvo.forEach(cfvo => {
      this.cfvoXform.render(xmlStream, classicThreshold(cfvo));
    });
    this.colorXform.render(xmlStream, model.color);

    xmlStream.closeNode();
  }

  createNewModel({ attributes }: ParseOpenTag): DatabarModel {
    return {
      cfvo: [],
      ...databarLengthFields(
        BaseXform.toIntValue(attributes.minLength, DATABAR_MIN_LENGTH),
        BaseXform.toIntValue(attributes.maxLength, DATABAR_MAX_LENGTH)
      ),
      ...(attributes.showValue === "0" || attributes.showValue === "false"
        ? { showValue: false }
        : {})
    };
  }

  onParserClose(name: string, parser: BaseXform): void {
    switch (name) {
      case "cfvo":
        this.model!.cfvo.push(parser.model as Cfvo);
        break;
      case "color":
        this.model!.color = parser.model as Partial<Color>;
        break;
    }
  }
}

export { DatabarXform };
