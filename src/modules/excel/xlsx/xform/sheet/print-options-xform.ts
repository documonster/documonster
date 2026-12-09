import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

function booleanToXml(model: boolean): string | undefined {
  return model ? "1" : undefined;
}

/** What a `<printOptions>`'s model holds; the rest — `gridLinesSet` — is kept as read. */
const MODELLED = new Set(["headings", "gridLines", "horizontalCentered", "verticalCentered"]);

interface PrintOptionsModel {
  showRowColHeaders: boolean;
  showGridLines: boolean;
  horizontalCentered: boolean;
  verticalCentered: boolean;
}

class PrintOptionsXform extends BaseXform {
  get tag(): string {
    return "printOptions";
  }

  render(xmlStream: XmlSink, model?: PrintOptionsModel): void {
    if (model) {
      const attributes = addKeptAttributes(
        {
          headings: booleanToXml(model.showRowColHeaders),
          gridLines: booleanToXml(model.showGridLines),
          horizontalCentered: booleanToXml(model.horizontalCentered),
          verticalCentered: booleanToXml(model.verticalCentered)
        } as Record<string, string | undefined>,
        model,
        "printOptions"
      );
      if (Object.values(attributes).some((value: unknown) => value !== undefined)) {
        xmlStream.leafNode(this.tag, attributes);
      }
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case this.tag:
        this.model = {
          showRowColHeaders: parseXsdBoolean(node.attributes.headings) ?? false,
          showGridLines: parseXsdBoolean(node.attributes.gridLines) ?? false,
          horizontalCentered: parseXsdBoolean(node.attributes.horizontalCentered) ?? false,
          verticalCentered: parseXsdBoolean(node.attributes.verticalCentered) ?? false
        };
        withKeptAttributes(
          this.model,
          "printOptions",
          keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.printOptions)
        );
        return true;
      default:
        return false;
    }
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { PrintOptionsXform };
