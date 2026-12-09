import { BaseXform } from "@excel/xlsx/xform/base-xform";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

type UnderlineType = boolean | "single" | "double" | "singleAccounting" | "doubleAccounting";

class UnderlineXform extends BaseXform {
  static Attributes: Record<string, XmlAttributes> = {
    single: {},
    double: { val: "double" },
    // Stated so a differential format can take an underline away; a cell's font with none simply has none.
    none: { val: "none" },
    singleAccounting: { val: "singleAccounting" },
    doubleAccounting: { val: "doubleAccounting" }
  };

  constructor(model?: UnderlineType) {
    super();
    this.model = model;
  }

  get tag(): string {
    return "u";
  }

  render(xmlStream: XmlSink, model?: UnderlineType): void {
    model = model || this.model;

    if (model === true) {
      xmlStream.leafNode("u");
    } else {
      const attr = UnderlineXform.Attributes[model as string];
      if (attr) {
        xmlStream.leafNode("u", attr);
      }
    }
  }

  parseOpen(node: ParseOpenTag): void {
    if (node.name === "u") {
      // `single` is the default: `<u/>` and `<u val="single"/>` are one underline, read as one.
      const val = node.attributes.val;
      this.model = val === undefined || val === "single" ? true : val;
    }
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { UnderlineXform };
