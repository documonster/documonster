import type { Color } from "@excel/types";
import { opaqueArgb } from "@excel/utils/argb";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { parseXsdFloat } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

// Color encapsulates translation from color model to/from xlsx
class ColorXform extends BaseXform<Partial<Color>> {
  declare private name: string;

  constructor(name?: string) {
    super();

    // this.name controls the xm node name
    this.name = name ?? "color";
  }

  get tag(): string {
    return this.name;
  }

  render(xmlStream: XmlSink, model?: Partial<Color>): boolean {
    if (model) {
      xmlStream.openNode(this.name);
      if (model.argb) {
        xmlStream.addAttribute("rgb", opaqueArgb(model.argb));
      } else if (model.theme !== undefined) {
        xmlStream.addAttribute("theme", model.theme);
        if (model.tint !== undefined) {
          xmlStream.addAttribute("tint", model.tint);
        }
      } else if (model.indexed !== undefined) {
        xmlStream.addAttribute("indexed", model.indexed);
      } else {
        xmlStream.addAttribute("auto", "1");
      }
      xmlStream.closeNode();
      return true;
    }
    return false;
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === this.name) {
      if (node.attributes.rgb) {
        this.model = { argb: node.attributes.rgb };
      } else if (node.attributes.theme) {
        this.model = { theme: parseInt(node.attributes.theme, 10) };
        // `tint` defaults to 0, which is no tint: a file that spells it out says what one that leaves it out does.
        const tint = parseXsdFloat(node.attributes.tint);
        if (tint !== undefined && tint !== 0) {
          this.model.tint = tint;
        }
      } else if (node.attributes.indexed) {
        this.model = { indexed: parseInt(node.attributes.indexed, 10) };
      } else {
        this.model = undefined;
      }
      return true;
    }
    return false;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { ColorXform };
