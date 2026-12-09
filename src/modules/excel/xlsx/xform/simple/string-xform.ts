import { BaseXform } from "@excel/xlsx/xform/base-xform";
import {
  formatXstringAttribute,
  formatXstringText,
  parseXstring
} from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

interface StringXformOptions {
  tag: string;
  attr?: string;
  attrs?: XmlAttributes;
  /** The value is an `ST_Xstring`, whose `_xHHHH_` escapes are decoded on read and written on write. */
  xstring?: boolean;
}

class StringXform extends BaseXform {
  declare private tag: string;
  declare private attr?: string;
  declare private attrs?: XmlAttributes;
  declare private text: string[];
  declare private xstring: boolean;

  constructor(options: StringXformOptions) {
    super();

    this.tag = options.tag;
    this.attr = options.attr;
    this.attrs = options.attrs;
    this.xstring = options.xstring === true;
    this.text = [];
  }

  render(xmlStream: XmlSink, model?: string): void {
    if (model !== undefined) {
      xmlStream.openNode(this.tag);
      if (this.attrs) {
        xmlStream.addAttributes(this.attrs);
      }
      if (this.attr) {
        xmlStream.addAttribute(this.attr, this.xstring ? formatXstringAttribute(model) : model);
      } else {
        xmlStream.writeText(this.xstring ? formatXstringText(model) : model);
      }
      xmlStream.closeNode();
    }
  }

  parseOpen(node: ParseOpenTag): void {
    if (node.name === this.tag) {
      if (this.attr) {
        const value = node.attributes[this.attr];
        this.model = this.xstring ? parseXstring(value) : value;
      } else {
        this.text = [];
      }
    }
  }

  parseText(text: string): void {
    if (!this.attr) {
      this.text.push(text);
    }
  }

  parseClose(): boolean {
    if (!this.attr) {
      const text = this.text.join("");
      this.model = this.xstring ? parseXstring(text) : text;
    }
    return false;
  }
}

export { StringXform };
