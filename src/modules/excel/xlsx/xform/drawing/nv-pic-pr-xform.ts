import { mergeKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { CNvPicPrXform } from "@excel/xlsx/xform/drawing/c-nv-pic-pr-xform";
import { CNvPrXform } from "@excel/xlsx/xform/drawing/c-nv-pr-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

class NvPicPrXform extends BaseXform {
  declare public map: Record<string, BaseXform>;
  declare public parser?: BaseXform;

  constructor() {
    super();

    this.map = {
      "xdr:cNvPr": new CNvPrXform(),
      "xdr:cNvPicPr": new CNvPicPrXform()
    };
  }

  get tag(): string {
    return "xdr:nvPicPr";
  }

  render(xmlStream: XmlSink, model?: unknown): void {
    xmlStream.openNode(this.tag);
    this.map["xdr:cNvPr"].render(xmlStream, model);
    this.map["xdr:cNvPicPr"].render(xmlStream, model);
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    switch (node.name) {
      case this.tag:
        this.reset();
        break;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText(): void {}

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        this.model = mergeKeptAttributes(
          { ...this.map["xdr:cNvPr"].model },
          this.map["xdr:cNvPr"].model,
          this.map["xdr:cNvPicPr"].model
        );
        this.map["xdr:cNvPicPr"].reset();
        return false;
      default:
        return true;
    }
  }
}

export { NvPicPrXform };
