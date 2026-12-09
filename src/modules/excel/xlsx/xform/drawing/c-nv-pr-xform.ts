import {
  keepAttributes,
  keptAttributesOf,
  mergeKeptAttributes,
  withKeptAttributes
} from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { ExtLstXform } from "@excel/xlsx/xform/drawing/ext-lst-xform";
import { HLinkClickXform } from "@excel/xlsx/xform/drawing/hlink-click-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface CNvPrModel {
  index: number;
}

/** What a picture's `<xdr:cNvPr>` model holds — its `id`, which the writer numbers anew. The rest is kept. */
const MODELLED = new Set(["id"]);
const DEFAULTS = { hidden: "false", descr: "", title: "" };

class CNvPrXform extends BaseXform<CNvPrModel> {
  declare public map: Record<string, BaseXform>;
  declare public parser?: BaseXform;
  declare private cNvPrKept?: Readonly<Record<string, string>>;

  constructor() {
    super();

    this.map = {
      "a:hlinkClick": new HLinkClickXform(),
      "a:extLst": new ExtLstXform()
    };
  }

  get tag(): string {
    return "xdr:cNvPr";
  }

  render(xmlStream: XmlSink, model: CNvPrModel): void {
    // Its name, alternative text, `hidden` and the rest as read; a picture placed through the API is numbered.
    const kept = keptAttributesOf(model, "cNvPr");
    xmlStream.openNode(this.tag, {
      id: model.index,
      ...kept,
      name: kept?.name ?? `Picture ${model.index}`
    });
    this.map["a:hlinkClick"].render(xmlStream, model);
    this.map["a:extLst"].render(xmlStream, model);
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
        this.cNvPrKept = keepAttributes(node.attributes, MODELLED, DEFAULTS) ?? {};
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
        // The hyperlink's model, with what this element and the hyperlink kept; a copy, as the parser is shared.
        this.model = withKeptAttributes(
          mergeKeptAttributes(
            { ...this.map["a:hlinkClick"].model } as CNvPrModel,
            this.map["a:hlinkClick"].model
          ),
          "cNvPr",
          this.cNvPrKept
        );
        return false;
      default:
        return true;
    }
  }
}

export { CNvPrXform };
