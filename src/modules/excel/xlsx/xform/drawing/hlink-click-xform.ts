import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface HLinkClickModel {
  hyperlinks?: { rId?: string; tooltip?: string };
}

const MODELLED = new Set(["tooltip"]);
const DEFAULTS = {
  invalidUrl: "",
  action: "",
  tgtFrame: "",
  history: "true",
  highlightClick: "false",
  endSnd: "false"
};

class HLinkClickXform extends BaseXform<HLinkClickModel> {
  constructor() {
    super();
    this.model = {};
  }

  get tag(): string {
    return "a:hlinkClick";
  }

  render(xmlStream: XmlSink, model?: HLinkClickModel): void {
    if (!(model?.hyperlinks && model.hyperlinks.rId)) {
      return;
    }
    xmlStream.leafNode(
      this.tag,
      addKeptAttributes(
        {
          "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "r:id": model.hyperlinks.rId,
          tooltip: model.hyperlinks.tooltip
        },
        model,
        "hlinkClick"
      )
    );
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case this.tag:
        this.model = withKeptAttributes(
          { hyperlinks: { rId: node.attributes["r:id"], tooltip: node.attributes.tooltip } },
          // `history`, `highlightClick`, `endSnd`, `action`, … are kept as read.
          "hlinkClick",
          keepAttributes(node.attributes, MODELLED, DEFAULTS)
        );
        return true;
      default:
        return true;
    }
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { HLinkClickXform };
