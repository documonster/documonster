import {
  addKeptAttributes,
  hasKeptAttributes,
  keepAttributes,
  withKeptAttributes
} from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

/** What a `<pageSetUpPr>`'s model holds; the rest — `autoPageBreaks` — is kept as read. */
const MODELLED = new Set(["fitToPage"]);

interface PageSetupPropertiesModel {
  fitToPage: boolean;
}

class PageSetupPropertiesXform extends BaseXform {
  get tag(): string {
    return "pageSetUpPr";
  }

  render(xmlStream: XmlSink, model?: PageSetupPropertiesModel): boolean {
    if (model && (model.fitToPage || hasKeptAttributes(model, "pageSetUpPr"))) {
      xmlStream.leafNode(
        this.tag,
        addKeptAttributes({ fitToPage: model.fitToPage ? "1" : undefined }, model, "pageSetUpPr")
      );
      return true;
    }
    return false;
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === this.tag) {
      this.model = {
        fitToPage: parseXsdBoolean(node.attributes.fitToPage) ?? false
      };
      withKeptAttributes(
        this.model,
        "pageSetUpPr",
        keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.pageSetUpPr)
      );
      return true;
    }
    return false;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { PageSetupPropertiesXform };
