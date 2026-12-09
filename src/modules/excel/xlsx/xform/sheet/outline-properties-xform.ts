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

function isDefined(attr: unknown): boolean {
  return typeof attr !== "undefined";
}

/** What an `<outlinePr>`'s model holds; the rest — `applyStyles`, `showOutlineSymbols` — is kept as read. */
const MODELLED = new Set(["summaryBelow", "summaryRight"]);

interface OutlinePropertiesModel {
  summaryBelow?: boolean;
  summaryRight?: boolean;
}

class OutlinePropertiesXform extends BaseXform {
  get tag(): string {
    return "outlinePr";
  }

  render(xmlStream: XmlSink, model?: OutlinePropertiesModel): boolean {
    if (
      model &&
      (isDefined(model.summaryBelow) ||
        isDefined(model.summaryRight) ||
        hasKeptAttributes(model, "outlinePr"))
    ) {
      xmlStream.leafNode(
        this.tag,
        addKeptAttributes(
          {
            summaryBelow: isDefined(model.summaryBelow) ? Number(model.summaryBelow) : undefined,
            summaryRight: isDefined(model.summaryRight) ? Number(model.summaryRight) : undefined
          },
          model,
          "outlinePr"
        )
      );
      return true;
    }
    return false;
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === this.tag) {
      this.model = {
        // Both are `xsd:boolean` and default to true, so only `false` says anything a file without them does not.
        summaryBelow: parseXsdBoolean(node.attributes.summaryBelow) === false ? false : undefined,
        summaryRight: parseXsdBoolean(node.attributes.summaryRight) === false ? false : undefined
      };
      withKeptAttributes(
        this.model,
        "outlinePr",
        keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.outlinePr)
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

export { OutlinePropertiesXform };
