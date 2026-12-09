import { isInternalLink } from "@excel/core/hyperlink";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { formatXstringAttribute, parseXstring } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface HyperlinkModel {
  address: string;
  rId?: string;
  tooltip?: string;
  /**
   * The destination: `#` and a location for a place in the workbook, otherwise the external target (the
   * relationship's `Target`).
   */
  target?: string;
  /** The place inside an external target — `r:id` and `location` together. */
  location?: string;
  display?: string;
}

class HyperlinkXform extends BaseXform {
  get tag(): string {
    return "hyperlink";
  }

  render(xmlStream: XmlSink, model: HyperlinkModel): void {
    if (model.target && isInternalLink(model.target)) {
      // Internal link: use location attribute only (no relationship)
      // Strip the leading "#" — OOXML location attribute is without "#"
      xmlStream.leafNode("hyperlink", {
        ref: model.address,
        tooltip: formatXstringAttribute(model.tooltip),
        location: formatXstringAttribute(model.target.slice(1)),
        display: formatXstringAttribute(model.display)
      });
    } else {
      // External link: use r:id relationship reference, and the place inside the destination when there is one.
      xmlStream.leafNode("hyperlink", {
        ref: model.address,
        "r:id": model.rId,
        tooltip: formatXstringAttribute(model.tooltip),
        location: formatXstringAttribute(model.location),
        display: formatXstringAttribute(model.display)
      });
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === "hyperlink") {
      this.model = {
        address: node.attributes.ref,
        rId: node.attributes["r:id"],
        tooltip: parseXstring(node.attributes.tooltip),
        display: parseXstring(node.attributes.display)
      };

      // Internal link: location attribute stores the target without "#"
      // Normalize: always store as "#Location" in the model regardless of
      // whether the source had a leading "#" (our old buggy output) or not
      // (correct OOXML from Excel or the fixed writer).
      if (node.attributes.location) {
        const loc = parseXstring(node.attributes.location)!;
        if (this.model.rId) {
          // With a relationship, the location is a place inside the external target.
          this.model.location = loc.startsWith("#") ? loc.slice(1) : loc;
        } else {
          this.model.target = loc.startsWith("#") ? loc : `#${loc}`;
        }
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

export { HyperlinkXform, isInternalLink };
