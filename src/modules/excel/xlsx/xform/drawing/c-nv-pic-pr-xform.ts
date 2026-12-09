import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

const NONE: ReadonlySet<string> = new Set();
/** `CT_NonVisualPictureProperties`' default, and `CT_PictureLocking`'s: every lock off. */
const PICTURE_DEFAULTS = { preferRelativeResize: "true" };
const LOCK_DEFAULTS = Object.fromEntries(
  [
    "noGrp",
    "noSelect",
    "noRot",
    "noChangeAspect",
    "noMove",
    "noResize",
    "noEditPoints",
    "noAdjustHandles",
    "noChangeArrowheads",
    "noChangeShapeType",
    "noCrop"
  ].map(lock => [lock, "false"])
);

/**
 * `<xdr:cNvPicPr>` and its `<a:picLocks>`. The model has no field for either's attributes, so what a file says is
 * kept as read (`@excel/core/kept-attributes`); a picture placed through the API keeps its aspect ratio, as Excel's do.
 */
class CNvPicPrXform extends BaseXform {
  get tag(): string {
    return "xdr:cNvPicPr";
  }

  render(xmlStream: XmlSink, holder?: unknown): void {
    xmlStream.openNode(this.tag, keptAttributesOf(holder, "cNvPicPr"));
    // A picture read with no `<a:picLocks>` has none; one placed through the API keeps its aspect, as Excel's do.
    const locks = keptAttributesOf(holder, "picLocks");
    if (locks !== undefined || keptAttributesOf(holder, "cNvPicPr") === undefined) {
      xmlStream.leafNode("a:picLocks", locks ?? { noChangeAspect: "1" });
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case this.tag:
        this.model = withKeptAttributes(
          {},
          "cNvPicPr",
          keepAttributes(node.attributes, NONE, PICTURE_DEFAULTS) ?? {}
        );
        return true;
      case "a:picLocks":
        withKeptAttributes(
          this.model!,
          "picLocks",
          keepAttributes(node.attributes, NONE, LOCK_DEFAULTS) ?? {}
        );
        return true;
      default:
        return true;
    }
  }

  parseText(): void {}

  parseClose(name: string): boolean {
    switch (name) {
      case this.tag:
        return false;
      default:
        // unprocessed internal nodes
        return true;
    }
  }
}

export { CNvPicPrXform };
