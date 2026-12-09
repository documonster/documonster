import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

/** `CT_AnchorClientData`'s defaults: an object moves with the sheet's protection and prints with it. */
const DEFAULTS = { fLocksWithSheet: "true", fPrintsWithSheet: "true" };
const NONE: ReadonlySet<string> = new Set();

/**
 * `<xdr:clientData>`, the anchor's last child: whether the object locks and prints with the sheet. The model has no
 * field for either, so what a file says is kept as read (`@excel/core/kept-attributes`) and written back.
 */
class ClientDataXform extends BaseXform<object | undefined> {
  get tag(): string {
    return "xdr:clientData";
  }

  render(xmlStream: XmlSink, holder?: unknown): void {
    xmlStream.leafNode(this.tag, keptAttributesOf(holder, "clientData"));
  }

  parseOpen(node: ParseOpenTag): boolean {
    this.model = withKeptAttributes(
      {},
      "clientData",
      keepAttributes(node.attributes, NONE, DEFAULTS)
    );
    return true;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { ClientDataXform };
