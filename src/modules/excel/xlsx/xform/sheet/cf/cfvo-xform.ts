import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import type { Cfvo } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { formatXstringAttribute, parseXstring } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

/**
 * A threshold's `val` is `ST_Xstring`: a number for most types, but a formula (`$A$1`, `AVERAGE(A:A)`) for a
 * `formula` threshold — and Excel accepts a formula for `num`/`percent`/`percentile` too. Parsing every value
 * as a float turned each formula into `NaN`; only a value that is a number is read as one.
 */
function cfvoValue(val: string | undefined): number | string | undefined {
  if (val === undefined) {
    return undefined;
  }
  const trimmed = val.trim();
  const number = trimmed === "" ? Number.NaN : Number(trimmed);
  // Otherwise a formula, an `ST_Xstring` whose `_xHHHH_` escapes are decoded.
  return Number.isFinite(number) ? number : parseXstring(val);
}

const MODELLED = new Set(["type", "val"]);

class CfvoXform extends BaseXform<Cfvo> {
  get tag(): string {
    return "cfvo";
  }

  render(xmlStream: XmlSink, model?: Cfvo): void {
    xmlStream.leafNode(
      this.tag,
      addKeptAttributes(
        { type: model?.type, val: formatXstringAttribute(model?.value) },
        model,
        "cfvo"
      )
    );
  }

  parseOpen(node: ParseOpenTag): void {
    this.model = withKeptAttributes(
      { type: node.attributes.type as Cfvo["type"], value: cfvoValue(node.attributes.val) },
      "cfvo",
      // `gte` — whether a threshold includes its own value — is kept as read.
      keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.cfvo)
    );
  }

  parseClose(name: string): boolean {
    return name !== this.tag;
  }
}

export { CfvoXform };
