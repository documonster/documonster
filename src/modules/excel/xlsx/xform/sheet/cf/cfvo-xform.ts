import type { Cfvo } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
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
  return Number.isFinite(number) ? number : val;
}

class CfvoXform extends BaseXform<Cfvo> {
  get tag(): string {
    return "cfvo";
  }

  render(xmlStream: XmlSink, model?: Cfvo): void {
    xmlStream.leafNode(this.tag, {
      type: model?.type,
      val: model?.value
    });
  }

  parseOpen(node: ParseOpenTag): void {
    this.model = {
      type: node.attributes.type as Cfvo["type"],
      value: cfvoValue(node.attributes.val)
    };
  }

  parseClose(name: string): boolean {
    return name !== this.tag;
  }
}

export { CfvoXform };
