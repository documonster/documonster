import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { parseXsdBoolean, parseXsdUnsignedInt } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

export interface PageBreakModel {
  id: number;
  max: number;
  man: number;
  min?: number;
  pt?: number;
}

/** An `xsd:unsignedInt`, or the attribute's text when it is not one, for the worksheet reader to set aside. */
function unsignedOrText(value: string): number {
  return parseXsdUnsignedInt(value) ?? (value as unknown as number);
}

/** An `xsd:boolean` as the model's `1`/`0`, or the attribute's text when it is not one. */
function flagOrText(value: string): number {
  const flag = parseXsdBoolean(value);
  return flag === undefined ? (value as unknown as number) : flag ? 1 : 0;
}

/**
 * Xform for individual page break (brk element)
 * Used by both RowBreaksXform and ColBreaksXform
 */
class PageBreaksXform extends BaseXform<PageBreakModel> {
  get tag(): string {
    return "brk";
  }

  render(xmlStream: XmlSink, model?: PageBreakModel): void {
    if (!model) {
      return;
    }
    // Named rather than passed through: a break read from a file may carry the values the reader set aside beside
    // its fields, which are not attributes.
    xmlStream.leafNode("brk", {
      id: model.id,
      max: model.max,
      min: model.min,
      man: model.man,
      pt: model.pt
    });
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === "brk") {
      // Every attribute of `CT_Break` is optional: `id`, `min` and `max` are `xsd:unsignedInt` defaulting to 0, and
      // `man` and `pt` are `xsd:boolean` defaulting to false. An absent `max`, or `man="true"`, used to read as `NaN`,
      // which no attribute can hold, so the next XLSX save threw (#276). A value outside those types is kept as
      // its text, which the worksheet reader sets aside (`sheet-settings-checks`) so it is written back as read.
      const { id, max, man, min, pt } = node.attributes;
      this.model = {
        id: id === undefined ? 0 : unsignedOrText(id),
        max: max === undefined ? 0 : unsignedOrText(max),
        man: man === undefined ? 0 : flagOrText(man)
      };
      if (min !== undefined) {
        this.model.min = unsignedOrText(min);
      }
      // Kept only when set, so a break that is not a pivot table's reads as one built through the API does.
      if (pt !== undefined && parseXsdBoolean(pt) !== false) {
        this.model.pt = flagOrText(pt);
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

export { PageBreaksXform };
