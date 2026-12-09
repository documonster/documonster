import type { CheckboxState, FormCheckboxModel } from "@excel/core/form-control";
import { formCheckboxStateFromValue } from "@excel/core/form-control";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { formatXstringAttribute, parseXstring } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";
import { XmlWriter } from "@xml/writer";

/**
 * Control Properties Xform - Generates ctrlProp*.xml for form controls
 *
 * Each form control (checkbox, button, etc.) has an associated ctrlProp file
 * that stores its properties like objectType, checked state, and linked cell.
 */

/** The properties of one control, as `xl/ctrlProps/ctrlPropN.xml` states them. */
interface CtrlPropModel {
  /** `CheckBox`, `Button`, `Drop`, … */
  objectType?: string;
  checked: CheckboxState;
  link?: string;
  noThreeD: boolean;
  /** The part as read, kept for a control this library does not model. */
  xml?: string;
  /** Every attribute of `formControlPr`, for matching the part to the VML shape it describes. */
  attributes?: Record<string, string>;
}

class CtrlPropXform extends BaseXform<FormCheckboxModel> {
  get tag(): string {
    return "formControlPr";
  }

  render(xmlStream: XmlSink, model?: FormCheckboxModel): void {
    const renderModel = (model || this.model)!;

    const attrs: Record<string, string> = {
      xmlns: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
      objectType: "CheckBox",
      lockText: "1"
    };
    // `ST_Checked` is a word, unlike VML's `x:Checked` number: `checked="1"` broke the schema. Excel writes
    // `Checked` or `Mixed` and leaves the default, `Unchecked`, out (a workbook resaved by Excel 16 shows both).
    if (renderModel.checked === "Checked" || renderModel.checked === "Mixed") {
      attrs.checked = renderModel.checked;
    }

    // Add linked cell reference
    if (renderModel.link) {
      // `ST_Formula`, an `ST_Xstring`.
      attrs.fmlaLink = formatXstringAttribute(renderModel.link);
    }

    // Add noThreeD for flat appearance
    if (renderModel.noThreeD) {
      attrs.noThreeD = "1";
    }

    xmlStream.openXml({ version: "1.0", encoding: "UTF-8", standalone: "yes" });
    xmlStream.leafNode(this.tag, attrs);
  }

  /**
   * Generate XML string directly (convenience method)
   * Uses render() internally to ensure consistency
   */
  toXml(model: FormCheckboxModel): string {
    const xmlStream = new XmlWriter();
    this.render(xmlStream, model);
    return xmlStream.xml;
  }

  /** What a parsed `formControlPr` says; read by the worksheet reconcile. */
  parsed?: CtrlPropModel;

  parseOpen(node: ParseOpenTag): boolean {
    // The part's default namespace is x14's, which the read normalises to its `x14:` prefix.
    if (node.name === this.tag || node.name === `x14:${this.tag}`) {
      const { objectType, checked, fmlaLink, noThreeD } = node.attributes;
      this.parsed = {
        objectType,
        checked: formCheckboxStateFromValue(checked),
        ...(fmlaLink ? { link: parseXstring(fmlaLink) } : {}),
        noThreeD: noThreeD === "1" || noThreeD === "true",
        attributes: Object.fromEntries(
          Object.entries(node.attributes).filter(([name]) => !name.startsWith("xmlns"))
        )
      };
    }
    return true;
  }

  parseText(): void {
    // formControlPr carries everything a checkbox needs in attributes.
  }

  parseClose(name: string): boolean {
    return name !== this.tag && name !== `x14:${this.tag}`;
  }
}

export { CtrlPropXform };
export type { CtrlPropModel };
