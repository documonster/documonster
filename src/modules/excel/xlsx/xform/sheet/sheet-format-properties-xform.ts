import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import {
  parseXsdBoolean,
  parseXsdFloatOrText,
  parseXsdIntOrText
} from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

/**
 * What a `<sheetFormatPr>`'s model holds; the rest — `baseColWidth`, `zeroHeight`, `thickTop`, `thickBottom` — is kept
 * as read.
 */
const MODELLED = new Set([
  "defaultRowHeight",
  "outlineLevelRow",
  "outlineLevelCol",
  "defaultColWidth",
  "baseColWidth",
  "customHeight"
]);

interface SheetFormatPropertiesModel {
  defaultRowHeight: number;
  dyDescent?: number;
  outlineLevelRow: number;
  outlineLevelCol: number;
  defaultColWidth?: number;
  baseColWidth?: number;
  customHeight?: boolean;
}

class SheetFormatPropertiesXform extends BaseXform {
  get tag(): string {
    return "sheetFormatPr";
  }

  render(xmlStream: XmlSink, model?: SheetFormatPropertiesModel): void {
    if (model) {
      const attributes: XmlAttributes = {
        defaultRowHeight: model.defaultRowHeight,
        // Only output outlineLevelRow/Col when non-zero (matches Excel behavior)
        outlineLevelRow: model.outlineLevelRow || undefined,
        outlineLevelCol: model.outlineLevelCol || undefined,
        // Only output dyDescent if explicitly set (MS extension, not ECMA-376 standard)
        "x14ac:dyDescent":
          model.dyDescent !== undefined && model.dyDescent !== 0 ? model.dyDescent : undefined
      };
      if (model.baseColWidth !== undefined && model.baseColWidth !== 8) {
        attributes.baseColWidth = model.baseColWidth;
      }
      // Only output defaultColWidth if explicitly set
      if (model.defaultColWidth) {
        attributes.defaultColWidth = model.defaultColWidth;
      }

      // Only output customHeight if it was present in the original file
      if (model.customHeight) {
        attributes.customHeight = "1";
      }

      const all = addKeptAttributes(attributes as Record<string, unknown>, model, "sheetFormatPr");
      if (Object.values(all).some((value: unknown) => value !== undefined)) {
        xmlStream.leafNode("sheetFormatPr", all as XmlAttributes);
      }
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === "sheetFormatPr") {
      // A value that is not a number keeps its text, for the reader to set aside (`sheet-settings-checks`).
      this.model = {
        defaultRowHeight: parseXsdFloatOrText(node.attributes.defaultRowHeight) ?? 0,
        dyDescent: parseXsdFloatOrText(node.attributes["x14ac:dyDescent"]),
        outlineLevelRow: parseXsdIntOrText(node.attributes.outlineLevelRow) ?? 0,
        outlineLevelCol: parseXsdIntOrText(node.attributes.outlineLevelCol) ?? 0
      } as SheetFormatPropertiesModel;
      if (node.attributes.defaultColWidth) {
        this.model.defaultColWidth = parseXsdFloatOrText(node.attributes.defaultColWidth);
      }
      // `xsd:unsignedInt`, default 8, which says what leaving it out does.
      const base = parseXsdIntOrText(node.attributes.baseColWidth);
      if (base !== undefined && base !== 8) {
        this.model.baseColWidth = base as number;
      }
      if (parseXsdBoolean(node.attributes.customHeight)) {
        this.model.customHeight = true;
      }
      withKeptAttributes(
        this.model,
        "sheetFormatPr",
        keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.sheetFormatPr)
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

export { SheetFormatPropertiesXform };
