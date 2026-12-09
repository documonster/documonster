import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import type { Style } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

export interface ColModel {
  min: number;
  max: number;
  width?: number;
  styleId?: number;
  hidden?: boolean;
  bestFit?: boolean;
  /** `customWidth` as read; absent for a column a caller made, where a width implies it. */
  customWidth?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
  style?: Partial<Style>;
}

/** Style-manager surface used by the column xform's prepare/reconcile. */
interface ColXformOptions {
  styles: {
    addStyleModel(model: Partial<Style>): number;
    getStyleModel(id: number): Style | null;
  };
}

/** What a `<col>`'s model holds; the rest — `phonetic` — is kept as read. */
const MODELLED = new Set([
  "min",
  "max",
  "width",
  "style",
  "hidden",
  "bestFit",
  "customWidth",
  "outlineLevel",
  "collapsed"
]);

/** A `<col>`'s attributes as its model: shared with the streaming reader, so the two read a column the same way. */
export function readColModel(attributes: Readonly<Record<string, string>>): ColModel {
  const model: ColModel = {
    min: parseInt(attributes.min ?? "0", 10),
    max: parseInt(attributes.max ?? "0", 10),
    width: attributes.width === undefined ? undefined : parseFloat(attributes.width ?? "0")
  };
  if (attributes.style) {
    model.styleId = parseInt(attributes.style, 10);
  }
  if (parseXsdBoolean(attributes.hidden)) {
    model.hidden = true;
  }
  if (parseXsdBoolean(attributes.bestFit)) {
    model.bestFit = true;
  }
  // Recorded only where it differs from what the width implies, which is what the writer assumes without it.
  const customWidth = parseXsdBoolean(attributes.customWidth) ?? false;
  if (customWidth !== (model.width !== undefined)) {
    model.customWidth = customWidth;
  }
  if (attributes.outlineLevel) {
    model.outlineLevel = parseInt(attributes.outlineLevel, 10);
  }
  // Stated either way: a file's column is collapsed exactly where it says so, whatever its outline level.
  model.collapsed = parseXsdBoolean(attributes.collapsed) ?? false;
  withKeptAttributes(
    model,
    "col",
    keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.col)
  );
  return model;
}

class ColXform extends BaseXform {
  get tag(): string {
    return "col";
  }

  prepare(model: ColModel, options: ColXformOptions): void {
    const styleId = options.styles.addStyleModel(model.style || {});
    if (styleId) {
      model.styleId = styleId;
    }
  }

  render(xmlStream: XmlSink, model: ColModel): void {
    xmlStream.openNode("col");
    xmlStream.addAttribute("min", model.min);
    xmlStream.addAttribute("max", model.max);
    // Zero is a width — Excel hides a column by giving it one — so only an absent width goes unwritten.
    if (model.width !== undefined) {
      xmlStream.addAttribute("width", model.width);
    }
    if (model.styleId) {
      xmlStream.addAttribute("style", model.styleId);
    }
    if (model.hidden) {
      xmlStream.addAttribute("hidden", "1");
    }
    if (model.bestFit) {
      xmlStream.addAttribute("bestFit", "1");
    }
    if (model.outlineLevel) {
      xmlStream.addAttribute("outlineLevel", model.outlineLevel);
    }
    if (model.collapsed) {
      xmlStream.addAttribute("collapsed", "1");
    }
    // Only where the file said so, or where a caller set the width: written on every column, it turned a width Excel
    // had sized to the default font into one the author chose.
    if (model.customWidth ?? model.width !== undefined) {
      xmlStream.addAttribute("customWidth", "1");
    }
    for (const [name, value] of Object.entries(keptAttributesOf(model, "col") ?? {})) {
      xmlStream.addAttribute(name, value);
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === "col") {
      this.model = readColModel(node.attributes);
      return true;
    }
    return false;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }

  reconcile(model: ColModel, options: ColXformOptions): void {
    // Format 0 is the default, which a column with no `style` has too (`style` defaults to 0).
    if (model.styleId) {
      model.style = options.styles.getStyleModel(model.styleId) ?? undefined;
    }
  }
}

export { ColXform };
