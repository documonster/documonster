import {
  addKeptAttributes,
  hasKeptAttributes,
  keepAttributes,
  withKeptAttributes
} from "@excel/core/kept-attributes";
import type { Color } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { OutlinePropertiesXform } from "@excel/xlsx/xform/sheet/outline-properties-xform";
import { PageSetupPropertiesXform } from "@excel/xlsx/xform/sheet/page-setup-properties-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

/**
 * What a `<sheetPr>`'s model holds; the rest — `filterMode`, `published`, `syncHorizontal`, … — is kept as read
 * (`@excel/core/kept-attributes`).
 */
const MODELLED = new Set(["codeName"]);

interface SheetPropertiesModel {
  /** The sheet's VBA code name (`codeName`). */
  codeName?: string;
  tabColor?: Partial<Color>;
  pageSetup?: { fitToPage?: boolean };
  outlineProperties?: { summaryBelow?: boolean; summaryRight?: boolean };
}

class SheetPropertiesXform extends BaseXform<SheetPropertiesModel> {
  declare public map: Record<string, BaseXform>;
  declare public parser?: BaseXform;
  /** The `<tabColor>` attributes as read, for the numbers the colour parser could not read. */
  declare private tabColorAttributes?: Record<string, string>;
  /** The `<sheetPr>` element's own attributes, as read. */
  declare private sheetPrAttributes?: Record<string, string>;

  constructor() {
    super();

    this.map = {
      tabColor: new ColorXform("tabColor"),
      outlinePr: new OutlinePropertiesXform(),
      pageSetUpPr: new PageSetupPropertiesXform()
    };
  }

  get tag(): string {
    return "sheetPr";
  }

  render(xmlStream: XmlSink, model?: SheetPropertiesModel): void {
    if (!model) {
      return;
    }
    // Check if any child xform would produce output (mirror their internal conditions)
    const hasTabColor = !!model.tabColor;
    const hasPageSetup = !!(model.pageSetup && model.pageSetup.fitToPage);
    const hasOutline =
      model.outlineProperties !== undefined &&
      model.outlineProperties !== null &&
      (model.outlineProperties.summaryBelow !== undefined ||
        model.outlineProperties.summaryRight !== undefined);

    const codeName = model.codeName;
    if (
      hasTabColor ||
      hasPageSetup ||
      hasOutline ||
      codeName !== undefined ||
      hasKeptAttributes(model, "sheetPr") ||
      hasKeptAttributes(model.outlineProperties, "outlinePr") ||
      hasKeptAttributes(model.pageSetup, "pageSetUpPr")
    ) {
      xmlStream.openNode("sheetPr", addKeptAttributes({ codeName }, model, "sheetPr"));
      // CT_SheetPr is a sequence: tabColor, outlinePr, pageSetUpPr. Excel repairs a part with them out of order.
      this.map.tabColor.render(xmlStream, model.tabColor);
      this.map.outlinePr.render(xmlStream, model.outlineProperties);
      this.map.pageSetUpPr.render(xmlStream, model.pageSetup);
      xmlStream.closeNode();
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (node.name === this.tag) {
      this.reset();
      this.sheetPrAttributes = node.attributes;
      return true;
    }
    if (this.map[node.name]) {
      if (node.name === "tabColor") {
        this.tabColorAttributes = node.attributes;
      }
      this.parser = this.map[node.name];
      this.parser.parseOpen(node);
      return true;
    }
    return false;
  }

  parseText(text: string): boolean {
    if (this.parser) {
      this.parser.parseText(text);
      return true;
    }
    return false;
  }

  parseClose(_name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(_name)) {
        this.parser = undefined;
      }
      return true;
    }
    const attributes = this.sheetPrAttributes;
    const kept = keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.sheetPr);
    if (
      this.map.tabColor.model ||
      this.map.pageSetUpPr.model ||
      this.map.outlinePr.model ||
      attributes?.codeName !== undefined ||
      kept !== undefined
    ) {
      this.model = withKeptAttributes(
        attributes?.codeName === undefined ? {} : { codeName: attributes.codeName },
        "sheetPr",
        kept
      );
      if (this.map.tabColor.model) {
        // A number that is not one keeps its text, for the reader to set aside (`sheet-settings-checks`), rather
        // than reaching the model as `NaN`.
        const tabColor: Record<string, unknown> = { ...this.map.tabColor.model };
        for (const [field, attribute] of [
          ["theme", "theme"],
          ["tint", "tint"],
          ["indexed", "indexed"]
        ]) {
          if (Number.isNaN(tabColor[field])) {
            tabColor[field] = this.tabColorAttributes?.[attribute];
          }
        }
        this.model.tabColor = tabColor as Partial<Color>;
      }
      if (this.map.pageSetUpPr.model) {
        this.model.pageSetup = this.map.pageSetUpPr.model;
      }
      if (this.map.outlinePr.model) {
        this.model.outlineProperties = this.map.outlinePr.model;
      }
    } else {
      this.model = undefined;
    }
    return false;
  }
}

export { SheetPropertiesXform };
