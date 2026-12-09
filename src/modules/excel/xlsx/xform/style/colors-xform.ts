import type { Color } from "@excel/types";
import type { StyleSheetColors } from "@excel/utils/workbook-colors";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import { defaultIndexedColor } from "@utils/theme-colors";
import type { ParseOpenTag, XmlSink } from "@xml/types";

/**
 * `<colors>` (`CT_Colors`, ECMA-376 §18.8.11): the workbook's palette (`<indexedColors>`) and its recently used colours
 * (`<mruColors>`). A palette replaces what `<color indexed="n"/>` means throughout the workbook, so dropping it on a
 * read changes the colour of every cell that names an entry it replaces.
 */
class ColorsXform extends BaseXform<StyleSheetColors> {
  declare private indexed?: string[];
  declare private mru?: Partial<Color>[];
  declare private list?: "indexed" | "mru";
  private readonly color = new ColorXform();

  get tag(): string {
    return "colors";
  }

  render(xmlStream: XmlSink, model?: StyleSheetColors): void {
    if (!model || (!model.indexed?.length && !model.mru?.length)) {
      return;
    }
    xmlStream.openNode("colors");
    if (model.indexed?.length) {
      xmlStream.openNode("indexedColors");
      for (const rgb of model.indexed) {
        xmlStream.leafNode("rgbColor", { rgb });
      }
      xmlStream.closeNode();
    }
    if (model.mru?.length) {
      xmlStream.openNode("mruColors");
      for (const color of model.mru) {
        this.color.render(xmlStream, color);
      }
      xmlStream.closeNode();
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case "colors":
        this.model = undefined;
        this.indexed = undefined;
        this.mru = undefined;
        this.list = undefined;
        return true;
      case "indexedColors":
        this.indexed = [];
        this.list = "indexed";
        return true;
      case "mruColors":
        this.mru = [];
        this.list = "mru";
        return true;
      case "rgbColor":
        // An entry without `rgb` still holds its place — the index of every entry after it is what cells name — and
        // means what the default palette has there.
        if (this.list === "indexed") {
          const index = this.indexed!.length;
          this.indexed!.push(node.attributes.rgb ?? `FF${defaultIndexedColor(index) ?? "000000"}`);
        }
        return true;
      case "color":
        if (this.list === "mru") {
          this.color.parseOpen(node);
          // `auto` reads as no model; kept as an empty colour, which is what `ColorXform` writes back as `auto`.
          this.mru!.push(this.color.model ?? {});
        }
        return true;
      default:
        return true;
    }
  }

  parseText(): void {}

  parseClose(name: string): boolean {
    switch (name) {
      case "indexedColors":
      case "mruColors":
        this.list = undefined;
        return true;
      case "colors": {
        const model: { indexed?: string[]; mru?: Partial<Color>[] } = {};
        if (this.indexed?.length) {
          model.indexed = this.indexed;
        }
        if (this.mru?.length) {
          model.mru = this.mru;
        }
        this.model = model.indexed || model.mru ? model : undefined;
        return false;
      }
      default:
        return true;
    }
  }
}

export { ColorsXform };
