import { BaseXform } from "@excel/xlsx/xform/base-xform";
import {
  formatXstringAttribute,
  parseXsdBoolean,
  parseXstring
} from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface TableStyleModel {
  theme?: string | null;
  showFirstColumn: boolean;
  showLastColumn: boolean;
  showRowStripes: boolean;
  showColumnStripes: boolean;
}

class TableStyleInfoXform extends BaseXform<TableStyleModel> {
  constructor() {
    super();
    this.model = {
      theme: null,
      showFirstColumn: false,
      showLastColumn: false,
      showRowStripes: false,
      showColumnStripes: false
    };
  }

  get tag(): string {
    return "tableStyleInfo";
  }

  render(xmlStream: XmlSink, model: TableStyleModel): void {
    xmlStream.leafNode(this.tag, {
      name: model.theme ? formatXstringAttribute(model.theme) : undefined,
      showFirstColumn: model.showFirstColumn ? "1" : "0",
      showLastColumn: model.showLastColumn ? "1" : "0",
      showRowStripes: model.showRowStripes ? "1" : "0",
      showColumnStripes: model.showColumnStripes ? "1" : "0"
    });
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === this.tag) {
      const { attributes } = node;
      this.model = {
        theme: attributes.name ? parseXstring(attributes.name)! : null,
        showFirstColumn: parseXsdBoolean(attributes.showFirstColumn) ?? false,
        showLastColumn: parseXsdBoolean(attributes.showLastColumn) ?? false,
        showRowStripes: parseXsdBoolean(attributes.showRowStripes) ?? false,
        showColumnStripes: parseXsdBoolean(attributes.showColumnStripes) ?? false
      };
      return true;
    }
    return false;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { TableStyleInfoXform };
