import {
  addKeptAttributes,
  keepAttributes,
  keptAttributesOf,
  withKeptAttributes
} from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface WorkbookPropertiesModel {
  date1904?: boolean;
}

/**
 * What a `<workbookPr>`'s model holds. Everything else — `codeName`, `backupFile`, `filterPrivacy`, … — is kept as
 * read and written back (`@excel/core/kept-attributes`).
 */
const MODELLED = new Set(["date1904"]);

class WorkbookPropertiesXform extends BaseXform {
  render(xmlStream: XmlSink, model: WorkbookPropertiesModel): void {
    const attributes = addKeptAttributes(
      { date1904: model.date1904 ? 1 : undefined } as Record<string, unknown>,
      model,
      "workbookPr"
    );
    // `filterPrivacy` as Excel writes a new workbook. A workbook read from a file says what that file said — which
    // the reader records even when it kept nothing, so a file without it is not given one.
    if (keptAttributesOf(model, "workbookPr") === undefined) {
      attributes.filterPrivacy = 1;
    }
    xmlStream.leafNode("workbookPr", attributes as Record<string, string | number | undefined>);
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === "workbookPr") {
      this.model = withKeptAttributes(
        { date1904: parseXsdBoolean(node.attributes.date1904) ?? false },
        "workbookPr",
        keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.workbookPr) ?? {}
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

export { WorkbookPropertiesXform };
