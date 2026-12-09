import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

function booleanToXml(model: boolean, value: string): string | undefined {
  return model ? value : undefined;
}

/** `true` when the attribute, read as an `xsd:boolean`, is the value `equals` spells (`"1"` or `"0"`). */
function xmlToBoolean(value: string | undefined, equals: "1" | "0"): boolean | undefined {
  return parseXsdBoolean(value) === (equals === "1") ? true : undefined;
}

interface SheetProtectionModel {
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
  legacyPasswordHash?: string;
}

class SheetProtectionXform extends BaseXform {
  get tag(): string {
    return "sheetProtection";
  }

  render(xmlStream: XmlSink, model?: SheetProtectionModel): void {
    if (model) {
      const attributes: XmlAttributes = {
        sheet: booleanToXml(model.sheet!, "1"),
        selectLockedCells: model.selectLockedCells === false ? "1" : undefined,
        selectUnlockedCells: model.selectUnlockedCells === false ? "1" : undefined,
        formatCells: booleanToXml(model.formatCells!, "0"),
        formatColumns: booleanToXml(model.formatColumns!, "0"),
        formatRows: booleanToXml(model.formatRows!, "0"),
        insertColumns: booleanToXml(model.insertColumns!, "0"),
        insertRows: booleanToXml(model.insertRows!, "0"),
        insertHyperlinks: booleanToXml(model.insertHyperlinks!, "0"),
        deleteColumns: booleanToXml(model.deleteColumns!, "0"),
        deleteRows: booleanToXml(model.deleteRows!, "0"),
        sort: booleanToXml(model.sort!, "0"),
        autoFilter: booleanToXml(model.autoFilter!, "0"),
        pivotTables: booleanToXml(model.pivotTables!, "0")
      };
      if (model.sheet) {
        // The legacy 16-bit verifier only where there is no modern hash — a sheet read from a `.xls` or an Excel 2003
        // file. Beside a SHA-512 hash it would hand anyone with the file a 15-bit verifier that a brute force
        // inverts in milliseconds, and Excel itself writes only the hash; the model keeps computing it for `.xls`.
        attributes.password = model.hashValue ? undefined : model.legacyPasswordHash;
        attributes.algorithmName = model.algorithmName;
        attributes.hashValue = model.hashValue;
        attributes.saltValue = model.saltValue;
        attributes.spinCount = model.spinCount;
      }
      // Whether or not the sheet is protected: a file that says so with no `sheet` keeps saying it.
      attributes.objects = booleanToXml(model.objects === false, "1");
      attributes.scenarios = booleanToXml(model.scenarios === false, "1");
      if (Object.values(attributes).some((value: unknown) => value !== undefined)) {
        xmlStream.leafNode(this.tag, attributes);
      }
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case this.tag:
        this.model = {
          sheet: xmlToBoolean(node.attributes.sheet, "1"),
          objects: xmlToBoolean(node.attributes.objects, "1") ? false : undefined,
          scenarios: xmlToBoolean(node.attributes.scenarios, "1") ? false : undefined,
          selectLockedCells: xmlToBoolean(node.attributes.selectLockedCells, "1")
            ? false
            : undefined,
          selectUnlockedCells: xmlToBoolean(node.attributes.selectUnlockedCells, "1")
            ? false
            : undefined,
          formatCells: xmlToBoolean(node.attributes.formatCells, "0"),
          formatColumns: xmlToBoolean(node.attributes.formatColumns, "0"),
          formatRows: xmlToBoolean(node.attributes.formatRows, "0"),
          insertColumns: xmlToBoolean(node.attributes.insertColumns, "0"),
          insertRows: xmlToBoolean(node.attributes.insertRows, "0"),
          insertHyperlinks: xmlToBoolean(node.attributes.insertHyperlinks, "0"),
          deleteColumns: xmlToBoolean(node.attributes.deleteColumns, "0"),
          deleteRows: xmlToBoolean(node.attributes.deleteRows, "0"),
          sort: xmlToBoolean(node.attributes.sort, "0"),
          autoFilter: xmlToBoolean(node.attributes.autoFilter, "0"),
          pivotTables: xmlToBoolean(node.attributes.pivotTables, "0")
        };
        if (node.attributes.password) {
          this.model.legacyPasswordHash = node.attributes.password;
        }
        if (node.attributes.algorithmName) {
          this.model.algorithmName = node.attributes.algorithmName;
          this.model.hashValue = node.attributes.hashValue;
          this.model.saltValue = node.attributes.saltValue;
          this.model.spinCount = parseInt(node.attributes.spinCount, 10);
        }
        return true;
      default:
        return false;
    }
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { SheetProtectionXform };
