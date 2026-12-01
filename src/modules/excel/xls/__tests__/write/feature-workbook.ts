/**
 * A workbook carrying every feature the `.xls` writer expresses, shared by the external-oracle and round-trip tests
 * so both check the same file.
 */
import { Cell, Column, DataValidation, DefinedNames, Row, Workbook, Worksheet } from "@excel";

/** The RFP-template shape from issue #256: styles, layout, hidden sheets, names and list validations. */
export function buildFeatureWorkbook(): Workbook.Handle {
  const workbook = Workbook.create();
  workbook.creator = "Template Author";
  workbook.title = "Request for Proposal";
  workbook.company = "Example Corp";

  const form = Workbook.addWorksheet(workbook, "RFP Form", {
    properties: { tabColor: { argb: "FF1F7A3D" } }
  });
  const lists = Workbook.addWorksheet(workbook, "Lists", { state: "hidden" });
  const secret = Workbook.addWorksheet(workbook, "Secret", { state: "veryHidden" });

  // Values of every kind.
  Cell.setValue(form, "A1", "Vendor name");
  Cell.setValue(form, "B1", "Acme Supplies Ltd.");
  Cell.setValue(form, "A2", "Quantity");
  Cell.setValue(form, "B2", 42);
  Cell.setValue(form, "A3", "Unit price");
  Cell.setValue(form, "B3", 19.99);
  Cell.setValue(form, "A4", "Total");
  Cell.setValue(form, "B4", { formula: "B2*B3", result: 839.58 });
  Cell.setValue(form, "A5", "Approved");
  Cell.setValue(form, "B5", true);
  Cell.setValue(form, "A6", "Due date");
  Cell.setValue(form, "B6", new Date(Date.UTC(2026, 11, 31)));
  Cell.setNumFmt(form, "B6", "yyyy-mm-dd");
  Cell.setValue(form, "A7", "Error");
  Cell.setValue(form, "B7", { error: "#N/A" });
  Cell.setValue(form, "A8", "Label");
  Cell.setValue(form, "B8", { formula: 'IF(B5,"Yes","No")', result: "Yes" });
  Cell.setValue(form, "A9", "Cross sheet");
  Cell.setValue(form, "B9", { formula: "SUM(Lists!B1:B3)", result: 6 });
  Cell.setValue(form, "A10", "Rich");
  Cell.setValue(form, "B10", {
    richText: [
      { text: "Bold ", font: { bold: true } },
      { text: "and red", font: { color: { argb: "FFFF0000" } } }
    ]
  });
  Cell.setValue(form, "A11", "Unicode");
  Cell.setValue(form, "B11", "中文 Ünïcødé");
  Cell.setValue(form, "A12", "Big number");
  Cell.setValue(form, "B12", 123456789.123);
  Cell.setValue(form, "A13", "Named total");
  Cell.setValue(form, "B13", { formula: "SUM(Prices)", result: 59.97 });
  Cell.setValue(form, "A14", "IFERROR");
  Cell.setValue(form, "B14", { formula: "IFERROR(1/0,-1)", result: -1 });
  Cell.setValue(form, "A15", "EOMONTH");
  Cell.setValue(form, "B15", { formula: "EOMONTH(DATE(2026,1,15),0)", result: 46053 });

  // Styles.
  Cell.setFont(form, "A1", { bold: true, size: 14, name: "Arial", color: { argb: "FF003366" } });
  Cell.setFill(form, "B1", { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF99" } });
  Cell.setFill(form, "B2", { type: "pattern", pattern: "solid", fgColor: { argb: "FF12AB34" } });
  Cell.setBorder(form, "B3", {
    top: { style: "thin", color: { argb: "FF000000" } },
    bottom: { style: "double", color: { argb: "FFFF0000" } },
    left: { style: "medium" },
    right: { style: "dashed" }
  });
  Cell.setNumFmt(form, "B3", "#,##0.00");
  Cell.setNumFmt(form, "B4", '"$"#,##0.00');
  Cell.setAlignment(form, "A4", { horizontal: "center", vertical: "middle", wrapText: true });
  Cell.setProtection(form, "B1", { locked: false });

  // Layout.
  Column.setWidth(form, "A", 24);
  Column.setWidth(form, "B", 30);
  Column.setHidden(form, "D", true);
  Row.setHeight(form, 1, 30);
  Row.setHidden(form, 20, true);
  Cell.setValue(form, "A20", "hidden row");
  Worksheet.merge(form, "A17:C18");
  Cell.setValue(form, "A17", "Merged block");
  Worksheet.freeze(form, { columns: 1, rows: 1 });

  // The hidden lists and names.
  Cell.setValue(lists, "A1", "Gold");
  Cell.setValue(lists, "A2", "Silver");
  Cell.setValue(lists, "A3", "Bronze");
  Cell.setValue(lists, "B1", 1);
  Cell.setValue(lists, "B2", 2);
  Cell.setValue(lists, "B3", 3);
  Cell.setValue(secret, "A1", "classified");
  const names = Workbook.getDefinedNames(workbook);
  DefinedNames.add(names, "Lists!$A$1:$A$3", "Tiers");
  DefinedNames.add(names, "'RFP Form'!$B$1:$B$3", "Prices");
  DefinedNames.add(names, "'RFP Form'!$B$2", "LocalQty", { localSheetId: 0 });
  form.pageSetup.printArea = "A1:C20";
  form.pageSetup.printTitlesRow = "1:1";

  // Validations: a list through a name on a hidden sheet, an explicit list and a whole-number bound.
  DataValidation.add(form, "C1:C5", {
    type: "list",
    allowBlank: true,
    formulae: ["=Tiers"],
    showErrorMessage: true,
    errorTitle: "Pick one",
    error: "Choose a tier from the list"
  });
  DataValidation.add(form, "C6", { type: "list", formulae: ['"Yes,No,Maybe"'] });
  DataValidation.add(form, "B2", {
    type: "whole",
    operator: "between",
    formulae: [1, 1000],
    showInputMessage: true,
    promptTitle: "Quantity",
    prompt: "1 to 1000"
  });
  // A relative reference, which a validation stores as an offset from its top-left cell.
  DataValidation.add(form, "C7:C9", { type: "custom", formulae: ["=LEN(C7)<10"] });
  // A list straight from the hidden sheet, with no name in between.
  DataValidation.add(form, "C10", { type: "list", formulae: ["=Lists!$A$1:$A$3"] });
  return workbook;
}
