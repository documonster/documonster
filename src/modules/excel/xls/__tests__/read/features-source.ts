/**
 * The workbook `data/features-libreoffice.xls` was converted from — built here rather than committed, so a test can
 * compare what the XLS reader gives with what the same workbook is in the model. See `data/README.md`.
 */
import { Cell, Column, DataValidation, DefinedNames, Row, Workbook, Worksheet } from "@excel/index";

export function buildFeaturesWorkbook(): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "Data", {
    properties: { tabColor: { argb: "FFFF0000" } }
  } as never);
  Cell.setValue(ws, "A1", "Text");
  Cell.setValue(ws, "B1", 42);
  Cell.setValue(ws, "C1", 3.14159);
  Cell.setValue(ws, "D1", true);
  Cell.setValue(ws, "E1", { error: "#N/A" } as never);
  Cell.setValue(ws, "F1", new Date(Date.UTC(2024, 0, 15)));
  Cell.setValue(ws, "G1", -123456789);
  Cell.setValue(ws, "H1", 1e20);
  Cell.setValue(ws, "A2", "Ünïcödé 中文 text");
  Cell.setValue(ws, "B2", { formula: "B1*2", result: 84 } as never);
  Cell.setValue(ws, "C2", { formula: "SUM(B1:C1)", result: 45.14159 } as never);
  Cell.setValue(ws, "D2", { formula: 'IF(B1>10,"big","small")', result: "big" } as never);
  Cell.setValue(ws, "E2", { formula: "Other!A1+1", result: 2 } as never);
  Cell.setValue(ws, "F2", { formula: "'Hidden Sheet'!A1", result: "x" } as never);
  Cell.setValue(ws, "G2", { formula: "AND(D1,TRUE)", result: true } as never);
  Cell.setValue(ws, "H2", { formula: "1/0", result: { error: "#DIV/0!" } } as never);
  Cell.setValue(ws, "A3", { formula: "MyRange", result: 1 } as never);
  Cell.setValue(ws, "B3", { formula: 'ROUND(C1,2)&" units"', result: "3.14 units" } as never);
  Cell.setValue(ws, "C3", { formula: "VLOOKUP(B1,Other!A1:B3,2,FALSE)", result: 0 } as never);
  Cell.setValue(ws, "D3", { formula: "SUM({1,2;3,4})", result: 10 } as never);
  Cell.setValue(ws, "E3", { formula: 'COUNTIF(A1:H1,">0")', result: 4 } as never);
  Cell.setValue(ws, "F3", { formula: "-B1%", result: -0.42 } as never);
  Cell.setValue(ws, "G3", { formula: 'CHOOSE(2,"a","b","c")', result: "b" } as never);
  Cell.setValue(ws, "H3", { formula: "SUM(Other:'Hidden Sheet'!A1)", result: 1 } as never);
  for (let r = 5; r <= 10; r++) {
    Cell.setValue(ws, `A${r}`, r);
    Cell.setValue(ws, `B${r}`, { formula: `A${r}*10`, result: r * 10 } as never);
  }
  // Styles
  Cell.setValue(ws, "A12", "bold red");
  Cell.setStyle(ws, "A12", {
    font: {
      name: "Arial",
      size: 14,
      bold: true,
      italic: true,
      underline: true,
      color: { argb: "FFFF0000" }
    },
    fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } },
    border: {
      top: { style: "thin", color: { argb: "FF0000FF" } },
      bottom: { style: "double" },
      left: { style: "medium" },
      right: { style: "dashed" }
    },
    alignment: { horizontal: "center", vertical: "top", wrapText: true }
  } as never);
  Cell.setValue(ws, "B12", "rotated");
  Cell.setStyle(ws, "B12", {
    alignment: { textRotation: 45, indent: 2, horizontal: "left" }
  } as never);
  Cell.setValue(ws, "C12", 0.25);
  Cell.setStyle(ws, "C12", { numFmt: "0.00%" } as never);
  Cell.setValue(ws, "D12", 1234.5);
  Cell.setStyle(ws, "D12", { numFmt: '#,##0.00 "EUR"' } as never);
  Cell.setValue(ws, "E12", "unlocked");
  Cell.setStyle(ws, "E12", { protection: { locked: false, hidden: true } } as never);
  Cell.setValue(ws, "F12", "pattern");
  Cell.setStyle(ws, "F12", {
    fill: {
      type: "pattern",
      pattern: "darkGrid",
      fgColor: { argb: "FF00FF00" },
      bgColor: { argb: "FF0000FF" }
    },
    alignment: { shrinkToFit: true }
  } as never);
  Cell.setValue(ws, "G12", new Date(Date.UTC(2024, 5, 30, 13, 45)));
  Cell.setStyle(ws, "G12", { numFmt: "yyyy-mm-dd hh:mm" } as never);
  // layout
  Column.setWidth(ws, 1, 20);
  Column.setWidth(ws, 3, 5.5);
  Column.setHidden(ws, 4, true);
  Row.setHeight(ws, 2, 30);
  Row.setHidden(ws, 4, true);
  Worksheet.merge(ws, "A14:C15");
  Cell.setValue(ws, "A14", "merged");
  Worksheet.freeze(ws, { columns: 1, rows: 1 } as never);
  Cell.setValue(ws, "A17", { text: "link", hyperlink: "https://example.com/" } as never);
  Cell.setNote(ws, "B17", "A note");
  // Validations
  DataValidation.add(ws, "A20", {
    type: "list",
    allowBlank: true,
    formulae: ["Choices"],
    showErrorMessage: true,
    errorTitle: "Bad",
    error: "Pick one"
  } as never);
  DataValidation.add(ws, "B20:B22", {
    type: "list",
    allowBlank: true,
    formulae: ['"Yes,No,Maybe"']
  } as never);
  DataValidation.add(ws, "C20", {
    type: "whole",
    operator: "between",
    formulae: [1, 10],
    showInputMessage: true,
    promptTitle: "Number",
    prompt: "1 to 10"
  } as never);
  DataValidation.add(ws, "D20", {
    type: "decimal",
    operator: "greaterThan",
    formulae: [0.5],
    errorStyle: "warning"
  } as never);
  DataValidation.add(ws, "E20", {
    type: "textLength",
    operator: "lessThanOrEqual",
    formulae: [5]
  } as never);
  DataValidation.add(ws, "F20", { type: "custom", formulae: ["ISNUMBER(F20)"] } as never);

  const other = Workbook.addWorksheet(wb, "Other");
  Cell.setValue(other, "A1", 1);
  Cell.setValue(other, "A2", 2);
  Cell.setValue(other, "B1", "one");

  const hidden = Workbook.addWorksheet(wb, "Hidden Sheet", { state: "hidden" } as never);
  Cell.setValue(hidden, "A1", "x");
  Cell.setValue(hidden, "A2", "Alpha");
  Cell.setValue(hidden, "A3", "Beta");
  Cell.setValue(hidden, "A4", "Gamma");
  const veryHidden = Workbook.addWorksheet(wb, "VeryHidden", { state: "veryHidden" } as never);
  Cell.setValue(veryHidden, "A1", 7);

  const names = Workbook.getDefinedNames(wb);
  DefinedNames.add(names, "'Hidden Sheet'!$A$2:$A$4", "Choices");
  DefinedNames.add(names, "Other!$A$1", "MyRange");
  DefinedNames.add(names, "Other!$A$2", "LocalName", { localSheetId: 1 });
  DefinedNames.addFormula(names, "Rate", "0.2");
  ws.pageSetup = { ...ws.pageSetup, printArea: "A1:H20", printTitlesRow: "1:1" } as never;
  return wb;
}
