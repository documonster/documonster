/**
 * The workbook `excel-biff5.xls` was saved from by Microsoft Excel — built here rather than committed, as
 * `excel-source.ts` is for the BIFF8 fixtures. See `data/README.md` for what Excel was then asked to add and how it
 * saved the file.
 */
import { Cell, Column, DefinedNames, Row, Workbook, Worksheet } from "@excel/index";

/** Values, formulas of every token BIFF5 has, styles, layout, a note, names, a filter and a protected sheet. */
export async function buildBiff5Workbook(): Promise<ReturnType<typeof Workbook.create>> {
  const wb = Workbook.create();
  const data = Workbook.addWorksheet(wb, "Data");
  const other = Workbook.addWorksheet(wb, "Other");
  const hidden = Workbook.addWorksheet(wb, "Hidden", { state: "hidden" } as never);

  // Values
  Cell.setValue(data, "A1", "Name");
  Cell.setValue(data, "B1", "Amount");
  Cell.setValue(data, "C1", "Date");
  Cell.setValue(data, "D1", "Flag");
  Cell.setValue(data, "E1", "Err");
  Cell.setValue(data, "A2", "café");
  Cell.setValue(data, "B2", 1.5);
  Cell.setValue(data, "C2", new Date(Date.UTC(2024, 1, 29)));
  Cell.setNumFmt(data, "C2", "yyyy-mm-dd");
  Cell.setValue(data, "D2", true);
  Cell.setValue(data, "E2", { error: "#DIV/0!" } as never);
  Cell.setValue(data, "A3", "naïve € ß Œ — “quoted”");
  Cell.setValue(data, "B3", 2);
  Cell.setNumFmt(data, "B3", "#,##0.00");
  Cell.setValue(data, "C3", new Date(Date.UTC(2023, 11, 31, 13, 45, 30)));
  Cell.setNumFmt(data, "C3", "m/d/yy h:mm");
  Cell.setValue(data, "D3", false);
  Cell.setValue(data, "E3", { error: "#N/A" } as never);
  Cell.setValue(data, "A4", "x".repeat(250) + "END");
  Cell.setValue(data, "B4", -123456.789);
  Cell.setNumFmt(data, "B4", '"$"#,##0.000;[Red]\\("$"#,##0.000\\)');
  Cell.setValue(data, "B21", 65536);
  Cell.setValue(data, "B22", 0.1);
  Cell.setValue(data, "B23", 1e300);

  // Rich text
  Cell.setValue(data, "A6", {
    richText: [
      { text: "plain " },
      { text: "bold", font: { bold: true, name: "Arial", size: 10 } },
      {
        text: " italic",
        font: { italic: true, name: "Arial", size: 10, color: { argb: "FFFF0000" } }
      }
    ]
  } as never);

  // Formulas
  const f = (addr: string, formula: string) => Cell.setValue(data, addr, { formula } as never);
  f("B5", "SUM(B2:B3)");
  f("B6", "B2*2+Other!A1");
  f("B7", 'IF(B2>1,"big","small")');
  f("B8", 'CHOOSE(2,"a","b","c")');
  f("B9", "SUM(Data:Other!A1)");
  f("B10", "SUM({1,2;3,4})");
  f("B11", "SUM(MyRange)");
  f("B12", "Rate*100");
  f("B13", 'A2&"-"&TEXT(B2,"0.0")');
  f("B14", "ROUND(PI(),2)");
  f("B15", "$B$2+B$3+$B4");
  f("B16", 'COUNTIF(B2:B3,">1")');
  f("B17", "ISERROR(1/0)");
  f("B18", "Other!LocalName*2");
  f("B19", "AVERAGE(B2:B4,B22)");
  f("B20", "INDEX(B2:B4,2)");
  f("B24", "-B2%");
  f("B25", "B2:B4 B3:C3");
  f("B26", 'VLOOKUP("café",A2:B3,2,FALSE)');
  f("B27", "SUM(Other!A1:A3)");
  f("B28", "IFERROR(1/0,0)");
  f("B29", "EDATE(C2,1)");
  f("B30", "SUM(Other!LocalName,Data!B2)");
  f("B31", "Other!A1:A2");
  f("B32", "SUM(B2:B3 B3:B4,B2)");
  f("B33", "#REF!+1");
  // Shared formula candidates: the same relative formula filled down.
  for (let row = 10; row <= 20; row++) {
    f(`C${row}`, `B${row}*2`);
  }
  // Array formula
  Cell.setValue(data, "D10", { formula: "B2:B3*2", shareType: "array", ref: "D10:D11" } as never);

  // Styles
  Cell.setFont(data, "A1", { bold: true, size: 14, color: { argb: "FFFF0000" }, name: "Arial" });
  Cell.setFont(data, "B1", {
    italic: true,
    underline: true,
    strike: true,
    name: "Times New Roman"
  });
  Cell.setFont(data, "C1", { underline: "double", vertAlign: "superscript", name: "Arial" });
  Cell.setFill(data, "A2", {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFFF00" }
  } as never);
  Cell.setFill(data, "B2", {
    type: "pattern",
    pattern: "darkGrid",
    fgColor: { argb: "FF0000FF" },
    bgColor: { argb: "FF00FF00" }
  } as never);
  Cell.setBorder(data, "A3", {
    top: { style: "thin", color: { argb: "FFFF0000" } },
    left: { style: "medium" },
    bottom: { style: "double", color: { argb: "FF0000FF" } },
    right: { style: "dashed" }
  } as never);
  Cell.setBorder(data, "B3", {
    top: { style: "thick" },
    bottom: { style: "dotted" },
    left: { style: "hair" },
    right: { style: "thin" }
  } as never);
  Cell.setAlignment(data, "A4", { wrapText: true, vertical: "top", horizontal: "center" });
  Cell.setAlignment(data, "C4", { textRotation: 90 });
  Cell.setAlignment(data, "D4", { textRotation: -90 });
  Cell.setAlignment(data, "E4", { textRotation: "vertical" } as never);
  Cell.setAlignment(data, "C5", { horizontal: "right", vertical: "middle" });
  Cell.setAlignment(data, "D5", { horizontal: "justify", vertical: "justify" } as never);
  Cell.setAlignment(data, "E5", { horizontal: "centerContinuous" } as never);
  Cell.setNumFmt(data, "B5", "0.000");
  Cell.setNumFmt(data, "B14", "0%");
  Cell.setProtection(data, "B2", { locked: false, hidden: true } as never);

  // Layout
  Column.setWidth(data, 1, 30);
  Column.setWidth(data, 2, 12.5);
  Column.setHidden(data, 6, true);
  Row.setHeight(data, 4, 45);
  Row.setHidden(data, 30, true);
  Row.setOutlineLevel(data, 31, 1);
  Row.setOutlineLevel(data, 32, 1);
  Cell.setValue(data, "A30", "hidden row");
  Cell.setValue(data, "A31", "outline 1");
  Cell.setValue(data, "A32", "outline 2");
  Worksheet.freeze(data, { columns: 1, rows: 1 });
  Worksheet.merge(data, "A8:C8");
  Cell.setValue(data, "A8", "merged");
  Cell.setNote(data, "A2", "A short note");
  Cell.setNote(data, "B2", "Long note: " + "lorem ipsum ".repeat(250));
  Worksheet.setAutoFilter(data, "A1:E3");
  data.headerFooter = { oddHeader: "&LLeft&CCenter&RPage &P", oddFooter: "&C&F" } as never;
  data.pageSetup = {
    ...data.pageSetup,
    orientation: "landscape",
    scale: 80,
    margins: { left: 0.5, right: 0.5, top: 1, bottom: 1, header: 0.4, footer: 0.4 },
    printArea: "A1:E20",
    printTitlesRow: "1:1"
  } as never;

  // Other sheet
  Cell.setValue(other, "A1", 10);
  Cell.setValue(other, "A2", 20);
  Cell.setValue(other, "A3", "Ünïcödé");
  Cell.setValue(other, "B1", { formula: "Data!B2+A1" } as never);
  await Worksheet.protect(other, "secret");
  Cell.setValue(hidden, "A1", "secret sheet");

  const names = Workbook.getDefinedNames(wb);
  DefinedNames.add(names as never, "Data!$B$2:$B$3", "MyRange");
  DefinedNames.addFormula(names as never, "Rate", "0.05");
  DefinedNames.add(names as never, "Other!$A$1", "LocalName", { localSheetId: 1 } as never);
  return wb;
}
