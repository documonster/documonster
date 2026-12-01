import { Cell, Column, DataValidation, DefinedNames, Row, Workbook, Worksheet } from "@excel";
import { buildFeatureWorkbook } from "@excel/xls/__tests__/write/feature-workbook";
import { describe, expect, it } from "vitest";

async function roundTrip(workbook: Workbook.Handle): Promise<Workbook.Handle> {
  const bytes = await Workbook.toBuffer(workbook, { format: "xls" });
  return Workbook.read(bytes, { format: "xls" });
}

describe(".xls writer → reader", () => {
  it("keeps everything the writer writes", async () => {
    const source = buildFeatureWorkbook();
    const wb = await roundTrip(source);
    const form = Workbook.getWorksheet(wb, "RFP Form")!;
    const lists = Workbook.getWorksheet(wb, "Lists")!;
    const secret = Workbook.getWorksheet(wb, "Secret")!;

    // Sheets and their states.
    expect(Workbook.listWorksheets(wb).map(ws => Worksheet.getName(ws))).toEqual([
      "RFP Form",
      "Lists",
      "Secret"
    ]);
    expect(lists.state).toBe("hidden");
    expect(secret.state).toBe("veryHidden");
    expect(form.properties.tabColor).toEqual({ argb: "FF1F7A3D" });

    // Values.
    expect(Cell.getValue(form, "B1")).toBe("Acme Supplies Ltd.");
    expect(Cell.getValue(form, "B2")).toBe(42);
    expect(Cell.getValue(form, "B3")).toBe(19.99);
    expect(Cell.getValue(form, "B5")).toBe(true);
    expect(Cell.getValue(form, "B6")).toEqual(new Date(Date.UTC(2026, 11, 31)));
    expect(Cell.getValue(form, "B7")).toEqual({ error: "#N/A" });
    expect(Cell.getValue(form, "B11")).toBe("中文 Ünïcødé");
    expect(Cell.getValue(form, "B12")).toBe(123456789.123);
    expect(Cell.getValue(secret, "A1")).toBe("classified");

    // Formulas and cached values.
    expect(Cell.getValue(form, "B4")).toMatchObject({ formula: "B2*B3", result: 839.58 });
    expect(Cell.getValue(form, "B8")).toMatchObject({
      formula: 'IF(B5,"Yes","No")',
      result: "Yes"
    });
    expect(Cell.getValue(form, "B9")).toMatchObject({ formula: "SUM(Lists!B1:B3)", result: 6 });
    expect(Cell.getValue(form, "B13")).toMatchObject({ formula: "SUM(Prices)", result: 59.97 });
    expect(Cell.getValue(form, "B14")).toMatchObject({ formula: "IFERROR(1/0,-1)", result: -1 });
    expect(Cell.getValue(form, "B15")).toMatchObject({ formula: "EOMONTH(DATE(2026,1,15),0)" });

    // Rich text.
    expect(Cell.getValue(form, "B10")).toMatchObject({
      richText: [
        { text: "Bold ", font: { bold: true } },
        { text: "and red", font: { color: { argb: "FFFF0000" } } }
      ]
    });

    // Styles, exact custom colours included.
    expect(Cell.getFont(form, "A1")).toMatchObject({
      bold: true,
      size: 14,
      name: "Arial",
      color: { argb: "FF003366" }
    });
    expect(Cell.getFill(form, "B1")).toMatchObject({
      pattern: "solid",
      fgColor: { argb: "FFFFFF99" }
    });
    expect(Cell.getFill(form, "B2")).toMatchObject({
      pattern: "solid",
      fgColor: { argb: "FF12AB34" }
    });
    expect(Cell.getBorder(form, "B3")).toMatchObject({
      top: { style: "thin", color: { argb: "FF000000" } },
      bottom: { style: "double", color: { argb: "FFFF0000" } },
      left: { style: "medium" },
      right: { style: "dashed" }
    });
    expect(Cell.getNumFmt(form, "B3")).toBe("#,##0.00");
    expect(Cell.getNumFmt(form, "B4")).toBe('"$"#,##0.00');
    expect(Cell.getNumFmt(form, "B6")).toBe("yyyy-mm-dd");
    expect(Cell.getAlignment(form, "A4")).toMatchObject({
      horizontal: "center",
      vertical: "middle",
      wrapText: true
    });
    expect(Cell.getProtection(form, "B1")).toMatchObject({ locked: false });

    // Layout.
    expect(Column.getWidth(form, "A")).toBeCloseTo(24, 2);
    expect(Column.getWidth(form, "B")).toBeCloseTo(30, 2);
    expect(Column.isHidden(form, "D")).toBe(true);
    expect(Row.getHeight(form, 1)).toBe(30);
    expect(Row.isHidden(form, 20)).toBe(true);
    expect(Worksheet.getModel(form).mergeCells).toEqual(["A17:C18"]);
    expect(Cell.getValue(form, "A17")).toBe("Merged block");
    expect(form.views[0]).toMatchObject({
      state: "frozen",
      xSplit: 1,
      ySplit: 1,
      topLeftCell: "B2"
    });

    // Names and print settings.
    const names = DefinedNames.getModel(Workbook.getDefinedNames(wb));
    expect(names).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ name: "Tiers", ranges: ["Lists!$A$1:$A$3"] }),
        expect.objectContaining({ name: "Prices", ranges: ["'RFP Form'!$B$1:$B$3"] }),
        expect.objectContaining({ name: "LocalQty", localSheetId: 0 })
      ])
    );
    expect(form.pageSetup.printArea).toMatch(/\$?A\$?1:\$?C\$?20$/);
    expect(form.pageSetup.printTitlesRow).toBe("1:1");

    // Validations.
    expect(DataValidation.find(form, "C3")).toMatchObject({
      type: "list",
      allowBlank: true,
      formulae: ["Tiers"],
      showErrorMessage: true,
      errorTitle: "Pick one",
      error: "Choose a tier from the list"
    });
    expect(DataValidation.find(form, "C6")).toMatchObject({
      type: "list",
      formulae: ['"Yes,No,Maybe"']
    });
    expect(DataValidation.find(form, "B2")).toMatchObject({
      type: "whole",
      operator: "between",
      formulae: [1, 1000],
      showInputMessage: true,
      promptTitle: "Quantity",
      prompt: "1 to 1000"
    });
    expect(DataValidation.find(form, "C7")).toMatchObject({
      type: "custom",
      formulae: ["LEN(C7)<10"]
    });
    expect(DataValidation.find(form, "C10")).toMatchObject({
      type: "list",
      formulae: ["Lists!$A$1:$A$3"]
    });

    // Document properties.
    expect(wb.creator).toBe("Template Author");
    expect(wb.title).toBe("Request for Proposal");
    expect(wb.company).toBe("Example Corp");
  });

  it("keeps the workbook-level settings", async () => {
    const source = Workbook.create();
    source.properties.date1904 = true;
    source.subject = "Subject";
    source.keywords = "a b";
    source.description = "Comments";
    source.lastModifiedBy = "Editor";
    source.category = "Cat";
    source.manager = "Boss";
    source.created = new Date(Date.UTC(2020, 0, 2, 3, 4, 5));
    source.modified = new Date(Date.UTC(2021, 5, 6, 7, 8, 9));
    const first = Workbook.addWorksheet(source, "One");
    const second = Workbook.addWorksheet(source, "Two");
    Cell.setValue(first, "A1", new Date(Date.UTC(2024, 0, 1)));
    Cell.setValue(second, "A1", 1);
    Worksheet.protect(second, undefined, { formatCells: true });
    source.views = [{ activeTab: 1, firstSheet: 0 } as never];
    const wb = await roundTrip(source);
    expect(wb.properties.date1904).toBe(true);
    expect(Cell.getValue(Workbook.getWorksheet(wb, "One")!, "A1")).toEqual(
      new Date(Date.UTC(2024, 0, 1))
    );
    expect(wb).toMatchObject({
      subject: "Subject",
      keywords: "a b",
      description: "Comments",
      lastModifiedBy: "Editor",
      category: "Cat",
      manager: "Boss",
      created: source.created,
      modified: source.modified
    });
    expect(Workbook.getWorksheet(wb, "Two")!.sheetProtection).toEqual({
      sheet: true,
      formatCells: true
    });
    expect(wb.views?.[0]).toMatchObject({ activeTab: 1 });
  });

  it("is stable over a second round trip", async () => {
    const once = await roundTrip(buildFeatureWorkbook());
    const twice = await roundTrip(once);
    const strip = (wb: Workbook.Handle) => {
      const model = Workbook.getModel(wb) as unknown as Record<string, unknown>;
      return JSON.parse(
        JSON.stringify({
          worksheets: model.worksheets,
          definedNames: model.definedNames,
          styles: model.styles
        })
      );
    };
    expect(strip(twice)).toEqual(strip(once));
  });
});
