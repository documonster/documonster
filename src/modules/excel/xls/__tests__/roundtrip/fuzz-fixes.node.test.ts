import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { Cell, ConditionalFormatting, DataValidation, Hyperlink, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

async function roundTrip(
  workbook: Workbook.Handle,
  format: "xls" | "xlsx" | "xlsb" = "xls"
): Promise<Workbook.Handle> {
  return Workbook.read(await Workbook.toBuffer(workbook, { format, unsupported: "ignore" }));
}

function sheetModel(workbook: Workbook.Handle): Record<string, any> {
  return (Workbook.getModel(workbook) as any).worksheets[0];
}

describe("a date-formatted number Excel cannot show as a date", () => {
  for (const format of ["xls", "xlsx", "xlsb"] as const) {
    it(`stays a number in ${format}, as Excel keeps it behind #####`, async () => {
      const workbook = Workbook.create();
      const sheet = Workbook.addWorksheet(workbook, "S");
      const values = [1e200, -5, 3e6, 45306];
      values.forEach((value, index) => {
        Cell.setValue(sheet, { row: index + 1, col: 1 }, value);
        Cell.setStyle(sheet, { row: index + 1, col: 1 }, { numFmt: "yyyy-mm-dd" });
      });
      const back = Workbook.getWorksheet(await roundTrip(workbook, format), "S")!;
      expect(Cell.getValue(back, "A1")).toBe(1e200);
      expect(Cell.getValue(back, "A2")).toBe(-5);
      expect(Cell.getValue(back, "A3")).toBe(3e6);
      expect(Cell.getValue(back, "A4")).toEqual(new Date(Date.UTC(2024, 0, 15)));
    });
  }
});

describe("a time validation", () => {
  for (const format of ["xls", "xlsb"] as const) {
    it(`is still a time rule after ${format}`, async () => {
      const workbook = Workbook.create();
      const sheet = Workbook.addWorksheet(workbook, "S");
      DataValidation.add(sheet, "A1", {
        type: "time",
        operator: "between",
        formulae: ["0.25", "0.5"]
      } as never);
      const rule = sheetModel(await roundTrip(workbook, format)).dataValidations.A1;
      expect(rule).toMatchObject({ type: "time", operator: "between", formulae: ["0.25", "0.5"] });
    });
  }
});

describe("formula text", () => {
  for (const format of ["xls", "xlsb"] as const) {
    it(`keeps an intersection with a whole-row range and a negative zero through ${format}`, async () => {
      const formulas = ["A:A 3:3", "V80 78:65", "SUM(1:1 A:A)", "-0", "-0%", "1E+300*-0"];
      const workbook = Workbook.create();
      const sheet = Workbook.addWorksheet(workbook, "S");
      formulas.forEach((formula, index) =>
        Cell.setValue(sheet, { row: index + 1, col: 1 }, { formula, result: 0 })
      );
      const back = Workbook.getWorksheet(await roundTrip(workbook, format), "S")!;
      formulas.forEach((formula, index) =>
        expect((Cell.getValue(back, { row: index + 1, col: 1 }) as any).formula).toBe(formula)
      );
    });
  }
});

describe("a relative file link", () => {
  it("keeps its Windows separators", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Hyperlink.add(sheet, "B1", { target: "..\\rel\\doc.xls" });
    Hyperlink.add(sheet, "B2", { target: "../rel/doc.xls" });
    const links = sheetModel(await roundTrip(workbook)).hyperlinks;
    expect(links.map((link: { target: string }) => link.target)).toEqual([
      "..\\rel\\doc.xls",
      "../rel/doc.xls"
    ]);
  });
});

describe("a font naming another typeface than the default", () => {
  it("is not given the default font's family", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "A1", "中文");
    Cell.setStyle(sheet, "A1", { font: { name: "宋体", size: 11, charset: 134 } });
    const back = Workbook.getWorksheet(await roundTrip(workbook), "S")!;
    expect(Cell.findStyle(back, "A1")?.font).toEqual({ name: "宋体", size: 11, charset: 134 });
  });
});

describe("conditional formatting in CFEx", () => {
  it("keeps priority, stop-if-true and exact colours through a write", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(sheet, {
      ref: "B1:B5",
      rules: [
        {
          type: "expression",
          formulae: ["B1>2"],
          priority: 7,
          stopIfTrue: true,
          style: { font: { color: { argb: "FF123456" } } }
        }
      ]
    } as never);
    ConditionalFormatting.add(sheet, {
      ref: "C1:C5",
      rules: [
        {
          type: "cellIs",
          operator: "greaterThan",
          formulae: ["1"],
          priority: 2,
          style: {
            fill: { type: "pattern", pattern: "solid", bgColor: { theme: 4, tint: -0.25 } }
          }
        }
      ]
    } as never);
    const [first, second] = sheetModel(await roundTrip(workbook)).conditionalFormattings;
    expect(first.rules[0]).toMatchObject({
      priority: 2,
      stopIfTrue: true,
      style: { font: { color: { argb: "FF123456" } } }
    });
    expect(second.rules[0].priority).toBe(1);
    expect(second.rules[0].stopIfTrue).toBeUndefined();
    expect(second.rules[0].style.fill.bgColor.theme).toBe(4);
    expect(second.rules[0].style.fill.bgColor.tint).toBeCloseTo(-0.25, 3);
  });

  it("reads the exact colours Excel writes in a CFEx", async () => {
    // `excel-cfex.xls`: see `../data/README.md`.
    const rules = sheetModel(await Workbook.read(data("excel-cfex.xls"))).conditionalFormattings;
    expect(rules[0].rules[0]).toMatchObject({
      priority: 3,
      style: {
        font: { bold: true, color: { argb: "FF123456" } },
        fill: { bgColor: { argb: "FFFEDCBA" } }
      }
    });
    expect(rules[1].rules[0].style.font.color.theme).toBe(5);
    expect(rules[1].rules[0].style.fill.bgColor.theme).toBe(4);
    expect(rules[1].rules[1].style.border.left.color).toEqual({ argb: "FF0A0B0C" });
  });

  it("gives conditional-format colours palette slots before cell colours", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    for (let index = 0; index < 60; index++) {
      const rgb = (index * 0x030507 + 0x010203).toString(16).padStart(6, "0").toUpperCase();
      Cell.setStyle(sheet, { row: index + 1, col: 1 }, { font: { color: { argb: `FF${rgb}` } } });
    }
    ConditionalFormatting.add(sheet, {
      ref: "B1:B5",
      rules: [
        {
          type: "expression",
          formulae: ["B1>0"],
          priority: 1,
          style: { font: { color: { argb: "FFC00001" } } }
        }
      ]
    } as never);
    const error = await Workbook.toBuffer(workbook, { format: "xls" }).catch(caught => caught);
    const items: string[] = (error as { items?: string[] }).items ?? [];
    expect(items.some(item => item.startsWith("colors:"))).toBe(true);
    expect(items.some(item => item.includes("conditional formatting rule color"))).toBe(false);
  });
});

describe("a large sheet", () => {
  it("shares one style object between cells of one format", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    for (let row = 1; row <= 4; row++) {
      Cell.setValue(sheet, { row, col: 1 }, row);
      Cell.setStyle(sheet, { row, col: 1 }, { numFmt: "0.00" });
      Cell.setValue(sheet, { row, col: 2 }, row);
    }
    const back = Workbook.getWorksheet(await roundTrip(workbook), "S") as any;
    const cell = (row: number, col: number) => back._rows[row - 1].cells[col - 1];
    expect(cell(1, 1).style).toBe(cell(4, 1).style);
    expect(cell(1, 2).style).toBe(cell(4, 2).style);
    expect(Cell.findStyle(back, "A3")?.numFmt).toBe("0.00");
  });
});
