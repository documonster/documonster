import {
  PALETTE_THEME_SHOWN,
  paletteThemeWorkbook
} from "@excel/__tests__/helpers/palette-theme-workbook";
import { Workbook } from "@excel/index";
import { WordExcel } from "@word/excel";
import type { Table } from "@word/types";
import { describe, expect, it } from "vitest";

describe("WordExcel.toDocx and the workbook's theme and palette", () => {
  // Theme colours were read against the 2013 Office theme with their tint dropped, and palette colours not at all
  // (issue #285).
  it("shades each cell with the colour Excel shows, from the workbook's own theme and palette", async () => {
    const doc = WordExcel.toDocx(await Workbook.read(paletteThemeWorkbook()), {
      includeSheetHeadings: false
    });
    const table = doc.body.find(block => block.type === "table") as Table;
    expect(table.rows.map(row => row.cells[0]!.properties?.shading?.fill)).toEqual(
      PALETTE_THEME_SHOWN
    );
  });
});
