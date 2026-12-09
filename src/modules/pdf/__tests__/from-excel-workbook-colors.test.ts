import {
  PALETTE_THEME_SHOWN,
  paletteThemeWorkbook
} from "@excel/__tests__/helpers/palette-theme-workbook";
import { Workbook } from "@excel/index";
import { excelWorkbookToPdf } from "@pdf/excel-bridge";
import { describe, expect, it } from "vitest";

describe("Pdf.fromExcel and the workbook's theme and palette", () => {
  // The renderer resolved theme and palette colours against the 2013 Office theme and the default palette whatever
  // the workbook said (issue #285).
  it("fills each cell with the colour Excel shows, from the workbook's own theme and palette", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    const sheet = (await excelWorkbookToPdf(wb)).sheets[0]! as {
      rows: Map<number, { cells: Map<number, { style?: { fill?: { fgColor?: unknown } } }> }>;
    };
    const fills = PALETTE_THEME_SHOWN.map(
      (_, i) => sheet.rows.get(i + 1)?.cells.get(1)?.style?.fill?.fgColor
    );
    expect(fills).toEqual(PALETTE_THEME_SHOWN.map(rgb => ({ argb: `FF${rgb}` })));
  });
});
