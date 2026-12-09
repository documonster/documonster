import { readFileSync } from "node:fs";
import { join } from "node:path";

import { unpackZipSync } from "@archive/zip-one-shot";
import { PALETTE_THEME_SHOWN } from "@excel/__tests__/helpers/palette-theme-workbook";
import { Cell, Workbook } from "@excel/index";
import { iterateBiffRecords } from "@excel/xlsb/binary";
import { recordSpec } from "@excel/xlsb/spec/records";
import { describe, expect, it } from "vitest";

/**
 * `palette-theme.excel.xlsb` is Excel for Mac 16.115.3's own `.xlsb` save of the workbook `paletteThemeWorkbook`
 * builds (issue #285): its palette is a `COLORPALETTE` of 64 `BrtIndexedColor`, entry 44 `00B050`, and two
 * `BrtMRUColor`. `.node` because it reads the fixture off disk.
 */
describe("the palette of an .xlsb Excel wrote", () => {
  it("is read, so a palette colour shows what Excel shows", async () => {
    const wb = await Workbook.read(
      new Uint8Array(readFileSync(join(__dirname, "../../__tests__/data/palette-theme.excel.xlsb")))
    );
    const ws = Workbook.getWorksheet(wb, "Sheet1")!;
    const shown = ["A1", "A2", "A3", "A4", "A5", "A6"].map(address => {
      const fill = Cell.getFill(ws, address);
      return Workbook.resolveColor(wb, fill?.type === "pattern" ? fill.fgColor : undefined);
    });
    expect(shown).toEqual(PALETTE_THEME_SHOWN);
    expect(Workbook.getModel(wb).colors?.mru).toEqual([
      { argb: "FF00B050" },
      { theme: 4, tint: 19660 / 32767 }
    ]);
  });
});

/**
 * `tints-{2023,2013}-theme.excel.xlsb` are Excel for Mac 16.115.3's `.xlsb` saves of 2,400 solid fills each: every
 * theme slot of that Office theme, with 200 tints drawn at random across `-1..1` at full double precision. Each fill's
 * `BrtColor` carries the tint as Excel stored it and the colour Excel shows for it, cached beside the theme index — the
 * same colour `color of interior object` reports. So the expectation is Excel's own arithmetic, read off its bytes.
 */
describe("a theme colour's tint", () => {
  it.each(["2023", "2013"])(
    "resolves to the colour Excel caches for it, on every slot of the %s Office theme",
    async theme => {
      const bytes = new Uint8Array(
        readFileSync(join(__dirname, `../../__tests__/data/tints-${theme}-theme.excel.xlsb`))
      );
      const cached = cachedFillColors(bytes);
      const wb = await Workbook.read(bytes);
      const ws = Workbook.getWorksheet(wb, "Sheet1")!;
      const mismatches: string[] = [];
      cached.forEach((rgb, index) => {
        const fill = Cell.getFill(ws, `A${index + 1}`);
        const color = fill?.type === "pattern" ? fill.fgColor : undefined;
        const resolved = Workbook.resolveColor(wb, color);
        if (resolved !== rgb) {
          mismatches.push(
            `A${index + 1} ${JSON.stringify(color)}: Excel ${rgb}, resolved ${resolved}`
          );
        }
      });
      expect(cached).toHaveLength(2400);
      expect(mismatches).toEqual([]);
    }
  );
});

/** The RGB Excel cached beside each cell's fill colour, row by row, read straight off `styles.bin` and the sheet. */
function cachedFillColors(xlsb: Uint8Array): string[] {
  const parts = unpackZipSync(xlsb);
  const fills: Uint8Array[] = [];
  const cellXfFills: number[] = [];
  let inCellXfs = false;
  for (const record of iterateBiffRecords(parts.get("xl/styles.bin")!.data, "xl/styles.bin")) {
    const name = recordSpec(record.id)?.name;
    if (name === "BrtFill") {
      fills.push(record.payload);
    } else if (name === "BrtBeginCellXFs") {
      inCellXfs = true;
    } else if (name === "BrtEndCellXFs") {
      inCellXfs = false;
    } else if (name === "BrtXF" && inCellXfs) {
      // `iFill`, at offset 6 (after `ixfParent`, `iFmt` and `iFont`).
      cellXfFills.push(record.payload[6]! | (record.payload[7]! << 8));
    }
  }
  const sheet = parts.get("xl/worksheets/sheet1.bin")!.data;
  const colors: string[] = [];
  for (const record of iterateBiffRecords(sheet, "xl/worksheets/sheet1.bin")) {
    if (recordSpec(record.id)?.name === "BrtCellBlank") {
      // `Cell`: column (u32), then `iStyleRef` in the low 24 bits.
      const xf = record.payload[4]! | (record.payload[5]! << 8) | (record.payload[6]! << 16);
      // The fill's foreground `BrtColor` follows its `fls` (u32); its RGB is bytes 4–6.
      const color = fills[cellXfFills[xf]!]!.subarray(4, 12);
      colors.push(
        [...color.subarray(4, 7)].map(b => b.toString(16).padStart(2, "0").toUpperCase()).join("")
      );
    }
  }
  return colors;
}
