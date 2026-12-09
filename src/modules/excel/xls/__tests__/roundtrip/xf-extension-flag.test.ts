import { readCfb } from "@archive/cfb/cfb";
import { Cell, Workbook } from "@excel/index";
import { iterateBiffRecords } from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";
import { describe, expect, it } from "vitest";

/**
 * `fHasXFExt` (bit 25 of an `XF`'s fill dword, [MS-XLS] 2.4.353). Excel honours an `XFExt` by it: with the bit clear it
 * showed the palette's entry for the cell — exact while the 56 entries last, the nearest colour after. Measured with
 * Excel for Mac 16.115.3 on 600 distinct theme tints: 172 of 200 cells showed another cell's colour before, all 600
 * their own after.
 */
describe("an .xls XF with an XFExt", () => {
  it("says so, for every XF the writer writes one for", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    for (let row = 1; row <= 80; row++) {
      Cell.setFill(ws, `A${row}`, {
        type: "pattern",
        pattern: "solid",
        fgColor: { theme: 4, tint: row / 100 }
      });
    }
    const stream = readCfb(
      await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" })
    ).find(entry => /Workbook$/.test(entry.name))!.data;
    const xfs: Uint8Array[] = [];
    const extended = new Set<number>();
    for (const record of iterateBiffRecords(stream, "Workbook")) {
      const payload = record.fragments[0]!;
      if (record.id === BiffId.XF) {
        xfs.push(payload);
      } else if (record.id === BiffId.XFExt) {
        extended.add(payload[14]! | (payload[15]! << 8));
      }
    }
    expect(extended.size).toBeGreaterThan(80);
    const flagged = xfs.flatMap((xf, index) =>
      (new DataView(xf.buffer, xf.byteOffset + 14, 4).getUint32(0, true) >>> 25) & 1 ? [index] : []
    );
    expect(flagged).toEqual([...extended].sort((a, b) => a - b));
  });
});
