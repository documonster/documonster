/**
 * A fitted row height is written as Excel writes one: unpinned.
 *
 * Excel marks a height a person set with `customHeight` (XLSX) or `fUnsynced` (XLSB, XLS), and works every other row's
 * height out again on open — measured: an `ht` of 45 on a one-line row opened as 15, and a wrapped two-line row with no
 * height opened at 32. `Row.autoFit` pinned its estimate, so Excel kept this library's metrics instead of its own (30
 * points where Excel for Mac fits 32) and stopped refitting the row as its content changed. And the XLSX reader took
 * Excel's own fitted heights for set ones, so a read-and-write pinned every row Excel had fitted.
 */
import { extractAll } from "@archive/unzip/extract";
import { Cell, Row, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

async function rowTags(bytes: Uint8Array): Promise<string[]> {
  const xml = new TextDecoder().decode(
    (await extractAll(bytes)).get("xl/worksheets/sheet1.xml")!.data
  );
  return [...xml.matchAll(/<row [^>]*>/g)].map(match => match[0]);
}

function fitted(): Workbook.Handle {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Cell.setValue(ws, "A1", "two\nlines");
  Cell.setStyle(ws, "A1", { alignment: { wrapText: true } });
  Row.autoFit(ws, 1);
  Row.setHeight(ws, 2, 144);
  return wb;
}

describe("Row.autoFit", () => {
  it("writes its estimate without pinning it, and a set height pinned", async () => {
    const [first, second] = await rowTags(await Workbook.toBuffer(fitted()));
    expect(first).toMatch(/ht="30"/);
    expect(first).not.toMatch(/customHeight/);
    expect(second).toMatch(/ht="144" customHeight="1"/);
  });

  it.each(["xlsb", "xls"] as const)("leaves the binary flag clear in %s", async format => {
    // The binary readers keep only a set height, so the fitted one reads back as none and the set one as itself.
    const back = await Workbook.read(
      await Workbook.toBuffer(fitted(), { format, unsupported: "ignore" })
    );
    const ws = Workbook.getWorksheet(back, "S")!;
    expect(Row.getHeight(ws, 1)).toBeUndefined();
    expect(Row.getHeight(ws, 2)).toBe(144);
  });

  it("replaces a set height with a fitted one, as Excel's AutoFit does", () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "x");
    Row.setHeight(ws, 1, 144);
    Row.autoFit(ws, 1);
    expect(Row.getModel(ws, 1)).toMatchObject({ height: 15, customHeight: false });
  });
});

describe("an XLSX read", () => {
  it("keeps a height Excel fitted unpinned when it is written back", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "x");
    Row.autoFit(ws, 1);
    Row.setHeight(ws, 2, 144);
    const back = await Workbook.read(await Workbook.toBuffer(wb));
    const [first, second] = await rowTags(await Workbook.toBuffer(back));
    expect(first).not.toMatch(/customHeight/);
    expect(second).toMatch(/customHeight="1"/);
  });
});
