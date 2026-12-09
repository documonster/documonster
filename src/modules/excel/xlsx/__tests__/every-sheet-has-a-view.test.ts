/**
 * Every worksheet an XLSX writer produces declares a view (issue #289).
 *
 * `<sheetViews>` is optional in `CT_Worksheet`, and both writers left it out of a sheet that set nothing about its view.
 * Excel for Windows then reads the sheet's row heights at the screen's scale rather than in points: at 125% display
 * scaling a 144-point row opened at about 115, a 409-point one at 327 and an auto-fitted 30-point one at 24 — so wrapped
 * text was clipped — and saving kept the shrunken heights. The same was reported against Open-XML-SDK (#137: 100
 * points opened at 66.7 at 150%), and closed there by the observation that the sheet had no `<sheetViews>`.
 *
 * Excel writes a view for every sheet, and so do the XLSB and XLS writers here (`BrtBeginWsView` and `Window2` are
 * always emitted); only XLSX left it out. Excel for Mac has no display scaling to apply and shows the heights either
 * way, which is why the test below asserts the file rather than a measurement.
 */
import { extractAll } from "@archive/unzip/extract";
import { Row, Stream, Workbook, Worksheet } from "@excel";
import { describe, expect, it } from "vitest";

/** Each worksheet part's text, by path. */
async function sheetParts(bytes: Uint8Array): Promise<Map<string, string>> {
  const parts = await extractAll(bytes);
  return new Map(
    [...parts]
      .filter(([path]) => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
      .map(([path, entry]) => [path, new TextDecoder().decode(entry.data)])
  );
}

const VIEW = /<sheetViews><sheetView [^>]*workbookViewId="0"[^>]*\/?>/;

describe("a worksheet that sets nothing about its view", () => {
  it("is written with one, by the buffered writer", async () => {
    const wb = Workbook.create();
    for (const name of ["A", "B", "C"]) {
      const ws = Workbook.addWorksheet(wb, name);
      Worksheet.addAoa(ws, [["x"]]);
      Row.setHeight(ws, 1, 144);
    }
    const parts = await sheetParts(await Workbook.toBuffer(wb));
    expect(parts.size).toBe(3);
    for (const xml of parts.values()) {
      expect(xml).toMatch(VIEW);
      expect(xml).toContain('ht="144" customHeight="1"');
    }
  });

  it("is written with one, by the streaming writer", async () => {
    const writer = new Stream.WorkbookWriter({});
    for (const name of ["A", "B"]) {
      const ws = Workbook.addWorksheet(writer, name);
      ws.addRow(["x"]);
      ws.commit();
    }
    const parts = await sheetParts(await writer.toBuffer());
    expect(parts.size).toBe(2);
    for (const xml of parts.values()) {
      expect(xml).toMatch(VIEW);
    }
  });

  it("reads back as the view Excel would write, and no pane", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "A");
    const back = await Workbook.read(await Workbook.toBuffer(wb));
    expect(Worksheet.getPanes(Workbook.getWorksheet(back, "A")!)).toBeUndefined();
  });
});

describe("Row.setHeight", () => {
  it("takes the 409.5 points Excel keeps, which it refused", async () => {
    // Microsoft documents 409; Excel accepts 409.5 and stores anything taller as 409.5 (measured).
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "A");
    Row.setHeight(ws, 1, 409.5);
    const back = await Workbook.read(await Workbook.toBuffer(wb));
    expect(Row.getHeight(Workbook.getWorksheet(back, "A")!, 1)).toBe(409.5);
  });
});
