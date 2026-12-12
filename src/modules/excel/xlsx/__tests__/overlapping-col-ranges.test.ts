/**
 * Two `<col>` ranges covering the same column: Excel applies them in the order the file lists them, so the later one
 * describes the column (issue #297). The reader sorted them by `min` and let the first win, so a file giving `A:D` a
 * width and then hiding `B:C` read all four as visible — and a save un-hid them.
 */
import { Archive } from "@archive";
import { Cell, Column, Workbook } from "@excel";
import { encodeBiffRecord, iterateBiffRecords } from "@excel/xlsb/binary";
import { requireRecordSpec } from "@excel/xlsb/spec/records";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

async function unpacked(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  const files = await Archive.unpackZip(bytes);
  return new Map([...files].map(([path, entry]) => [path, entry.data]));
}

/** An XLSX whose sheet carries `cols` as written. */
async function withCols(cols: string): Promise<Uint8Array> {
  const handle = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(handle, "Sheet1"), "D1", 1);
  const entries = await unpacked(await Workbook.toBuffer(handle));
  const sheet = new TextDecoder()
    .decode(entries.get("xl/worksheets/sheet1.xml"))
    .replace("<sheetData>", `<cols>${cols}</cols><sheetData>`);
  entries.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  return Archive.packZip(entries);
}

const COLUMNS = ["A", "B", "C", "D"];

function hiddenOf(workbook: Workbook.Handle): boolean[] {
  const sheet = Workbook.getWorksheet(workbook, "Sheet1")!;
  return COLUMNS.map(col => Column.isHidden(sheet, col));
}

function widthsOf(workbook: Workbook.Handle): (number | undefined)[] {
  const sheet = Workbook.getWorksheet(workbook, "Sheet1")!;
  return COLUMNS.map(col => Column.getWidth(sheet, col));
}

describe("overlapping <col> ranges", () => {
  it("hides the columns a later range hides, and a save keeps them hidden", async () => {
    const workbook = await Workbook.read(
      await withCols(
        '<col min="1" max="4" width="15" customWidth="1"/><col min="2" max="3" width="15" hidden="1" customWidth="1"/>'
      )
    );
    expect(hiddenOf(workbook)).toEqual([false, true, true, false]);
    const again = await Workbook.read(await Workbook.toBuffer(workbook));
    expect(hiddenOf(again)).toEqual([false, true, true, false]);
    expect(widthsOf(again)).toEqual([15, 15, 15, 15]);
  });

  it("takes a later range's width", async () => {
    const workbook = await Workbook.read(
      await withCols(
        '<col min="1" max="4" width="15" customWidth="1"/><col min="2" max="3" width="30" customWidth="1"/>'
      )
    );
    expect(widthsOf(workbook)).toEqual([15, 30, 30, 15]);
  });

  it("shows the columns a later range shows", async () => {
    const workbook = await Workbook.read(
      await withCols(
        '<col min="1" max="4" width="15" hidden="1" customWidth="1"/><col min="2" max="3" width="15" customWidth="1"/>'
      )
    );
    expect(hiddenOf(workbook)).toEqual([true, false, false, true]);
  });

  it("goes by the order of the elements, not by min", async () => {
    const workbook = await Workbook.read(
      await withCols(
        '<col min="2" max="3" width="15" hidden="1" customWidth="1"/><col min="1" max="4" width="15" customWidth="1"/>'
      )
    );
    expect(hiddenOf(workbook)).toEqual([false, false, false, false]);
  });

  it("still reads ranges listed out of order", async () => {
    const workbook = await Workbook.read(
      await withCols(
        '<col min="3" max="4" width="20" hidden="1" customWidth="1"/><col min="1" max="2" width="10" customWidth="1"/>'
      )
    );
    expect(hiddenOf(workbook)).toEqual([false, false, true, true]);
    expect(widthsOf(workbook)).toEqual([10, 10, 20, 20]);
  });

  it("applies overlapping BrtColInfo records the same way", async () => {
    const handle = Workbook.create();
    const sheet = Workbook.addWorksheet(handle, "Sheet1");
    Cell.setValue(sheet, "D1", 1);
    const entries = await unpacked(await Workbook.toBuffer(handle, { format: "xlsb" }));
    const part = entries.get("xl/worksheets/sheet1.bin")!;

    // `BrtColInfo` (MS-XLSB 2.4.45): colFirst, colLast, width in 1/256ths, ixfe, flags (`fHidden` 0, `fUserSet` 1).
    const id = (name: string) => requireRecordSpec(name).id;
    const colInfo = (first: number, last: number, width: number, flags: number) =>
      encodeBiffRecord(
        id("BrtColInfo"),
        new BinaryWriter()
          .writeUint32(first)
          .writeUint32(last)
          .writeUint32(width * 256)
          .writeUint32(0)
          .writeUint16(flags)
          .toUint8Array()
      );
    const block = concatUint8Arrays([
      encodeBiffRecord(id("BrtBeginColInfos")),
      colInfo(0, 3, 15, 0b11),
      colInfo(1, 2, 30, 0b10),
      encodeBiffRecord(id("BrtEndColInfos"))
    ]);
    // `BrtBeginColInfos` goes before the sheet data.
    const records = [...iterateBiffRecords(part, "sheet1")];
    const existing = records.find(entry => entry.id === id("BrtBeginColInfos"));
    expect(existing).toBeUndefined();
    const data = records.find(entry => entry.id === id("BrtBeginSheetData"))!;
    entries.set(
      "xl/worksheets/sheet1.bin",
      concatUint8Arrays([part.subarray(0, data.offset), block, part.subarray(data.offset)])
    );

    const workbook = await Workbook.read(await Archive.packZip(entries));
    expect(hiddenOf(workbook)).toEqual([true, false, false, true]);
    expect(widthsOf(workbook)).toEqual([15, 30, 30, 15]);
  });
});
