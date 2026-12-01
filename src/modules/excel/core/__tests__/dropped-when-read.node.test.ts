/**
 * What a read dropped is reported again by every write, and refused by the default `unsupported: "error"` — but only
 * what it genuinely dropped, and only while the sheet it was on is still there.
 */
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { Cell, Workbook, Worksheet } from "@excel";
import { ExcelLimitExceededError, ExcelUnsupportedFeatureError } from "@excel/errors";
import { describe, expect, it } from "vitest";

const xlsb = (name: string): Uint8Array =>
  readFileSync(fileURLToPath(new URL(`../../xlsb/__tests__/data/${name}`, import.meta.url)));
const text = (name: string): Uint8Array =>
  readFileSync(fileURLToPath(new URL(`../../xls/__tests__/data/text/${name}`, import.meta.url)));

async function refusal(promise: Promise<unknown>): Promise<readonly string[]> {
  const error = await promise.then(
    () => undefined,
    (caught: unknown) => caught
  );
  expect(error).toBeInstanceOf(ExcelUnsupportedFeatureError);
  return (error as ExcelUnsupportedFeatureError & { items: readonly string[] }).items;
}

describe("dropped when read", () => {
  it.each(["formula-edges.excel.xlsb", "future-functions.excel.xlsb"])(
    "writes an edited %s, whose report names only what the read kept",
    async name => {
      const wb = await Workbook.read(xlsb(name), { format: "xlsb" });
      const [ws] = Workbook.getWorksheets(wb);
      Cell.setValue(ws!, "Z99", "edited");
      await expect(Workbook.toBuffer(wb, { format: "xlsb" })).resolves.toBeInstanceOf(Uint8Array);
      await expect(Workbook.toBuffer(wb, { format: "xlsx" })).resolves.toBeInstanceOf(Uint8Array);
    }
  );

  it.each(["bare-table.xls", "unmarked-values.xls", "spreadsheetml-page-setup.xml"])(
    "writes %s back, whose read reports what it kept",
    async name => {
      const wb = await Workbook.read(text(name), { format: "xls" });
      await expect(Workbook.toBuffer(wb, { format: "xlsx" })).resolves.toBeInstanceOf(Uint8Array);
      await expect(Workbook.toBuffer(wb, { format: "xls" })).resolves.toBeInstanceOf(Uint8Array);
    }
  );

  it("refuses what the read dropped, under the sheet's current name, until the sheet is removed", async () => {
    const wb = await Workbook.read(text("spreadsheetml-2003.xml"), { format: "xls" });
    expect(await refusal(Workbook.toBuffer(wb, { format: "xlsx" }))).toEqual([
      "Data: conditional formatting (dropped when read)"
    ]);

    const data = Workbook.getWorksheet(wb, "Data")!;
    Worksheet.setName(data, "Renamed");
    expect(await refusal(Workbook.toBuffer(wb, { format: "xlsx" }))).toEqual([
      "Renamed: conditional formatting (dropped when read)"
    ]);
    // A sheet that takes the old name later does not inherit the record.
    if (Workbook.getWorksheet(wb, "Data") === undefined) {
      Workbook.addWorksheet(wb, "Data");
    }
    expect(await refusal(Workbook.toBuffer(wb, { format: "xlsx" }))).toEqual([
      "Renamed: conditional formatting (dropped when read)"
    ]);

    await expect(
      Workbook.toBuffer(wb, { format: "xlsx", unsupported: "ignore" })
    ).resolves.toBeInstanceOf(Uint8Array);

    Workbook.removeWorksheet(wb, data.id);
    await expect(Workbook.toBuffer(wb, { format: "xlsx" })).resolves.toBeInstanceOf(Uint8Array);
  });

  it("anchors a loss to the sheet the reader found it on, not to a sheet whose name its wording starts with", async () => {
    // A workbook-level loss worded `name Foo: …` beside a sheet named `name Foo`, and a sheet-level one on `Data`
    // beside a sheet named `D`: attributing by the wording put the first on the sheet and lost it with the sheet.
    const xml = `<?xml version="1.0"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Names><NamedRange ss:Name="Foo" ss:RefersTo="=R2000000C1"/></Names>
 <Worksheet ss:Name="name Foo"><Table><Row><Cell><Data ss:Type="Number">1</Data></Cell></Row></Table></Worksheet>
 <Worksheet ss:Name="D"><Table><Row><Cell><Data ss:Type="Number">1</Data></Cell></Row></Table></Worksheet>
 <Worksheet ss:Name="Data" ss:Protected="1"><Table><Row><Cell><Data ss:Type="Number">1</Data></Cell></Row></Table></Worksheet>
</Workbook>`;
    const wb = await Workbook.read(new TextEncoder().encode(xml), { format: "xls" });
    const items = [
      "Data: sheet protection (dropped when read)",
      "name Foo: reference R2000000C1 is outside the grid, read as #REF! (dropped when read)"
    ];
    expect(await refusal(Workbook.toBuffer(wb, { format: "xlsx" }))).toEqual(items);
    Workbook.removeWorksheet(wb, Workbook.getWorksheet(wb, "name Foo")!.id);
    Workbook.removeWorksheet(wb, Workbook.getWorksheet(wb, "D")!.id);
    expect(await refusal(Workbook.toBuffer(wb, { format: "xlsx" }))).toEqual(items);
  });

  it("travels with a clone of the model, and not with a model built by hand", async () => {
    const wb = await Workbook.read(text("spreadsheetml-2003.xml"), { format: "xls" });
    const clone = Workbook.create();
    Workbook.setModel(clone, Workbook.getModel(wb));
    expect(await refusal(Workbook.toBuffer(clone, { format: "xlsx" }))).toEqual([
      "Data: conditional formatting (dropped when read)"
    ]);

    const { droppedWhenRead: _dropped, readLost: _lost, ...handBuilt } = Workbook.getModel(wb);
    const rebuilt = Workbook.create();
    Workbook.setModel(rebuilt, handBuilt as never);
    await expect(Workbook.toBuffer(rebuilt, { format: "xlsx" })).resolves.toBeInstanceOf(
      Uint8Array
    );
  });
});

describe(".xls read limits", () => {
  const biff = (): Uint8Array =>
    readFileSync(
      fileURLToPath(new URL("../../xls/__tests__/data/excel-features.xls", import.meta.url))
    );

  it("holds a BIFF8 file's compound-file streams to the zip limits", async () => {
    const error = await Workbook.read(biff(), { format: "xls", zip: { maxEntrySize: 64 } }).then(
      () => undefined,
      (caught: unknown) => caught
    );
    expect(error).toBeInstanceOf(ExcelLimitExceededError);
    expect((error as ExcelLimitExceededError).limit).toBe("maxEntrySize");
    await expect(
      Workbook.read(biff(), { format: "xls", zip: { maxEntries: 1 } })
    ).rejects.toMatchObject({ limit: "maxEntries" });
    await expect(Workbook.read(biff(), { format: "xls" })).resolves.toBeDefined();
  });
});
