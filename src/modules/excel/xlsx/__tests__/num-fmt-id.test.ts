import { zip } from "@archive/create-archive";
import { extractAll } from "@archive/unzip/extract";
import { cellGetValue, type CellData } from "@excel/core/cell";
import { Cell, Column, ConditionalFormatting, Range, Row, Table, Workbook } from "@excel/index";
import { WorkbookReader } from "@excel/stream/workbook-reader";
import type { Style } from "@excel/types";
import { shownCodeOfNumFmtId } from "@excel/utils/display-locale";
import { iterateInterpretableRecords } from "@excel/xlsb/binary";
import { recordSpec } from "@excel/xlsb/spec/records";
import { describe, expect, it } from "vitest";

/**
 * A built-in number format with no one format code — 14 and 22 the short date, 5–8 currencies, 41–44 accounting, 27–36
 * and 50–81 East Asian and Thai formats, each shown in the reader's locale — used to be dropped on read: the cell read
 * as General and was written back as General. It is the style's `numFmtId` instead, and written back by it; a reserved
 * id no Excel defines is set aside and reported (see `num-fmt-id.ts`).
 */

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** cellXfs: 0 General, 1 currency (7), 2 East Asian date (30), 3 a custom id with no `<numFmt>`, 4 `0.00`. */
const STYLES = `<?xml version="1.0"?><styleSheet xmlns="${MAIN}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="2"><xf numFmtId="0"/><xf numFmtId="7"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="7"/><xf numFmtId="30"/><xf numFmtId="170"/><xf numFmtId="2"/></cellXfs><cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Money" xfId="1"/></cellStyles></styleSheet>`;

async function workbookWith(sheet: string, styles = STYLES): Promise<Uint8Array> {
  const archive = zip();
  const files: Record<string, string> = {
    "[Content_Types].xml": `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    "_rels/.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    "xl/styles.xml": styles,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet xmlns="${MAIN}">${sheet}</worksheet>`
  };
  for (const [name, text] of Object.entries(files)) {
    archive.add(name, new TextEncoder().encode(text));
  }
  return archive.toBuffer();
}

const SHEET =
  '<cols><col min="3" max="3" width="9" style="2"/></cols><sheetData>' +
  '<row r="1"><c r="A1" s="1"><v>12.5</v></c><c r="B1" s="3"><v>1</v></c><c r="D1" s="4"><v>2</v></c></row>' +
  '<row r="2" s="1" customFormat="1"><c r="A2"><v>1</v></c></row>' +
  "</sheetData>";

/** The `numFmtId` each written cell's `s` points at, by address, and the written cellXfs. */
async function writtenFormats(bytes: Uint8Array): Promise<Record<string, number>> {
  const parts = await extractAll(bytes);
  const text = (name: string) => new TextDecoder().decode(parts.get(name)!.data);
  const xfs = [...text("xl/styles.xml").matchAll(/<cellXfs[^>]*>(.*?)<\/cellXfs>/gs)][0]![1]!;
  const ids = [...xfs.matchAll(/<xf numFmtId="(\d+)"/g)].map(m => Number(m[1]));
  const formats: Record<string, number> = {};
  for (const [, r, s] of text("xl/worksheets/sheet1.xml").matchAll(
    /<c r="(\w+)"(?: s="(\d+)")?/g
  )) {
    formats[r!] = ids[Number(s ?? 0)]!;
  }
  return formats;
}

/** The `numFmtId` of each written named cell style's base xf, by name. */
async function namedStyleFormats(bytes: Uint8Array): Promise<Record<string, number>> {
  const styles = new TextDecoder().decode((await extractAll(bytes)).get("xl/styles.xml")!.data);
  const xfs = /<cellStyleXfs[^>]*>(.*?)<\/cellStyleXfs>/s.exec(styles)![1]!;
  const ids = [...xfs.matchAll(/<xf numFmtId="(\d+)"/g)].map(m => Number(m[1]));
  const formats: Record<string, number> = {};
  for (const [, name, xfId] of styles.matchAll(/<cellStyle name="([^"]+)" xfId="(\d+)"/g)) {
    if (name !== "Normal") {
      formats[name!] = ids[Number(xfId)]!;
    }
  }
  return formats;
}

/** A workbook whose A1 is a date this library wrote, so it reads back with the short date 14. */
async function bytesOfDate(): Promise<Uint8Array> {
  const wb = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", new Date(Date.UTC(2026, 8, 21)));
  return Workbook.toBuffer(wb);
}

describe("a built-in number format with no code", () => {
  it("reads as numFmtId, is not reported, and is written back by its id", async () => {
    const bytes = await workbookWith(SHEET);
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes);
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(Cell.getNumFmt(ws, "A1")).toBeUndefined();
    expect(Cell.findStyle(ws, "A1")?.numFmtId).toBe(7);
    expect(Column.findStyle(ws, 3)?.numFmtId).toBe(30);
    expect(Row.findStyle(ws, 2)?.numFmtId).toBe(7);
    expect(Workbook.getCellStyle(workbook, "Money")?.numFmtId).toBe(7);
    expect(unrecognizedValues).toEqual([]);
    expect(Workbook.discardUnrecognizedValues(workbook)).toBe(0);

    const written = await Workbook.toBuffer(workbook);
    expect(await writtenFormats(written)).toMatchObject({ A1: 7, D1: 2, A2: 0 });
    expect(await namedStyleFormats(written)).toEqual({ Money: 7 });
  });

  it("is shown as Excel in an English locale shows it, and is still written by its id", async () => {
    const bytes = await workbookWith(SHEET);
    for (const format of ["xlsx", "xlsb"] as const) {
      const source = await Workbook.read(bytes);
      const wb =
        format === "xlsx"
          ? source
          : await Workbook.read(await Workbook.toBuffer(source, { format }), { format });
      const ws = Workbook.getWorksheet(wb, "S")!;
      Cell.setValue(ws, "E2", -1234.5); // takes row 2's format, the currency
      Cell.setValue(ws, "C3", 45000);
      expect(Cell.getDisplayText(ws, "A1"), format).toBe("$12.50 ");
      expect(Cell.getDisplayText(ws, "E2"), format).toBe("($1,234.50)");
      expect(Cell.getDisplayText(ws, "C3"), format).toBe("3/15/23");
      expect(Cell.getNumFmt(ws, "A1"), format).toBeUndefined();
    }
    const wb = await Workbook.read(bytes);
    Cell.getDisplayText(Workbook.getWorksheet(wb, "S")!, "A1");
    expect((await writtenFormats(await Workbook.toBuffer(wb))).A1).toBe(7);
  });

  // What Excel wrote back for each id, saving a workbook of every kept one (an English locale).
  it("is shown in the form Excel writes it back as", () => {
    expect(shownCodeOfNumFmtId(7)).toBe('"$"#,##0.00_);\\("$"#,##0.00\\)');
    expect(shownCodeOfNumFmtId(65)).toBe(shownCodeOfNumFmtId(7));
    expect(shownCodeOfNumFmtId(23)).toBe("General");
    expect(shownCodeOfNumFmtId(30)).toBe("m/d/yy");
    expect(shownCodeOfNumFmtId(33)).toBe("h:mm:ss");
    expect(shownCodeOfNumFmtId(62)).toBe("#,##0.00");
    expect(shownCodeOfNumFmtId(78)).toBe("m/d/yy h:mm");
    expect(shownCodeOfNumFmtId(42)).toBe('_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)');
    expect(shownCodeOfNumFmtId(81)).toBe("mm:ss.0");
    expect(shownCodeOfNumFmtId(82)).toBeUndefined();
  });

  // An accounting id is the locale's, as a currency is: a file that names it bare — with no `<numFmt>` saying which
  // locale's form it means — keeps the id. It used to read as the Chinese code, whatever the file's locale.
  it("is what an accounting format named only by its id reads as", async () => {
    // cellXfs 5 and 6: the accounting format 42, and 47.
    const styles = STYLES.replace('<cellXfs count="5">', '<cellXfs count="7">').replace(
      "</cellXfs>",
      '<xf numFmtId="42"/><xf numFmtId="47"/></cellXfs>'
    );
    const bytes = await workbookWith(
      '<sheetData><row r="1"><c r="A1" s="5"><v>-1234.5</v></c><c r="B1" s="6"><v>45000.75</v></c></row></sheetData>',
      styles
    );
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes);
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(Cell.getNumFmt(ws, "A1")).toBeUndefined();
    expect(Cell.findStyle(ws, "A1")?.numFmtId).toBe(42);
    expect(unrecognizedValues).toEqual([]);
    expect(Cell.getDisplayText(ws, "A1")).toBe(" $(1,235)");
    expect(Cell.getNumFmt(ws, "B1")).toBe("mm:ss.0");
    expect(Cell.getDisplayText(ws, "B1")).toBe("00:00.0");
    expect((await writtenFormats(await Workbook.toBuffer(workbook))).A1).toBe(42);
  });

  it("is the format of a cell created later in its column or row", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET));
    const ws = Workbook.getWorksheet(wb, "S")!;
    Cell.setValue(ws, "C5", 3);
    Cell.setValue(ws, "D2", 4);
    expect(await writtenFormats(await Workbook.toBuffer(wb))).toMatchObject({ C5: 30, D2: 7 });
  });

  it("gives way to a numFmt that is set", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET));
    const ws = Workbook.getWorksheet(wb, "S")!;
    Cell.setNumFmt(ws, "A1", "0.00");
    expect(Cell.findStyle(ws, "A1")?.numFmtId).toBeUndefined();
    expect((await writtenFormats(await Workbook.toBuffer(wb))).A1).toBe(2);
    // Clearing the code clears the format: the id it replaced does not come back.
    Cell.setNumFmt(ws, "A1", undefined);
    expect((await writtenFormats(await Workbook.toBuffer(wb))).A1).toBe(0);
  });

  it("does not share an xf with General", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET));
    const ws = Workbook.getWorksheet(wb, "S")!;
    Cell.setValue(ws, "E1", 1);
    expect(await writtenFormats(await Workbook.toBuffer(wb))).toMatchObject({ A1: 7, E1: 0 });
  });

  it("is written back for a range of styled blanks", async () => {
    const bytes = await workbookWith(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c></row>' +
        '<row r="5"><c r="A5" s="1"/><c r="B5" s="1"/></row><row r="6"><c r="A6" s="1"/><c r="B6" s="1"/></row>' +
        "</sheetData>"
    );
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes, {
      blankCells: "collapse"
    });
    expect(unrecognizedValues).toEqual([]);
    expect(await writtenFormats(await Workbook.toBuffer(workbook))).toMatchObject({
      A5: 7,
      B6: 7
    });
  });

  it("is kept on the style the streaming reader yields", async () => {
    const reader = new WorkbookReader(await workbookWith(SHEET), {
      worksheets: "emit",
      styles: "cache"
    });
    const kept: Record<string, number | undefined> = {};
    for await (const ws of reader) {
      for await (const row of ws) {
        for (const cell of (row as { cells: ({ address: string; style: object } | undefined)[] })
          .cells) {
          if (cell) {
            kept[cell.address] = (cell.style as { numFmtId?: number }).numFmtId;
          }
        }
      }
    }
    expect(kept).toMatchObject({ A1: 7, D1: undefined });
  });

  it("survives a round trip through XLSB", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET));
    const xlsb = await Workbook.toBuffer(wb, { format: "xlsb" });
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(xlsb, {
      format: "xlsb"
    });
    expect(unrecognizedValues).toEqual([]);
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(Cell.findStyle(ws, "A1")?.numFmtId).toBe(7);
    expect(Column.findStyle(ws, 3)?.numFmtId).toBe(30);
    expect(Row.findStyle(ws, 2)?.numFmtId).toBe(7);
    expect(Workbook.getCellStyle(workbook, "Money")?.numFmtId).toBe(7);
    const written = await Workbook.toBuffer(workbook);
    expect(await writtenFormats(written)).toMatchObject({ A1: 7, D1: 2 });
    expect(await namedStyleFormats(written)).toEqual({ Money: 7 });
  });

  it("is set by a caller as numFmtId, and refused where it is not one", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", 3.5);
    Cell.setStyle(ws, "A1", { numFmtId: 7 });
    expect(Cell.getDisplayText(ws, "A1")).toBe("$3.50 ");
    expect(Cell.getDisplayText(ws, "A1", { locale: "en-GB" })).toBe("£3.50 ");
    Cell.setValue(ws, "A2", 1);
    Row.setStyle(ws, 2, { numFmt: "0.0" });
    Row.setStyle(ws, 2, { numFmtId: 42 });
    expect(Row.findStyle(ws, 2)).toEqual({ numFmtId: 42 });
    expect(Cell.findStyle(ws, "A2")?.numFmt).toBeUndefined();
    Workbook.addCellStyle(wb, "Money", { numFmtId: 8 });
    expect(await writtenFormats(await Workbook.toBuffer(wb))).toMatchObject({ A1: 7, A2: 42 });
    expect(await namedStyleFormats(await Workbook.toBuffer(wb))).toEqual({ Money: 8 });

    for (const bad of [15, 0, 100, 164, 7.5, "7"]) {
      expect(() => Cell.setStyle(ws, "A1", { numFmtId: bad as number }), String(bad)).toThrow(
        /style\.numFmtId must be a built-in number format with no format code/
      );
    }
    // A style that states both has the code as its format, as a live style edited in place does.
    Cell.setStyle(ws, "A1", { numFmt: "0.00", numFmtId: 7 });
    expect(Cell.findStyle(ws, "A1")).toEqual({ numFmt: "0.00" });
    Row.setStyle(ws, 2, { numFmt: "0.0", numFmtId: 7 });
    expect(Row.findStyle(ws, 2)).toEqual({ numFmt: "0.0" });
  });

  // `numFmt` and `numFmtId` are one setting in two forms: whatever sets one leaves the style without the other.
  it("is replaced by a code set on the cell, row, column or range, and replaces one", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    for (const address of ["A1", "B2", "C3", "D4"]) {
      Cell.setValue(ws, address, 1);
      Cell.setStyle(ws, address, { numFmtId: 7 });
    }
    Row.setStyle(ws, 2, { numFmtId: 7 });
    Column.setStyle(ws, 3, { numFmtId: 7 });
    Cell.setNumFmt(ws, "A1", "0.0");
    Row.setNumFmt(ws, 2, "0.0");
    Column.setNumFmt(ws, 3, "0.0");
    Range.setNumFmt(ws, "D4:D4", "0.0");
    for (const address of ["A1", "B2", "C3", "D4"]) {
      expect(Cell.findStyle(ws, address), address).toEqual({ numFmt: "0.0" });
    }
    expect(Row.findStyle(ws, 2)).toEqual({ numFmt: "0.0" });
    expect(Column.findStyle(ws, 3)).toEqual({ numFmt: "0.0" });

    Cell.setStyle(ws, "A1", { numFmtId: 14 });
    Row.setStyle(ws, 2, { numFmtId: 14 });
    Column.setStyle(ws, 3, { numFmtId: 14 });
    for (const address of ["A1", "B2", "C3"]) {
      expect(Cell.findStyle(ws, address), address).toEqual({ numFmtId: 14 });
    }
    expect(Row.findStyle(ws, 2)).toEqual({ numFmtId: 14 });
    expect(Column.findStyle(ws, 3)).toEqual({ numFmtId: 14 });
    // A value whose kind a format records leaves a format the cell has alone, an id as a code.
    Cell.setDateParts(ws, "A1", { hour: 9, minute: 30 });
    expect(Cell.findStyle(ws, "A1")).toEqual({ numFmtId: 14 });
  });

  it("is a row's format where the column has another, before and after its cell exists", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Column.setNumFmt(ws, 2, "0.00");
    Row.setStyle(ws, 3, { numFmtId: 14 });
    // The row's wins, as it does for a code: absent, the cell reads no code — not the column's.
    expect(Cell.getNumFmt(ws, "B3")).toBeUndefined();
    Cell.setValue(ws, "B3", 46286);
    expect(Cell.findStyle(ws, "B3")).toEqual({ numFmtId: 14 });
    expect(Cell.getDisplayText(ws, "B3")).toBe("9/21/26");
    expect(Cell.getNumFmt(ws, "B4")).toBe("0.00");
  });

  // A live style is edited without the setters' check. Written as it is, such an id would name a format the file does
  // not define, which reads back as General — so the writer refuses it, in every container.
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "is refused by a %s write where a live style's edit made it one the setters refuse",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 42);
      Cell.setValue(ws, "B1", 42);
      Cell.setStyle(ws, "B1", { numFmtId: 7 }); // registered first, so a memo cannot answer for A1
      Cell.getStyle(ws, "A1").numFmtId = 164;
      await expect(Workbook.toBuffer(wb, { format })).rejects.toThrow(
        /style\.numFmtId must be a built-in number format with no format code/
      );
    }
  );

  // Editing a live style's code in place is what `Cell.getStyle` is for; a read date's id must not get in its way.
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "gives way, in a %s write, to a code a live style's edit set beside it",
    async format => {
      const read = await Workbook.read(await bytesOfDate());
      const ws = Workbook.getWorksheet(read, "S")!;
      Cell.getStyle(ws, "A1").numFmt = "0.00";
      const back = Workbook.getWorksheet(
        await Workbook.read(await Workbook.toBuffer(read, { format }), { format }),
        "S"
      )!;
      expect(Cell.findStyle(back, "A1")).toMatchObject({ numFmt: "0.00" });
      expect(Cell.findStyle(back, "A1")?.numFmtId).toBeUndefined();
    }
  );

  // A model given to `Workbook.setModel` reaches the writers without the setters. A `<dxf>` or a `BrtDXF` has nowhere to
  // put an id, and the XLSX writer used to write `<dxf/>` for one, dropping the format without a word.
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "is refused by a %s write in a differential format a model carries",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      ConditionalFormatting.add(ws, {
        ref: "A1:A9",
        rules: [
          { type: "cellIs", operator: "greaterThan", formulae: [1], style: { numFmt: "0.0" } }
        ]
      });
      const model = Workbook.getModel(wb);
      const rule = model.worksheets[0]!.conditionalFormattings![0]!.rules[0]! as {
        style: Partial<Style>;
      };
      rule.style = { numFmtId: 14 };
      Workbook.setModel(wb, model);
      await expect(Workbook.toBuffer(wb, { format })).rejects.toThrow(
        /style\.numFmtId must be absent: a differential format/
      );
    }
  );

  it.each(["xlsx", "xlsb"] as const)(
    "is refused by a %s write in the workbook's differential formats",
    async format => {
      const wb = Workbook.create();
      Workbook.addWorksheet(wb, "S");
      const model = Workbook.getModel(wb);
      model.dxfs = [{ numFmtId: 14 }];
      Workbook.setModel(wb, model);
      await expect(Workbook.toBuffer(wb, { format })).rejects.toThrow(
        /style\.numFmtId must be absent: a differential format/
      );
    }
  );

  it("is refused in a differential format, which states a code", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    expect(() =>
      ConditionalFormatting.add(ws, {
        ref: "A1:A9",
        rules: [{ type: "cellIs", operator: "greaterThan", formulae: [1], style: { numFmtId: 14 } }]
      })
    ).toThrow(/rules\[0\]\.style\.numFmtId must be absent: a differential format/);
    expect(() =>
      Table.add(ws, {
        name: "T",
        ref: "C1",
        headerRow: true,
        columns: [{ name: "When", style: { numFmtId: 14 } }],
        rows: [[1]]
      })
    ).toThrow(/columns\[0\]\.style\.numFmtId must be absent/);
  });

  it("makes a number a date when it shows a date in every locale, in both containers", async () => {
    const bytes = await workbookWith(
      '<sheetData><row r="1"><c r="A1" s="2"><v>45000</v></c><c r="B1" s="1"><v>45000</v></c>' +
        '<c r="C1" s="2"><f>45000</f><v>45000</v></c></row></sheetData>'
    );
    const date = new Date(Date.UTC(2023, 2, 15));
    for (const ws of [
      Workbook.getWorksheet(await Workbook.read(bytes), "S")!,
      Workbook.getWorksheet(
        await Workbook.read(
          await Workbook.toBuffer(await Workbook.read(bytes), { format: "xlsb" }),
          { format: "xlsb" }
        ),
        "S"
      )!
    ]) {
      expect(Cell.getValue(ws, "A1")).toEqual(date);
      expect(Cell.getValue(ws, "B1")).toBe(45000);
      expect(Cell.getValue(ws, "C1")).toEqual({ formula: "45000", result: date });
    }
    const written = await Workbook.toBuffer(await Workbook.read(bytes));
    expect(await writtenFormats(written)).toMatchObject({ A1: 30, C1: 30 });

    // The streaming reader of either container reads it so too.
    for (const format of ["xlsx", "xlsb"] as const) {
      const input =
        format === "xlsx"
          ? bytes
          : await Workbook.toBuffer(await Workbook.read(bytes), { format: "xlsb" });
      const values: Record<string, unknown> = {};
      for await (const ws of new WorkbookReader(input, { worksheets: "emit", styles: "cache" })) {
        for await (const row of ws) {
          for (const cell of (row as { cells: (CellData | undefined)[] }).cells) {
            if (cell) {
              values[cell.address] = cellGetValue(cell);
            }
          }
        }
      }
      expect(values, format).toMatchObject({ A1: date, B1: 45000 });
    }
  });

  // The Thai formats 71–81 are dates and times in the one locale that defines them (`ว/ด/ปปปป`, `ช:นน`), and Excel
  // shows them as dates and times in every other.
  it("makes a number a date under a Thai date or time id", async () => {
    const styles = STYLES.replace('<cellXfs count="5">', '<cellXfs count="7">').replace(
      "</cellXfs>",
      '<xf numFmtId="71"/><xf numFmtId="75"/></cellXfs>'
    );
    const ws = Workbook.getWorksheet(
      await Workbook.read(
        await workbookWith(
          '<sheetData><row r="1"><c r="A1" s="5"><v>45000</v></c><c r="B1" s="6"><v>0.75</v></c></row></sheetData>',
          styles
        )
      ),
      "S"
    )!;
    expect(Cell.getValue(ws, "A1")).toEqual(new Date(Date.UTC(2023, 2, 15)));
    expect(Cell.getValue(ws, "B1")).toBeInstanceOf(Date);
    expect(Cell.getDisplayText(ws, "A1", { locale: "th-TH" })).toBe("๑๕/๓/๒๕๖๖");
  });
});

// A reserved id no Excel defines a format for names something this library does not know: it is set aside, written
// back, reported and dropped by discardUnrecognizedValues — the values that are unknown, and only those.
describe("a reserved built-in number format id no Excel defines", () => {
  /** {@link STYLES} with 100 for the currency 7 and 101 for the East Asian date 30. */
  const UNKNOWN_STYLES = STYLES.replace(/numFmtId="7"/g, 'numFmtId="100"').replace(
    'numFmtId="30"',
    'numFmtId="101"'
  );

  it("is set aside, reported where it is, and written back by its id", async () => {
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(
      await workbookWith(SHEET, UNKNOWN_STYLES)
    );
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(Cell.findStyle(ws, "A1")?.numFmt).toBeUndefined();
    expect(Cell.findStyle(ws, "A1")?.numFmtId).toBeUndefined();
    expect(unrecognizedValues).toEqual([
      { path: 'cellStyles["Money"].numFmt', value: "100" },
      { sheet: "S", path: "C:C.style.numFmt", value: "101" },
      { sheet: "S", path: "A1.style.numFmt", value: "100" },
      { sheet: "S", path: "2:2.style.numFmt", value: "100" }
    ]);
    expect(Workbook.listUnrecognizedValues(workbook)).toEqual(unrecognizedValues);
    const written = await Workbook.toBuffer(workbook);
    expect(await writtenFormats(written)).toMatchObject({ A1: 100, D1: 2, A2: 0 });
    expect(await namedStyleFormats(written)).toEqual({ Money: 100 });
  });

  it("is dropped by discardUnrecognizedValues, as the filter chooses", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET, UNKNOWN_STYLES));
    expect(
      Workbook.discardUnrecognizedValues(wb, { filter: v => v.path === "A1.style.numFmt" })
    ).toBe(1);
    expect(Workbook.listUnrecognizedValues(wb).map(v => v.path)).toEqual([
      'cellStyles["Money"].numFmt',
      "C:C.style.numFmt",
      "2:2.style.numFmt"
    ]);
    expect((await writtenFormats(await Workbook.toBuffer(wb))).A1).toBe(0);
    expect(
      Workbook.discardUnrecognizedValues(wb, { filter: v => v.path.startsWith("cellStyles") })
    ).toBe(1);
    expect(await namedStyleFormats(await Workbook.toBuffer(wb))).toEqual({ Money: 0 });
  });

  it("is reported for a range of styled blanks, and written back", async () => {
    const bytes = await workbookWith(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c></row>' +
        '<row r="5"><c r="A5" s="1"/><c r="B5" s="1"/></row><row r="6"><c r="A6" s="1"/><c r="B6" s="1"/></row>' +
        "</sheetData>",
      UNKNOWN_STYLES
    );
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes, {
      blankCells: "collapse"
    });
    expect(unrecognizedValues).toContainEqual({
      sheet: "S",
      path: "A5:B6.style.numFmt",
      value: "100"
    });
    expect(await writtenFormats(await Workbook.toBuffer(workbook))).toMatchObject({
      A5: 100,
      B6: 100
    });
  });

  it("gives way to a numFmtId that is set, as to a numFmt", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET, UNKNOWN_STYLES));
    const ws = Workbook.getWorksheet(wb, "S")!;
    Cell.setStyle(ws, "A1", { numFmtId: 14 });
    expect(Workbook.listUnrecognizedValues(wb).map(v => v.path)).not.toContain("A1.style.numFmt");
    expect((await writtenFormats(await Workbook.toBuffer(wb))).A1).toBe(14);
  });

  it("survives a round trip through XLSB, and goes with a style copied to another cell", async () => {
    const wb = await Workbook.read(await workbookWith(SHEET, UNKNOWN_STYLES));
    const ws = Workbook.getWorksheet(wb, "S")!;
    Cell.setValue(ws, "F1", 1);
    Cell.setStyle(ws, "F1", Cell.findStyle(ws, "A1")!);
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(
      await Workbook.toBuffer(wb, { format: "xlsb" }),
      { format: "xlsb" }
    );
    expect(unrecognizedValues).toEqual(
      expect.arrayContaining([
        { sheet: "S", path: "A1.style.numFmt", value: "100" },
        { sheet: "S", path: "F1.style.numFmt", value: "100" },
        { sheet: "S", path: "C:C.style.numFmt", value: "101" }
      ])
    );
    expect(await writtenFormats(await Workbook.toBuffer(workbook))).toMatchObject({
      A1: 100,
      F1: 100
    });
  });
});

// Issue #278. Excel shows 14 and 22 in the reader's short date — `9/21/26` and `9/21/26 18:00` in Excel for Mac in the
// US — so neither has one code. Holding 14 as `mm-dd-yy` read it as a format no Excel shows, and wrote a custom
// `mm-dd-yy` as 14, which Excel then showed differently.
describe("the short dates 14 and 22", () => {
  /** cellXfs: 1 built-in 14, 2 a custom `mm-dd-yy`, 3 built-in 22. */
  const SHORT_DATE_STYLES = `<?xml version="1.0"?><styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="mm-dd-yy"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="22" applyNumberFormat="1"/></cellXfs></styleSheet>`;
  const SHORT_DATE_SHEET =
    "<sheetData>" +
    '<row r="1"><c r="A1" s="1"><v>46286.75</v></c></row>' +
    '<row r="2"><c r="A2" s="2"><v>46286.75</v></c></row>' +
    '<row r="3"><c r="A3" s="3"><v>46286.75</v></c></row>' +
    "</sheetData>";
  const bytes = () => workbookWith(SHORT_DATE_SHEET, SHORT_DATE_STYLES);

  /** The `formatCode` of each custom `<numFmt>` the written workbook declares, by id. */
  async function customFormats(written: Uint8Array): Promise<Record<number, string>> {
    const styles = new TextDecoder().decode((await extractAll(written)).get("xl/styles.xml")!.data);
    return Object.fromEntries(
      [...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map(m => [
        Number(m[1]),
        m[2]!
      ])
    );
  }

  it("keeps a custom mm-dd-yy apart from the built-in 14 through a save, in both containers", async () => {
    const source = await Workbook.read(await bytes());
    for (const format of ["xlsx", "xlsb"] as const) {
      const wb =
        format === "xlsx"
          ? source
          : await Workbook.read(await Workbook.toBuffer(source, { format }), { format });
      const ws = Workbook.getWorksheet(wb, "S")!;
      expect(Cell.getNumFmt(ws, "A1"), format).toBeUndefined();
      expect(Cell.getStyle(ws, "A1").numFmtId, format).toBe(14);
      expect(Cell.getNumFmt(ws, "A2"), format).toBe("mm-dd-yy");
      expect(Cell.getNumFmt(ws, "A3"), format).toBeUndefined();
      expect(Cell.getStyle(ws, "A3").numFmtId, format).toBe(22);
      const date = new Date(Date.UTC(2026, 8, 21, 18));
      for (const address of ["A1", "A2", "A3"]) {
        expect(Cell.getValue(ws, address), `${format} ${address}`).toEqual(date);
      }
      const written = await Workbook.toBuffer(wb);
      const formats = await writtenFormats(written);
      expect(formats, format).toMatchObject({ A1: 14, A3: 22 });
      expect(formats.A2, format).toBeGreaterThanOrEqual(164);
      expect((await customFormats(written))[formats.A2!], format).toBe("mm-dd-yy");
    }
  });

  it("shows them in the display locale's short date, and a custom code as it is written", async () => {
    const ws = Workbook.getWorksheet(await Workbook.read(await bytes()), "S")!;
    expect(Cell.getDisplayText(ws, "A1")).toBe("9/21/26");
    expect(Cell.getDisplayText(ws, "A2")).toBe("09-21-26");
    expect(Cell.getDisplayText(ws, "A3")).toBe("9/21/26 18:00");
    expect(Cell.getDisplayText(ws, "A1", { locale: "en-GB" })).toBe("21/09/2026");
    expect(Cell.getDisplayText(ws, "A2", { locale: "en-GB" })).toBe("09-21-26");
    expect(Cell.getDisplayText(ws, "A3", { locale: "en-GB" })).toBe("21/09/2026 18:00");
  });

  it("is not reported, and discardUnrecognizedValues leaves it", async () => {
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(await bytes());
    expect(unrecognizedValues).toEqual([]);
    expect(Workbook.listUnrecognizedValues(workbook)).toEqual([]);
    expect(Workbook.discardUnrecognizedValues(workbook)).toBe(0);
    expect(await writtenFormats(await Workbook.toBuffer(workbook))).toMatchObject({
      A1: 14,
      A3: 22
    });
  });

  // A style handed out holds the id; handing it back to a setter has to give the same format. The setters used to
  // take a style's facets only, so copying a read date's style to another cell made that cell General.
  it("is the format a style read from a cell gives a cell, row, column or range it is set on", async () => {
    const wb = await Workbook.read(await bytes());
    const ws = Workbook.getWorksheet(wb, "S")!;
    for (const address of ["C1", "C2", "D5", "E1"]) {
      Cell.setValue(ws, address, 46286.75);
    }
    Cell.setStyle(ws, "C1", Cell.findStyle(ws, "A1")!);
    Cell.setStyle(ws, "C2", Cell.getStyle(ws, "A3"));
    Row.setStyle(ws, 5, Cell.findStyle(ws, "A1")!);
    Column.setStyle(ws, 5, Cell.findStyle(ws, "A3")!);
    Range.setStyle(ws, "F1:F2", Cell.findStyle(ws, "A1")!);
    Cell.setValue(ws, "F2", 46286.75);
    Cell.setValue(ws, "G5", 46286.75); // created after its row was styled
    const shown = (address: string) => Cell.getDisplayText(ws, address);
    expect(shown("C1")).toBe("9/21/26");
    expect(shown("C2")).toBe("9/21/26 18:00");
    expect(shown("D5")).toBe("9/21/26");
    expect(shown("G5")).toBe("9/21/26");
    expect(shown("E1")).toBe("9/21/26 18:00");
    expect(shown("F2")).toBe("9/21/26");
    // A code given over an id replaces it.
    Cell.setStyle(ws, "C1", { numFmt: "0.00" });
    expect(shown("C1")).toBe("46286.75");
    const formats = await writtenFormats(await Workbook.toBuffer(wb));
    expect(formats).toMatchObject({ C2: 22, D5: 14, G5: 14, E1: 22, F2: 14 });
  });

  it("writes a code a caller sets as that code, and a date with no format as 14", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    const date = new Date(Date.UTC(2026, 8, 21));
    Cell.setValue(ws, "A1", date);
    Cell.setValue(ws, "A2", date);
    Cell.setNumFmt(ws, "A2", "mm-dd-yy");
    Cell.setValue(ws, "A3", date);
    Cell.setNumFmt(ws, "A3", "m/d/yy h:mm");
    const written = await Workbook.toBuffer(wb);
    const formats = await writtenFormats(written);
    expect(formats.A1).toBe(14);
    const custom = await customFormats(written);
    expect(custom[formats.A2!]).toBe("mm-dd-yy");
    expect(custom[formats.A3!]).toBe("m/d/yy h:mm");

    const xlsb = await Workbook.read(await Workbook.toBuffer(wb, { format: "xlsb" }), {
      format: "xlsb"
    });
    const back = Workbook.getWorksheet(xlsb, "S")!;
    expect(Cell.getStyle(back, "A1").numFmtId).toBe(14);
    expect(Cell.getNumFmt(back, "A2")).toBe("mm-dd-yy");
    expect(Cell.getNumFmt(back, "A3")).toBe("m/d/yy h:mm");
  });
});

describe("a custom number format id with no <numFmt>", () => {
  // It names no format in the file, and a writer numbers its custom formats afresh: written back, it would name
  // whichever format took that number. So it reads as General, is reported as lost, and is not written back.
  it("reads as General, is reported as lost, and is not kept", async () => {
    const { workbook, unrecognizedValues, lost } = await Workbook.readWithDiagnostics(
      await workbookWith(SHEET)
    );
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(Cell.getNumFmt(ws, "B1")).toBeUndefined();
    expect(unrecognizedValues.map(v => v.path)).not.toContain("B1.style.numFmt");
    expect(lost).toEqual([
      "xl/styles.xml: cellXfs[3] names number format 170, which the styles part does not define: read as General"
    ]);
  });

  it.each(["xlsx", "xlsb"] as const)(
    "does not come to name a format the writer numbers as it, through %s",
    async format => {
      // `<numFmt numFmtId="164">` is gone: cellXfs[3] names 164, and the writer gives a new format that number.
      const wb = await Workbook.read(
        await workbookWith(
          '<sheetData><row r="1"><c r="A1" s="3"><v>1.25</v></c><c r="B1"><v>2</v></c></row></sheetData>',
          STYLES.replace('numFmtId="170"', 'numFmtId="164"')
        )
      );
      Cell.setNumFmt(Workbook.getWorksheet(wb, "S")!, "B1", "0.000");
      const back = Workbook.getWorksheet(
        await Workbook.read(await Workbook.toBuffer(wb, { format }), { format }),
        "S"
      )!;
      expect(Cell.getNumFmt(back, "B1")).toBe("0.000");
      expect(Cell.getNumFmt(back, "A1")).not.toBe("0.000");
      expect(Cell.getDisplayText(back, "A1")).toBe("1.25");
    }
  );

  it("is reported as lost by the XLSB reader too", async () => {
    const wb = Workbook.create();
    Cell.setNumFmt(Workbook.addWorksheet(wb, "S"), "A1", "0.000");
    Cell.setValue(Workbook.getWorksheet(wb, "S")!, "A1", 1.25);
    const parts = await extractAll(await Workbook.toBuffer(wb, { format: "xlsb" }));
    // Renumber the part's one `BrtFmt` from 164 to 165, leaving the cell format that names 164 dangling.
    const styles = parts.get("xl/styles.bin")!.data;
    let renumbered = false;
    for (const record of iterateInterpretableRecords(styles, "xl/styles.bin")) {
      if (recordSpec(record.id)?.name === "BrtFmt") {
        expect(record.payload[0] + 256 * record.payload[1]).toBe(164);
        record.payload[0] = 165;
        renumbered = true;
      }
    }
    expect(renumbered).toBe(true);
    const archive = zip();
    for (const [name, file] of parts) {
      if (file.type !== "directory") {
        archive.add(name, file.data);
      }
    }
    const report = await Workbook.readWithDiagnostics(await archive.toBuffer(), { format: "xlsb" });
    expect(report.lost).toContainEqual(
      expect.stringMatching(/^xl\/styles\.bin: cellXfs\[\d+\] names number format 164, which/)
    );
    expect(Cell.getNumFmt(Workbook.getWorksheet(report.workbook, "S")!, "A1")).toBeUndefined();
  });
});
