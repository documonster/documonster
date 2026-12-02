import { zip } from "@archive/create-archive";
import { extractAll } from "@archive/unzip/extract";
import { Column, ExcelArgumentError, Row, Workbook } from "@excel/index";
import { setAsideInvalidSheetSettings } from "@excel/utils/sheet-settings-checks";
import { describe, expect, it } from "vitest";

/**
 * Every attribute of `CT_Break` is optional (ECMA-376 §18.3.1.1): `id`, `min` and `max` default to 0, and `man` and
 * `pt` — both `xsd:boolean`, so `"1"` or `"true"` — to false. A break reads as the schema defines it, and a workbook
 * that has one saves (issue #276: `<brk id="3" man="1"/>` read `max` as `NaN`, which no XML attribute can hold).
 */

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function workbookWithBreaks(breaks: string): Promise<Uint8Array> {
  const archive = zip();
  const files: Record<string, string> = {
    "[Content_Types].xml": `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    "_rels/.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${breaks}</worksheet>`
  };
  for (const [name, text] of Object.entries(files)) {
    archive.add(name, new TextEncoder().encode(text));
  }
  return archive.toBuffer();
}

async function sheetXml(bytes: Uint8Array): Promise<string> {
  const parts = await extractAll(bytes);
  return new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml")!.data);
}

describe("page break attributes", () => {
  it("reads an absent attribute as its schema default, and saves the workbook in every format", async () => {
    const wb = await Workbook.read(
      await workbookWithBreaks(
        '<rowBreaks count="1" manualBreakCount="1"><brk id="11" man="1"/></rowBreaks>' +
          '<colBreaks count="1" manualBreakCount="1"><brk id="3" man="1"/></colBreaks>'
      )
    );
    const ws = Workbook.getWorksheet(wb, "S")!;
    expect(ws.rowBreaks).toEqual([{ id: 11, max: 0, man: 1 }]);
    expect(ws.colBreaks).toEqual([{ id: 3, max: 0, man: 1 }]);

    const xml = await sheetXml(await Workbook.toBuffer(wb));
    expect(xml).toContain(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="11" max="0" man="1"/></rowBreaks>'
    );
    expect(xml).toContain(
      '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="0" man="1"/></colBreaks>'
    );
    await expect(Workbook.toBuffer(wb, { format: "xlsb" })).resolves.toBeInstanceOf(Uint8Array);
    await expect(Workbook.toBuffer(wb, { format: "xls" })).resolves.toBeInstanceOf(Uint8Array);
  });

  it("reads a break with no attributes at all", async () => {
    const wb = await Workbook.read(await workbookWithBreaks("<colBreaks><brk/></colBreaks>"));
    expect(Workbook.getWorksheet(wb, "S")!.colBreaks).toEqual([{ id: 0, max: 0, man: 0 }]);
    const xml = await sheetXml(await Workbook.toBuffer(wb));
    expect(xml).toContain(
      '<colBreaks count="1" manualBreakCount="0"><brk id="0" max="0" man="0"/></colBreaks>'
    );
  });

  it("reads `man` as an xsd:boolean", async () => {
    const wb = await Workbook.read(
      await workbookWithBreaks(
        '<rowBreaks count="4" manualBreakCount="2">' +
          '<brk id="2" max="16383" man="true"/><brk id="4" max="16383" man=" 1 "/>' +
          '<brk id="6" max="16383" man="false"/><brk id="8" max="16383" man="0"/></rowBreaks>'
      )
    );
    expect(Workbook.getWorksheet(wb, "S")!.rowBreaks.map(b => b.man)).toEqual([1, 1, 0, 0]);
    const xml = await sheetXml(await Workbook.toBuffer(wb));
    expect(xml).toContain('<rowBreaks count="4" manualBreakCount="2">');
  });

  it("reads `min` when present and keeps it absent otherwise", async () => {
    const wb = await Workbook.read(
      await workbookWithBreaks(
        '<rowBreaks count="2" manualBreakCount="2"><brk id="5" min="2" max="10" man="1"/><brk id="9" max="10" man="1"/></rowBreaks>'
      )
    );
    expect(Workbook.getWorksheet(wb, "S")!.rowBreaks).toEqual([
      { id: 5, min: 2, max: 10, man: 1 },
      { id: 9, max: 10, man: 1 }
    ]);
  });

  it("keeps a value outside xsd:unsignedInt or xsd:boolean as read, and reports it", async () => {
    const bytes = await workbookWithBreaks(
      '<rowBreaks count="1" manualBreakCount="0"><brk id="x" min="-1" max="1.5" man="yes" pt="maybe"/></rowBreaks>'
    );
    const { workbook, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes);
    // Each field reads as the schema's default, never as `NaN` or as the text.
    const [entry] = Workbook.getWorksheet(workbook, "S")!.rowBreaks;
    expect([entry!.id, entry!.min, entry!.max, entry!.man, entry!.pt]).toEqual([
      0,
      undefined,
      0,
      0,
      undefined
    ]);
    const kept = [
      { sheet: "S", path: "rowBreaks[0].id", value: "x" },
      { sheet: "S", path: "rowBreaks[0].max", value: "1.5" },
      { sheet: "S", path: "rowBreaks[0].min", value: "-1" },
      { sheet: "S", path: "rowBreaks[0].man", value: "yes" },
      { sheet: "S", path: "rowBreaks[0].pt", value: "maybe" }
    ];
    expect(unrecognizedValues).toEqual(kept);
    expect(Workbook.listUnrecognizedValues(workbook)).toEqual(kept);

    // Written back as the file had it, until something sets the field.
    expect(await sheetXml(await Workbook.toBuffer(workbook))).toContain(
      '<brk id="x" max="1.5" min="-1" man="yes" pt="maybe"/>'
    );
    entry!.id = 7;
    entry!.man = 1;
    expect(await sheetXml(await Workbook.toBuffer(workbook))).toContain(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="7" max="1.5" min="-1" man="1" pt="maybe"/></rowBreaks>'
    );

    // A binary format has nowhere for the text, so it writes the default and says so.
    await expect(Workbook.toBuffer(workbook, { format: "xlsb" })).rejects.toThrow(
      /rowBreaks\[0\]\.max "1\.5", kept as read/
    );
    await expect(
      Workbook.toBuffer(workbook, { format: "xlsb", unsupported: "ignore" })
    ).resolves.toBeInstanceOf(Uint8Array);

    expect(Workbook.discardUnrecognizedValues(workbook)).toBe(3);
    expect(await sheetXml(await Workbook.toBuffer(workbook))).toContain(
      '<brk id="7" max="0" man="1"/>'
    );
  });

  it("keeps a pivot table's break through XLSX and XLSB", async () => {
    const bytes = await workbookWithBreaks(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="4" max="16383" man="1" pt="1"/></rowBreaks>'
    );
    const wb = await Workbook.read(bytes);
    expect(Workbook.getWorksheet(wb, "S")!.rowBreaks).toEqual([
      { id: 4, max: 16383, man: 1, pt: 1 }
    ]);
    expect(await sheetXml(await Workbook.toBuffer(wb))).toContain(
      '<brk id="4" max="16383" man="1" pt="1"/>'
    );
    const viaXlsb = await Workbook.read(await Workbook.toBuffer(wb, { format: "xlsb" }));
    expect(Workbook.getWorksheet(viaXlsb, "S")!.rowBreaks).toEqual([
      { id: 4, max: 16383, man: 1, pt: 1 }
    ]);
  });

  it("refuses a break the caller built that no format can hold, naming it", async () => {
    const cases: [object, string][] = [
      [{ id: Number.NaN, max: 16383, man: 1 }, "rowBreaks[0].id"],
      [{ id: 3, max: -1, man: 1 }, "rowBreaks[0].max"],
      [{ id: 3, max: 16383, man: 1, min: 1.5 }, "rowBreaks[0].min"],
      [{ id: 3, max: 16383, man: 2 }, "rowBreaks[0].man"],
      [{ id: 3, max: 16383, man: 1, pt: 1.5 }, "rowBreaks[0].pt"],
      [{ max: 16383, man: 1 }, "rowBreaks[0].id"],
      [{ id: 3, min: 5, max: 2, man: 1 }, "rowBreaks[0].min"]
    ];
    for (const [entry, path] of cases) {
      const wb = Workbook.create();
      Workbook.addWorksheet(wb, "S").rowBreaks.push(entry as never);
      for (const format of ["xlsx", "xlsb", "xls"] as const) {
        const failure = await Workbook.toBuffer(wb, { format }).catch((error: unknown) => error);
        expect(failure).toBeInstanceOf(ExcelArgumentError);
        expect((failure as Error).message).toContain(path);
      }
    }
  });

  it("writes an index past the sheet's edge as XLSB holds it, and leaves out one .xls cannot hold", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    ws.rowBreaks.push(
      { id: 69_999, max: 16383, man: 1 },
      { id: 1_048_576, max: 16383, man: 1 },
      { id: 20, min: 20000, max: 30000, man: 1 }
    );
    // XLSB's indices are 32 bits, and Excel writes these as they are.
    const viaXlsb = await Workbook.read(await Workbook.toBuffer(wb, { format: "xlsb" }));
    expect(Workbook.getWorksheet(viaXlsb, "S")!.rowBreaks).toEqual(ws.rowBreaks);

    // .xls has 16 bits: Excel wraps 69,999 to 4,463, a break nobody set, so it is left out and reported.
    await expect(Workbook.toBuffer(wb, { format: "xls" })).rejects.toThrow(
      /2 page break\(s\) at a row or column past 65,536/
    );
    const viaXls = await Workbook.read(
      await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" })
    );
    expect(Workbook.getWorksheet(viaXls, "S")!.rowBreaks).toEqual([
      { id: 20, min: 20000, max: 30000, man: 1 }
    ]);
  });

  it("ends a full-width span at the edge of an .xls sheet, as Excel does", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Row.addPageBreak(ws, 20);
    Column.addPageBreak(ws, "C");
    const back = Workbook.getWorksheet(
      await Workbook.read(await Workbook.toBuffer(wb, { format: "xls" })),
      "S"
    )!;
    expect(back.rowBreaks).toEqual([{ id: 20, max: 255, man: 1 }]);
    expect(back.colBreaks).toEqual([{ id: 3, max: 65535, man: 1 }]);
  });

  it("reports the pivot table flag .xls has no place for", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "S").rowBreaks.push({ id: 4, max: 16383, man: 1, pt: 1 });
    await expect(Workbook.toBuffer(wb, { format: "xls" })).rejects.toThrow(
      /pivot table flag of 1 page break\(s\)/
    );
  });

  it("leaves out, and reports, a break that starts after it ends, which Excel will not open", async () => {
    // Excel refuses the whole workbook for `min="5" max="2"`, on either axis. Neither field is the wrong one, so no
    // value can be set aside to leave a break the file meant: setting `min` aside made it `0..2`, a span nobody set.
    const bytes = await workbookWithBreaks(
      '<rowBreaks count="2" manualBreakCount="2"><brk id="20" min="5" max="2" man="1"/><brk id="40" max="16383" man="1"/></rowBreaks>' +
        '<colBreaks count="1" manualBreakCount="1"><brk id="3" min="50" max="10" man="1"/></colBreaks>'
    );
    const { workbook, lost, unrecognizedValues } = await Workbook.readWithDiagnostics(bytes);
    const ws = Workbook.getWorksheet(workbook, "S")!;
    expect(ws.rowBreaks).toEqual([{ id: 40, max: 16383, man: 1 }]);
    expect(ws.colBreaks).toEqual([]);
    expect(unrecognizedValues).toEqual([]);
    expect(lost).toEqual([
      "S: rowBreaks[0].min 5 is not at most the break's max, 2, which Office refuses, so the item was left out",
      "S: colBreaks[0].min 50 is not at most the break's max, 10, which Office refuses, so the item was left out"
    ]);
    // A workbook that lost content is not written as though it were complete.
    await expect(Workbook.toBuffer(workbook)).rejects.toThrow(
      /rowBreaks\[0\]\.min 5.*\(dropped when read\)/
    );
    expect(await sheetXml(await Workbook.toBuffer(workbook, { unsupported: "ignore" }))).toContain(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="40" max="16383" man="1"/></rowBreaks>'
    );
  });

  it("does not drop a break for a max it kept as read", async () => {
    // `max="x"` reads as the default 0 with its text kept; that 0 is no span the file stated, so `min="5"` is not
    // "after it ends", and the break is written back as it was.
    const wb = await Workbook.read(
      await workbookWithBreaks('<rowBreaks><brk id="3" min="5" max="x" man="1"/></rowBreaks>')
    );
    expect(Workbook.getWorksheet(wb, "S")!.rowBreaks).toHaveLength(1);
    expect(await sheetXml(await Workbook.toBuffer(wb))).toContain(
      '<brk id="3" max="x" min="5" man="1"/>'
    );
  });

  it("reads -0, which xsd:unsignedInt admits, as 0", async () => {
    const wb = await Workbook.read(
      await workbookWithBreaks('<rowBreaks><brk id="-0" max="+16383" man="1"/></rowBreaks>')
    );
    expect(Workbook.getWorksheet(wb, "S")!.rowBreaks).toEqual([{ id: 0, max: 16383, man: 1 }]);
    expect(Workbook.listUnrecognizedValues(wb)).toEqual([]);
  });

  it("leaves a refused break out for the binary readers too, which share the set-aside", () => {
    // XLSB and `.xls` hand what they read to the same function and report its lines through `dropFromSheet`.
    const sheet = {
      rowBreaks: [
        { id: 1, min: 5, max: 2, man: 1 },
        { id: 9, max: 16383, man: 1 }
      ]
    };
    expect(setAsideInvalidSheetSettings("S", sheet)).toEqual([
      "S: rowBreaks[0].min 5 is not at most the break's max, 2, which Office refuses, so the item was left out"
    ]);
    expect(sheet.rowBreaks).toEqual([{ id: 9, max: 16383, man: 1 }]);
  });
});
