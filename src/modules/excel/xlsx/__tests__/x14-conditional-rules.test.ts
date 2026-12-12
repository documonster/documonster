/**
 * A conditional-formatting rule Excel keeps in the worksheet's `x14` extension rather than in `<conditionalFormatting>`
 * — what it does with a rule whose formula refers to another sheet — is read with its formula, its condition and its
 * format, and written back there (issue #294). Only `x14:dataBar` and `x14:iconSet` were read, so such a rule came
 * back as a bare `{ type: "expression" }`: every save then refused it, or, told to go on, left it out.
 */
import { Archive } from "@archive";
import { Cell, ConditionalFormatting, Workbook } from "@excel";
import { expectValidXlsx } from "@excel/__tests__/helpers/expect-valid-xlsx";
import { describe, expect, it } from "vitest";

const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";

/** An XLSX with sheets `Form` and `Settings`, `Form` carrying `rules` (`x14:cfRule` markup) on `A2:A4`. */
async function withX14Rules(rules: string): Promise<Uint8Array> {
  const handle = Workbook.create();
  const form = Workbook.addWorksheet(handle, "Form");
  const settings = Workbook.addWorksheet(handle, "Settings");
  for (const row of [2, 3, 4]) {
    Cell.setValue(form, `A${row}`, row - 1);
  }
  Cell.setValue(settings, "B1", "Intermodal");
  const files = await Archive.unpackZip(await Workbook.toBuffer(handle));
  const entries = new Map([...files].map(([path, entry]) => [path, entry.data]));
  const sheet = new TextDecoder()
    .decode(entries.get("xl/worksheets/sheet1.xml"))
    .replace(
      "</worksheet>",
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings>` +
        `<x14:conditionalFormatting xmlns:xm="${XM}">${rules}<xm:sqref>A2:A4</xm:sqref></x14:conditionalFormatting>` +
        `</x14:conditionalFormattings></ext></extLst></worksheet>`
    );
  entries.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  return Archive.packZip(entries);
}

async function part(bytes: Uint8Array, path: string): Promise<string> {
  const files = await Archive.unpackZip(bytes);
  return new TextDecoder().decode(files.get(path)!.data);
}

function rulesOf(workbook: Workbook.Handle) {
  return ConditionalFormatting.list(Workbook.getWorksheet(workbook, "Form")!);
}

const RED = '<x14:dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></x14:dxf>';
const RED_STYLE = { fill: { type: "pattern", bgColor: { argb: "FFFF0000" } } };

describe("conditional formatting kept in the x14 extension", () => {
  it("reads an expression referring to another sheet with its formula and format, and writes it back there", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="expression" priority="1" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>Settings!$B$1="Intermodal"</xm:f>${RED}</x14:cfRule>`
    );
    const { workbook, lost } = await Workbook.readWithDiagnostics(input);
    expect(lost).toEqual([]);
    expect(rulesOf(workbook)).toMatchObject([
      {
        ref: "A2:A4",
        rules: [
          {
            type: "expression",
            priority: 1,
            formulae: ['Settings!$B$1="Intermodal"'],
            style: RED_STYLE
          }
        ]
      }
    ]);

    const written = await Workbook.toBuffer(workbook);
    const sheet = await part(written, "xl/worksheets/sheet1.xml");
    // In `x14` alone, as Excel keeps it: no classic `<cfRule>`, and the format inline rather than in `<dxfs>`.
    expect(sheet).not.toContain("<conditionalFormatting");
    expect(sheet).toContain(
      `<x14:cfRule type="expression" priority="1" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>Settings!$B$1=&quot;Intermodal&quot;</xm:f>${RED}</x14:cfRule><xm:sqref>A2:A4</xm:sqref>`
    );
    expect(await part(written, "xl/styles.xml")).toContain('<dxfs count="0"/>');
    await expectValidXlsx(written);
    expect(rulesOf(await Workbook.read(written))).toEqual(rulesOf(await Workbook.read(input)));
  });

  it("reads a text rule's search string, formula and format", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="notContainsText" priority="1" operator="notContains" text="Monday" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>ISERROR(SEARCH("Monday",A2))</xm:f>${RED}</x14:cfRule>`
    );
    const workbook = await Workbook.read(input);
    expect(rulesOf(workbook)[0]!.rules).toMatchObject([
      {
        type: "notContainsText",
        operator: "notContains",
        text: "Monday",
        formulae: ['ISERROR(SEARCH("Monday",A2))'],
        style: RED_STYLE
      }
    ]);

    const written = await Workbook.toBuffer(workbook);
    expect(await part(written, "xl/worksheets/sheet1.xml")).toContain(
      `<x14:cfRule type="notContainsText" priority="1" operator="notContains" text="Monday" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>ISERROR(SEARCH(&quot;Monday&quot;,A2))</xm:f>${RED}</x14:cfRule>`
    );
    await expectValidXlsx(written);
    expect(rulesOf(await Workbook.read(written))).toEqual(rulesOf(await Workbook.read(input)));
  });

  it("reads a comparison's operands and writes them in order", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="cellIs" priority="1" operator="between" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>Settings!$C$1</xm:f><xm:f>Settings!$C$2</xm:f>${RED}</x14:cfRule>`
    );
    const workbook = await Workbook.read(input);
    expect(rulesOf(workbook)[0]!.rules).toMatchObject([
      {
        type: "cellIs",
        operator: "between",
        formulae: ["Settings!$C$1", "Settings!$C$2"],
        style: RED_STYLE
      }
    ]);
    const written = await Workbook.toBuffer(workbook);
    expect(await part(written, "xl/worksheets/sheet1.xml")).toContain(
      `operator="between" id="{00000000-000E-0000-0000-000001000000}"><xm:f>Settings!$C$1</xm:f><xm:f>Settings!$C$2</xm:f>`
    );
    await expectValidXlsx(written);
  });

  it("registers an inline format's number format in <numFmts>", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="expression" priority="1" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>Settings!$B$1="Intermodal"</xm:f><x14:dxf><numFmt numFmtId="170" formatCode="0.000%"/></x14:dxf></x14:cfRule>`
    );
    const workbook = await Workbook.read(input);
    expect(rulesOf(workbook)[0]!.rules[0]!.style).toMatchObject({ numFmt: "0.000%" });

    const written = await Workbook.toBuffer(workbook);
    const id = /<numFmt numFmtId="(\d+)" formatCode="0\.000%"\/>/.exec(
      await part(written, "xl/styles.xml")
    )?.[1];
    expect(id).toBeDefined();
    expect(await part(written, "xl/worksheets/sheet1.xml")).toContain(
      `<x14:dxf><numFmt numFmtId="${id}" formatCode="0.000%"/></x14:dxf>`
    );
    await expectValidXlsx(written);
    expect(rulesOf(await Workbook.read(written))).toEqual(rulesOf(await Workbook.read(input)));
  });

  it("reads a colour scale whose thresholds are formulas", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="colorScale" priority="1" id="{00000000-000E-0000-0000-000001000000}"><x14:colorScale>` +
        `<x14:cfvo type="num"><xm:f>Settings!$C$1</xm:f></x14:cfvo><x14:cfvo type="max"/>` +
        `<x14:color rgb="FFF8696B"/><x14:color rgb="FF63BE7B"/></x14:colorScale></x14:cfRule>`
    );
    const workbook = await Workbook.read(input);
    expect(rulesOf(workbook)[0]!.rules).toMatchObject([
      {
        type: "colorScale",
        cfvo: [{ type: "num", value: "Settings!$C$1" }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
      }
    ]);
    const written = await Workbook.toBuffer(workbook);
    expect(await part(written, "xl/worksheets/sheet1.xml")).toContain(
      `<x14:colorScale><x14:cfvo type="num"><xm:f>Settings!$C$1</xm:f></x14:cfvo><x14:cfvo type="max"/>` +
        `<x14:color rgb="FFF8696B"/><x14:color rgb="FF63BE7B"/></x14:colorScale>`
    );
    await expectValidXlsx(written);
    expect(rulesOf(await Workbook.read(written))).toEqual(rulesOf(await Workbook.read(input)));
  });

  it("still writes a rule added through the API in the classic element", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [{ type: "expression", priority: 1, formulae: ["A1>1"], style: RED_STYLE as never }]
    });
    const sheet = await part(await Workbook.toBuffer(workbook), "xl/worksheets/sheet1.xml");
    expect(sheet).toContain(
      '<cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;1</formula>'
    );
    expect(sheet).not.toContain("x14:cfRule");
  });

  it("writes a rule added through the API that names another sheet in x14 alone", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "expression",
          priority: 1,
          formulae: ["Settings!$B$1=1"],
          style: RED_STYLE as never
        }
      ]
    });
    const written = await Workbook.toBuffer(workbook);
    await expectValidXlsx(written);
    const sheet = await part(written, "xl/worksheets/sheet1.xml");
    // Classic `<formula>` cannot hold a reference to another sheet; Excel keeps such a rule in x14 only.
    expect(sheet).not.toContain("<cfRule");
    expect(sheet).toContain("<xm:f>Settings!$B$1=1</xm:f>");
    expect(
      ConditionalFormatting.list(Workbook.getWorksheet(await Workbook.read(written), "S")!)
    ).toMatchObject([
      {
        ref: "A1:A3",
        rules: [{ type: "expression", formulae: ["Settings!$B$1=1"], style: RED_STYLE }]
      }
    ]);
  });

  it("writes a data bar whose threshold names another sheet as a standalone x14 bar", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "dataBar",
          priority: 3,
          cfvo: [{ type: "num", value: "Settings!$A$1" }, { type: "max" }],
          color: { argb: "FF638EC6" }
        } as never
      ]
    });
    const written = await Workbook.toBuffer(workbook);
    await expectValidXlsx(written);
    const sheet = await part(written, "xl/worksheets/sheet1.xml");
    expect(sheet).not.toContain("<cfRule");
    // A bar of its own states what the classic half otherwise would: its priority and its colour.
    expect(sheet).toMatch(/<x14:cfRule type="dataBar" priority="3"/);
    expect(sheet).toContain('<x14:fillColor rgb="FF638EC6"/>');
    expect(sheet).toContain("<xm:f>Settings!$A$1</xm:f>");
    const [block] = ConditionalFormatting.list(
      Workbook.getWorksheet(await Workbook.read(written), "S")!
    );
    expect(block!.rules[0]).toMatchObject({
      type: "dataBar",
      priority: 3,
      cfvo: [{ type: "num", value: "Settings!$A$1" }, { type: "max" }],
      color: { argb: "FF638EC6" }
    });
  });

  it("keeps a block's pivot flag through XLSX and XLSB", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="expression" priority="1" id="{00000000-000E-0000-0000-000001000000}">` +
        `<xm:f>Settings!$B$1="Intermodal"</xm:f>${RED}</x14:cfRule>`
    );
    const pivoted = new TextEncoder().encode(
      (await part(input, "xl/worksheets/sheet1.xml")).replace(
        "<x14:conditionalFormatting ",
        '<x14:conditionalFormatting pivot="1" '
      )
    );
    const files = await Archive.unpackZip(input);
    const entries = new Map([...files].map(([path, entry]) => [path, entry.data]));
    entries.set("xl/worksheets/sheet1.xml", pivoted);
    const workbook = await Workbook.read(await Archive.packZip(entries));
    const xlsx = await Workbook.toBuffer(workbook);
    expect(await part(xlsx, "xl/worksheets/sheet1.xml")).toMatch(
      /<x14:conditionalFormatting[^>]*pivot="1"/
    );
    const xlsb = await Workbook.toBuffer(workbook, { format: "xlsb" });
    const back = await Workbook.toBuffer(await Workbook.read(xlsb));
    expect(await part(back, "xl/worksheets/sheet1.xml")).toMatch(
      /<x14:conditionalFormatting[^>]*pivot="1"/
    );
  });

  it("gives a rule without a priority one no other rule has, across both elements", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        { type: "expression", priority: 3, formulae: ["A1>1"], style: RED_STYLE as never },
        { type: "expression", formulae: ["Settings!$B$1=1"], style: RED_STYLE as never }
      ]
    });
    const sheet = await part(await Workbook.toBuffer(workbook), "xl/worksheets/sheet1.xml");
    const priorities = [...sheet.matchAll(/cfRule [^>]*priority="(\d+)"/g)].map(m => m[1]);
    expect(priorities.sort()).toEqual(["3", "4"]);
  });

  it("writes a data bar's automatic thresholds as Excel does: min and max classic, autoMin and autoMax in x14", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "dataBar",
          priority: 1,
          cfvo: [{ type: "autoMin" }, { type: "autoMax" }],
          color: { argb: "FF638EC6" }
        } as never
      ]
    });
    const written = await Workbook.toBuffer(workbook);
    await expectValidXlsx(written);
    const sheet = await part(written, "xl/worksheets/sheet1.xml");
    expect(sheet).toContain('<cfvo type="min"/><cfvo type="max"/>');
    expect(sheet).toContain('<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>');
    const [block] = ConditionalFormatting.list(
      Workbook.getWorksheet(await Workbook.read(written), "S")!
    );
    expect((block!.rules[0] as { cfvo: unknown }).cfvo).toEqual([
      { type: "autoMin" },
      { type: "autoMax" }
    ]);
  });

  it("keeps an icon set's gte and percent when the rule is written in x14", async () => {
    const input = await withX14Rules(
      `<x14:cfRule type="iconSet" priority="1" id="{00000000-000E-0000-0000-000001000000}">` +
        `<x14:iconSet iconSet="3Stars" percent="0"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>` +
        `<x14:cfvo type="percent" gte="0"><xm:f>33</xm:f></x14:cfvo>` +
        `<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>`
    );
    const written = await Workbook.toBuffer(await Workbook.read(input));
    const sheet = await part(written, "xl/worksheets/sheet1.xml");
    expect(sheet).toMatch(/<x14:iconSet [^>]*percent="0"/);
    expect(sheet).toContain('<x14:cfvo type="percent" gte="0"><xm:f>33</xm:f>');
    // And through XLSB, whose `fGTE` holds `gte`.
    const xlsb = await Workbook.toBuffer(await Workbook.read(input), {
      format: "xlsb",
      unsupported: "ignore"
    });
    const back = await part(
      await Workbook.toBuffer(await Workbook.read(xlsb)),
      "xl/worksheets/sheet1.xml"
    );
    expect(back).toContain('<x14:cfvo type="percent" gte="0"><xm:f>33</xm:f>');
  });
});
