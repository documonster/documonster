import * as fs from "fs";
import * as path from "path";
import { fileURLToPath } from "url";

import { extractAll } from "@archive/unzip/extract";
import { requireEntryText } from "@excel/__tests__/helpers/zip-text";
import { getWorksheets } from "@excel/core/workbook";
import { addTable, getTable } from "@excel/core/worksheet";
import { Cell, DefinedNames, Table, Workbook, Worksheet } from "@excel/index";
/**
 * End-to-end test for OOXML _xHHHH_ escape decoding in table column headers.
 *
 * Root cause: Excel stores newlines in `<tableColumn name="..."/>` attributes
 * as `_x000a_` (OOXML ST_Xstring escaping). On load, `Table.store()` copies
 * `column.name` into the header row cells, so an undecoded `_x000a_` leaks
 * into both `table.columns[].name` and the cell value visible to the user.
 */
import { describe, it, expect } from "vitest";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

describe("OOXML _xHHHH_ escape in table column headers", () => {
  it("reads Excel-generated file with _x000a_ in table column header", async () => {
    // This is the exact file attached to the bug report.
    // Inside the XLSX:
    //   xl/sharedStrings.xml  → <t>Col3⏎new line</t>    (literal newline)
    //   xl/tables/table1.xml  → name="Col3_x000a_new line" (OOXML escape)
    //
    // On load, Table.store() overwrites cell C1 with column.name,
    // so if _x000a_ isn't decoded the user sees the literal string.
    const filePath = path.join(__dirname, "../../__tests__/data/ooxml-escape-table-header.xlsx");
    const buffer = fs.readFileSync(filePath);

    const wb = Workbook.create();
    await Workbook.read(wb, buffer);
    const ws = getWorksheets(wb)[0]!;

    // Table column name must have the decoded newline
    const table = getTable(ws, "Table1_1")!;
    expect(table).toBeDefined();
    expect(table.table.columns[2].name).toBe("Col3\nnew line");

    // Cell value (overwritten by store()) must also have the decoded newline
    expect(Cell.getValue(ws, "C1")).toBe("Col3\nnew line");
  });

  it("table column header with newline survives write → read roundtrip", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Sheet1");

    addTable(ws, {
      name: "TestTable",
      ref: "A1",
      headerRow: true,
      totalsRow: false,
      columns: [
        { name: "Col1", filterButton: true },
        { name: "Col2", filterButton: true },
        { name: "Col3\nnew line", filterButton: true }
      ],
      rows: [
        ["a", "b", "c"],
        ["d", "e", "f"]
      ]
    });

    const buffer = await Workbook.toBuffer(wb);

    const wb2 = Workbook.create();
    await Workbook.read(wb2, buffer as Buffer);
    const ws2 = Workbook.getWorksheet(wb2, "Sheet1")!;

    const table = getTable(ws2, "TestTable")!;
    expect(table.table.columns[2].name).toBe("Col3\nnew line");
    expect(Cell.getValue(ws2, "C1")).toBe("Col3\nnew line");
  });
});

// Issue #283: Excel stores a character XML 1.0 cannot hold — U+001A here — as its `_xHHHH_` escape. It was read as
// the literal escape (and, inside a rich-text run, no escape was decoded at all), and written by dropping the character.
describe("OOXML _xHHHH_ escape of a character XML cannot hold", () => {
  it("reads it as the character and writes it back as the escape", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Sheet1");
    Cell.setValue(ws, "A1", "a\u001Ab");
    Cell.setValue(ws, "A2", {
      richText: [{ text: "a\u001A" }, { text: "b", font: { bold: true } }]
    });
    Cell.setValue(ws, "A3", "x\u0000y\u001Fz");

    const entries = await extractAll(await Workbook.toBuffer(wb));
    const sst = requireEntryText(entries, "xl/sharedStrings.xml");
    expect(sst).toContain("<t>a_x001A_b</t>");
    expect(sst).toContain("<r><t>a_x001A_</t></r>");
    expect(sst).toContain("<t>x_x0000_y_x001F_z</t>");

    const ws2 = Workbook.getWorksheet(await Workbook.read(await Workbook.toBuffer(wb)), "Sheet1")!;
    expect(Cell.getValue(ws2, "A1")).toBe("a\u001Ab");
    expect(Cell.getValue(ws2, "A2")).toEqual({
      richText: [{ text: "a\u001A" }, { text: "b", font: { bold: true } }]
    });
    expect(Cell.getValue(ws2, "A3")).toBe("x\u0000y\u001Fz");
  });
});

// Every `ST_Xstring` field the model holds is read with its escapes decoded and written with them, as Excel writes it.
// `ooxml-escape-excel.xlsx` is Excel 16 for Mac's save of a workbook this library wrote, whose every such field held a
// line feed, U+001A and the literal text `_x0041_`: a cell, a formula, a number format, a note, a link's text and
// tooltip, a validation's messages, a header and footer, a table column's name and totals label, a defined name and a
// sheet name. Excel read each back as written — which is what the first test checks this reader does too.
describe("OOXML _xHHHH_ escapes across every ST_Xstring field", () => {
  const value = (tag: string) => `${tag}<\n>\u001A_x0041_`;
  const read = async (bytes: Uint8Array) => {
    const wb = await Workbook.read(bytes);
    const ws = Workbook.getWorksheet(wb, "Data")!;
    const link = Cell.getValue(ws, "A5") as { text: string; tooltip: string };
    const validation = Cell.getValidation(ws, "A6") as unknown as Record<string, string>;
    const table = Table.get(ws, "Tbl")!;
    return {
      sheets: Workbook.getWorksheets(wb).map(sheet => Worksheet.getName(sheet)),
      cell: Cell.getValue(ws, "A1"),
      formula: Cell.getFormula(ws, "A2"),
      numFmt: Cell.getNumFmt(ws, "A3"),
      note: (Cell.getNote(ws, "A4") as { texts: { text: string }[] }).texts[0]!.text,
      link: [link.text, link.tooltip],
      validation: [
        validation.promptTitle,
        validation.prompt,
        validation.errorTitle,
        validation.error
      ],
      header: [ws.headerFooter?.oddHeader, ws.headerFooter?.oddFooter],
      table: [table.table.columns[0]!.name, table.table.columns[0]!.totalsRowLabel],
      name: DefinedNames.get(Workbook.getDefinedNames(wb) as never, "Txt")?.rawText
    };
  };
  const expected = {
    sheets: ["Data", "Sheet_x0041_"],
    cell: value("cell"),
    formula: `"${value("fml")}"`,
    numFmt: '"nf_x0041_"0',
    note: value("note"),
    link: [value("disp"), value("tip")],
    validation: [value("pt"), value("pr"), value("et"), value("er")],
    header: [value("&Chead"), value("&Cfoot")],
    table: [value("col"), value("lbl")],
    name: `"${value("dn")}"`
  };

  it("reads what Excel wrote", async () => {
    const bytes = fs.readFileSync(
      path.join(__dirname, "../../__tests__/data/ooxml-escape-excel.xlsx")
    );
    expect(await read(bytes)).toEqual(expected);
  });

  it("writes every field so that it reads back unchanged, in Excel's spelling", async () => {
    const bytes = fs.readFileSync(
      path.join(__dirname, "../../__tests__/data/ooxml-escape-excel.xlsx")
    );
    const saved = await Workbook.toBuffer(await Workbook.read(bytes));
    expect(await read(saved)).toEqual(expected);
    const entries = await extractAll(saved);
    const sheet = requireEntryText(entries, "xl/worksheets/sheet1.xml");
    // Attribute values: the line feed escaped too, as attribute normalisation would read it as a space.
    expect(sheet).toContain('tooltip="tip&lt;_x000A_&gt;_x001A__x005F_x0041_"');
    expect(sheet).toContain("<oddHeader>&amp;Chead&lt;\n&gt;_x001A__x005F_x0041_</oddHeader>");
    expect(sheet).toContain("<f>&quot;fml&lt;\n&gt;_x001A__x005F_x0041_&quot;</f>");
    expect(requireEntryText(entries, "xl/workbook.xml")).toContain(
      '<sheet name="Sheet_x005F_x0041_"'
    );
    expect(requireEntryText(entries, "xl/styles.xml")).toContain(
      'formatCode="&quot;nf_x005F_x0041_&quot;0"'
    );
  });
});
