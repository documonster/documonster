import { createZipSync } from "@archive/zip/zip-bytes";
/**
 * A table read from a file costs what the file holds, not the area its `ref` names (GHSA-cj5w-9m2v-wpvf).
 *
 * A table part carries no data — the sheet's cells do — and its `ref` may name every row and column of the sheet
 * while the sheet holds one row. Loading used to hydrate the table's rows from the sheet, creating a row and a cell for
 * every position of the range and writing each one back: a 169 KB workbook whose table spans `A1:XFD1048576` ran the
 * process out of heap, and a 3 KB one over `A1:A1048576` took about a gigabyte. `maxRows` did not apply, because the
 * rows came from the table rather than from `<sheetData>`.
 */
import { calculateFormulas } from "@excel/core/formula-adapter";
import { Cell, Row, Table, Workbook, Worksheet } from "@excel/index";
import { describe, expect, it } from "vitest";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";

function columnLetters(n: number): string {
  return (
    (n > 26 ? columnLetters(Math.floor((n - 1) / 26)) : "") +
    String.fromCharCode(65 + ((n - 1) % 26))
  );
}

interface TableSpec {
  /** First and last column, 1-based. */
  readonly left: number;
  readonly right: number;
  readonly lastRow: number;
}

/**
 * A workbook whose one sheet holds a header row across `headerWidth` columns, the extra `cells` given (row → values
 * from column A), and the `tables` given, each named `Table<n>` with columns named as its header cells.
 */
function tablePackage(
  tables: readonly TableSpec[],
  headerWidth: number,
  cells: Readonly<Record<number, readonly (string | number)[]>> = {}
): Uint8Array {
  const cell = (row: number, col: number, value: string | number) =>
    typeof value === "number"
      ? `<c r="${columnLetters(col)}${row}"><v>${value}</v></c>`
      : `<c r="${columnLetters(col)}${row}" t="inlineStr"><is><t>${value}</t></is></c>`;
  const header = Array.from({ length: headerWidth }, (_, i) => cell(1, i + 1, `c${i + 1}`)).join(
    ""
  );
  const body = Object.entries(cells)
    .map(
      ([row, values]) =>
        `<row r="${row}">${values.map((v, i) => cell(Number(row), i + 1, v)).join("")}</row>`
    )
    .join("");
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.worksheet+xml"/>${tables.map((_, k) => `<Override PartName="/xl/tables/table${k + 1}.xml" ContentType="${CT}.table+xml"/>`).join("")}</Types>`,
    "_rels/.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1">${header}</row>${body}</sheetData><tableParts count="${tables.length}">${tables.map((_, k) => `<tablePart r:id="rId${k + 1}"/>`).join("")}</tableParts></worksheet>`,
    "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships xmlns="${PKG}">${tables.map((_, k) => `<Relationship Id="rId${k + 1}" Type="${REL}/table" Target="../tables/table${k + 1}.xml"/>`).join("")}</Relationships>`
  };
  tables.forEach(({ left, right, lastRow }, k) => {
    const ref = `${columnLetters(left)}1:${columnLetters(right)}${lastRow}`;
    const columns = Array.from(
      { length: right - left + 1 },
      (_, i) => `<tableColumn id="${i + 1}" name="c${left + i}"/>`
    ).join("");
    parts[`xl/tables/table${k + 1}.xml`] =
      `<table xmlns="${MAIN}" id="${k + 1}" name="Table${k + 1}" displayName="Table${k + 1}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="${right - left + 1}">${columns}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`;
  });
  const encoder = new TextEncoder();
  return createZipSync(
    Object.entries(parts).map(([name, xml]) => ({ name, data: encoder.encode(xml) }))
  );
}

const WHOLE_SHEET = tablePackage([{ left: 1, right: 16384, lastRow: 1048576 }], 16384);

function onlySheet(wb: ReturnType<typeof Workbook.create>) {
  return Workbook.listWorksheets(wb)[0];
}

describe("a table read from a file", () => {
  it("over the whole sheet is read without materialising its area", async () => {
    const ws = onlySheet(await Workbook.read(WHOLE_SHEET, { maxRows: 10 }));
    const [table] = Table.list(ws);
    expect(Table.getRef(table)).toBe("A1:XFD1048576");
    // The sheet holds the header row and nothing else; the table added no rows to it.
    expect(Row.getCount(ws)).toBe(1);
    expect(Cell.getValue(ws, "XFD1")).toBe("c16384");
  });

  it("over the whole sheet is written back with its extent, as XLSX and as XLSB", async () => {
    const wb = await Workbook.read(WHOLE_SHEET);
    for (const format of ["xlsx", "xlsb"] as const) {
      const ws = onlySheet(await Workbook.read(await Workbook.toBuffer(wb, { format })));
      expect(Table.getRef(Table.list(ws)[0])).toBe("A1:XFD1048576");
      expect(Row.getCount(ws)).toBe(1);
      expect(Cell.getValue(ws, "B1")).toBe("c2");
    }
  });

  it("costs nothing per row when a file holds many column-wide tables", async () => {
    const count = 256;
    const tables = Array.from({ length: count }, (_, k) => ({
      left: k + 1,
      right: k + 1,
      lastRow: 1048576
    }));
    const ws = onlySheet(await Workbook.read(tablePackage(tables, count)));
    expect(Table.list(ws)).toHaveLength(count);
    expect(Table.getRef(Table.list(ws)[count - 1])).toBe("IV1:IV1048576");
    expect(Row.getCount(ws)).toBe(1);
  });

  it("keeps the data rows the sheet holds, and counts the ones it does not", async () => {
    const ws = onlySheet(
      await Workbook.read(
        tablePackage([{ left: 1, right: 2, lastRow: 1000 }], 2, { 2: ["a", 1], 3: ["b", 2] })
      )
    );
    const [table] = Table.list(ws);
    expect(Row.getCount(ws)).toBe(3);
    const model = Table.getModel(table);
    expect(model.rows).toHaveLength(999);
    expect(model.rows.slice(0, 3)).toEqual([
      ["a", 1],
      ["b", 2],
      [null, null]
    ]);
    expect(model.rows[998]).toEqual([null, null]);
    // Reading the model creates nothing.
    expect(Row.getCount(ws)).toBe(3);
  });

  it("grows from its extent, not from the rows the sheet holds", async () => {
    const ws = onlySheet(
      await Workbook.read(tablePackage([{ left: 1, right: 2, lastRow: 1000 }], 2, { 2: ["a", 1] }))
    );
    const [table] = Table.list(ws);
    Table.addRow(table, ["z", 26]);
    expect(Table.getRef(table)).toBe("A1:B1001");
    expect(Cell.getValue(ws, "A1001")).toBe("z");
    expect(Cell.getValue(ws, "A2")).toBe("a");
    Table.removeRows(table, 0);
    expect(Table.getRef(table)).toBe("A1:B1000");
    expect(Cell.getValue(ws, "A2")).toBeNull();
    expect(Cell.getValue(ws, "A1000")).toBe("z");
  });

  it("is a structured reference over its whole extent", async () => {
    const wb = await Workbook.read(
      tablePackage([{ left: 1, right: 2, lastRow: 1000 }], 2, { 2: [5, 1], 3: [7, 2] })
    );
    const ws = onlySheet(wb);
    Cell.setValue(ws, "D1", { formula: "ROWS(Table1[c1])" });
    Cell.setValue(ws, "D2", { formula: "SUM(Table1[c1])" });
    calculateFormulas(wb);
    expect(Cell.getResult(ws, "D1")).toBe(999);
    expect(Cell.getResult(ws, "D2")).toBe(12);
  });

  it("travels through the sheet model without its rows, which are the sheet's cells", async () => {
    const ws = onlySheet(
      await Workbook.read(tablePackage([{ left: 1, right: 2, lastRow: 1000 }], 2, { 2: ["a", 1] }))
    );
    const model = Worksheet.getModel(ws);
    expect(model.tables[0].rows).toEqual([]);
    expect(model.tables[0].tableRef).toBe("A1:B1000");
    Worksheet.setModel(ws, model);
    const [table] = Table.list(ws);
    expect(Table.getRef(table)).toBe("A1:B1000");
    expect(Cell.getValue(ws, "A2")).toBe("a");
    expect(Row.getCount(ws)).toBe(2);
  });
});

describe("the deprecated Table.create", () => {
  it("leaves the rows of the model it was given as they were", () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    const rows = [[1], [2]];
    const model = { name: "T", ref: "A1", columns: [{ name: "a" }], rows };
    const table = Table.create(ws, model as Parameters<typeof Table.create>[1]);
    expect(model.rows).toBe(rows);
    expect(rows).toEqual([[1], [2]]);
    expect(Cell.getValue(ws, "A3")).toBe(2);
    expect(Table.getModel(table).rows).toEqual([[1], [2]]);
  });
});
