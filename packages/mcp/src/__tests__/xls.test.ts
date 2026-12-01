/**
 * Excel 97–2003 (`.xls`) across the workbook tools.
 *
 * The property that matters is that the container follows the file: `Workbook.writeFile` is told the
 * format by the tool, so a `.xls` written or edited here must come back as BIFF8 in a compound file —
 * XLSX bytes behind a `.xls` name are what Excel opens with a warning and no tool here would notice.
 */

import { mkdtemp, readFile, realpath, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import { Cell, Table, Workbook, Worksheet } from "documonster/excel";

import { resolveConfig, type ServerConfig } from "../config.js";
import { docConvertTool } from "../tools/doc-convert.js";
import { inspectTool } from "../tools/inspect.js";
import { sheetEditTool } from "../tools/sheet-edit.js";
import { sheetReadTool } from "../tools/sheet-read.js";
import { sheetWriteTool } from "../tools/sheet-write.js";

interface Fixture {
  readonly config: ServerConfig;
  readonly root: string;
}

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

async function fixture(): Promise<Fixture> {
  const root = await realpath(await mkdtemp(path.join(tmpdir(), "documonster-mcp-xls-")));
  const base = resolveConfig([], { cwd: root });
  return { config: { ...base, outputRoot: root, allowInPlace: true }, root };
}

type Tool = {
  handler: (
    args: never,
    context: { config: ServerConfig }
  ) => Promise<{ content: readonly { type: string; text?: string }[]; isError?: boolean }>;
};

async function run(tool: Tool, fx: Fixture, args: Record<string, unknown>): Promise<string> {
  const result = await tool.handler(args as never, { config: fx.config });
  const text = result.content
    .filter(block => block.type === "text")
    .map(block => block.text ?? "")
    .join("\n");
  if (result.isError === true) {
    throw new Error(text);
  }
  return text;
}

async function makeXls(fx: Fixture, name = "book.xls"): Promise<string> {
  const wb = Workbook.create();
  Worksheet.addAoa(Workbook.addWorksheet(wb, "Data"), [
    ["region", "units"],
    ["APAC", 10],
    ["EMEA", 4]
  ]);
  Worksheet.addAoa(Workbook.addWorksheet(wb, "Notes"), [["do not touch"]]);
  await Workbook.writeFile(wb, path.join(fx.root, name), { format: "xls" });
  return name;
}

async function expectBiff8(fx: Fixture, name: string): Promise<Workbook.Handle> {
  const bytes = await readFile(path.join(fx.root, name));
  expect([...bytes.subarray(0, 8)]).toEqual(CFB_MAGIC);
  return await Workbook.readFile(path.join(fx.root, name));
}

describe(".xls support", () => {
  it("inspects a BIFF8 workbook as excel and lists its sheets", async () => {
    const fx = await fixture();
    const text = await run(inspectTool, fx, { path: await makeXls(fx) });
    expect(text).toContain("kind: **excel**");
    expect(text).toContain("`Data`");
    expect(text).not.toContain("Extension mismatch");
  });

  it("inspects an HTML table saved as .xls as excel", async () => {
    const fx = await fixture();
    await writeFile(
      path.join(fx.root, "export.xls"),
      "<html><body><table><tr><td>region</td><td>units</td></tr><tr><td>APAC</td><td>10</td></tr></table></body></html>",
      "utf8"
    );
    const text = await run(inspectTool, fx, { path: "export.xls" });
    expect(text).toContain("kind: **excel**");
  });

  it("still reports a CFB that is not a workbook as cfb", async () => {
    const fx = await fixture();
    await writeFile(
      path.join(fx.root, "old.doc"),
      new Uint8Array([...CFB_MAGIC, ...new Array<number>(32).fill(0x41)])
    );
    expect(await run(inspectTool, fx, { path: "old.doc" })).toContain("kind: **cfb**");
  });

  it("reads a sheet of an .xls", async () => {
    const fx = await fixture();
    const text = await run(sheetReadTool, fx, { path: await makeXls(fx), sheet: "Data" });
    expect(text).toContain("APAC");
    expect(text).toContain("EMEA");
  });

  it("writes an .xls as BIFF8", async () => {
    const fx = await fixture();
    const text = await run(sheetWriteTool, fx, {
      path: "out.xls",
      sheets: [{ name: "Data", rows: [["region"], ["APAC"]] }]
    });
    expect(text).toContain("Excel 97–2003");
    const wb = await expectBiff8(fx, "out.xls");
    expect(Cell.getValue(Workbook.getWorksheet(wb, "Data")!, "A2")).toBe("APAC");
  });

  it("refuses a write target that names no workbook format", async () => {
    const fx = await fixture();
    await expect(
      run(sheetWriteTool, fx, { path: "out.csv", sheets: [{ name: "Data", rows: [["a"]] }] })
    ).rejects.toThrow(/must name a workbook/);
  });

  it("edits an .xls in place and keeps it BIFF8", async () => {
    const fx = await fixture();
    const file = await makeXls(fx);
    await run(sheetEditTool, fx, {
      path: file,
      sheet: "Data",
      ops: [{ op: "set_cell", ref: "B2", value: 99 }]
    });
    const wb = await expectBiff8(fx, file);
    expect(Cell.getValue(Workbook.getWorksheet(wb, "Data")!, "B2")).toBe(99);
    expect(Cell.getValue(Workbook.getWorksheet(wb, "Notes")!, "A1")).toBe("do not touch");
  });

  it("converts xlsx to xls and xls back to xlsx", async () => {
    const fx = await fixture();
    const wb = Workbook.create();
    Worksheet.addAoa(Workbook.addWorksheet(wb, "Data"), [["region"], ["APAC"]]);
    await Workbook.writeFile(wb, path.join(fx.root, "in.xlsx"));

    const text = await run(docConvertTool, fx, { from: "in.xlsx", to: "out.xls" });
    expect(text).toContain("Excel 97–2003");
    await expectBiff8(fx, "out.xls");

    await run(docConvertTool, fx, { from: "out.xls", to: "round.xlsx" });
    const bytes = await readFile(path.join(fx.root, "round.xlsx"));
    expect(bytes.subarray(0, 2).toString("latin1")).toBe("PK");
    const round = await Workbook.readFile(path.join(fx.root, "round.xlsx"));
    expect(Cell.getValue(Workbook.getWorksheet(round, "Data")!, "A2")).toBe("APAC");
  });

  it("converts xls to csv and pdf, and csv to xls", async () => {
    const fx = await fixture();
    const file = await makeXls(fx);
    await run(docConvertTool, fx, { from: file, to: "out.csv", sheet: "Data" });
    expect(await readFile(path.join(fx.root, "out.csv"), "utf8")).toContain("APAC");

    await run(docConvertTool, fx, { from: file, to: "out.pdf" });
    const pdf = await readFile(path.join(fx.root, "out.pdf"));
    expect(pdf.subarray(0, 5).toString("latin1")).toBe("%PDF-");

    await writeFile(path.join(fx.root, "in.csv"), "region,units\nAMER,7\n", "utf8");
    await run(docConvertTool, fx, { from: "in.csv", to: "fromcsv.xls" });
    const wb = await expectBiff8(fx, "fromcsv.xls");
    expect(Cell.getValue(Workbook.getWorksheet(wb, "Sheet1")!, "A2")).toBe("AMER");
  });

  it("reports what XLS cannot carry when converting", async () => {
    const fx = await fixture();
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Data");
    Table.add(ws, {
      name: "T",
      ref: "A1",
      columns: [{ name: "a" }, { name: "b" }],
      rows: [[1, 2]]
    });
    await Workbook.writeFile(wb, path.join(fx.root, "table.xlsx"));
    const text = await run(docConvertTool, fx, { from: "table.xlsx", to: "out.xls" });
    expect(text).toContain("dropped");
    await expectBiff8(fx, "out.xls");
  });
});
