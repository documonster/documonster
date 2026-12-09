/**
 * Builds the Excel oracle for `src/modules/excel/__tests__/kept-attributes-excel.node.test.ts`: a workbook whose parts
 * carry attributes the model gives no field — and so are kept as read and written back (`@excel/core/kept-attributes`)
 * — read and written by this library, opened in Microsoft Excel, and saved by Excel.
 *
 * The library's own tests show that what it reads it writes back. This shows that Excel reads what it wrote: that each
 * attribute, element and preserved fragment it puts back is one Excel opens without repairing and keeps when it saves.
 *
 * Run: `node --import @oxc-node/core/register scripts/generate-kept-attributes-fixture.ts` (macOS, with Microsoft
 * Excel installed and no workbook open in it).
 *
 * Writes, under `src/modules/excel/__tests__/data/kept-attributes/`:
 * - `source.xlsx`: the workbook, with the attributes spelt in;
 * - `written.xlsx`: this library's reading and writing of it;
 * - `written.excel.xlsx`: Excel's saving of `written.xlsx`.
 */
import { copyFileSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import process from "node:process";

import { packZipSync, unpackZipSync } from "../src/modules/archive/zip-one-shot.ts";
import { EDITS, EXPECTED } from "../src/modules/excel/__tests__/helpers/kept-attributes-oracle.ts";
import {
  Cell,
  Column,
  DataValidation,
  Image,
  Row,
  Table,
  Workbook
} from "../src/modules/excel/index.ts";
import { close, excelSandbox, openInExcel, saveAs } from "./lib/excel-mac.ts";

const OUT = join(import.meta.dirname, "../src/modules/excel/__tests__/data/kept-attributes");
const SANDBOX = excelSandbox("documonster-kept-attributes");

/** A 1×1 PNG. */
const PIXEL = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
  ),
  c => c.charCodeAt(0)
);

async function build(): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Row.setValues(ws, 1, ["a", "b"]);
  Row.setValues(ws, 2, [1, 2]);
  Row.setValues(ws, 3, [3, 4]);
  Cell.setValue(ws, "E1", "x");
  // A width, so the sheet has a `<col>` to carry `phonetic`.
  Column.setWidth(ws, "A", 12);
  DataValidation.add(ws, "F1", { type: "list", formulae: ['"x,y"'] } as never);
  Table.add(ws, {
    name: "T",
    ref: "A1",
    headerRow: true,
    columns: [{ name: "a" }, { name: "b" }],
    rows: [
      [1, 2],
      [3, 4]
    ]
  });
  Image.place(ws, Image.add(wb, { buffer: PIXEL, extension: "png" }), "H2:I4");
  const parts = new Map(
    [...unpackZipSync(await Workbook.toBuffer(wb))].map(([path, entry]) => [
      path,
      new TextDecoder().decode(entry.data)
    ])
  );
  for (const { part, find, replace } of EDITS) {
    const xml = parts.get(part);
    if (xml === undefined || !find.test(xml)) {
      throw new Error(`${part} has nothing matching ${find}`);
    }
    parts.set(part, xml.replace(find, replace));
  }
  return packZipSync(parts);
}

async function main(): Promise<void> {
  mkdirSync(OUT, { recursive: true });
  const source = await build();
  writeFileSync(join(OUT, "source.xlsx"), source);
  const written = await Workbook.toBuffer(await Workbook.read(source));
  writeFileSync(join(OUT, "written.xlsx"), written);
  process.stdout.write(`wrote source.xlsx and written.xlsx under ${OUT}\n`);
  if (process.argv.includes("--source-only")) {
    return;
  }
  rmSync(SANDBOX, { recursive: true, force: true });
  mkdirSync(SANDBOX, { recursive: true });
  const name = "documonster-kept.xlsx";
  copyFileSync(join(OUT, "written.xlsx"), join(SANDBOX, name));
  // A workbook Excel had to repair would not open as this name, and the wait would fail.
  openInExcel(join(SANDBOX, name), name);
  const saved = "kept-saved.xlsx";
  try {
    saveAs(name, join(SANDBOX, saved), "workbook normal file format");
  } finally {
    close(saved);
    close(name);
  }
  copyFileSync(join(SANDBOX, saved), join(OUT, "written.excel.xlsx"));
  rmSync(SANDBOX, { recursive: true, force: true });
  const back = unpackZipSync(new Uint8Array(readFileSync(join(OUT, "written.excel.xlsx"))));
  for (const { part, pattern, what } of EXPECTED) {
    const xml = back.get(part) === undefined ? "" : new TextDecoder().decode(back.get(part)!.data);
    process.stdout.write(`${pattern.test(xml) ? "kept   " : "DROPPED"} ${what}\n`);
  }
}

if (import.meta.main) {
  await main();
}
