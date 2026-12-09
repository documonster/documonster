/**
 * Builds the Excel oracle for `src/modules/excel/__tests__/workbook-settings-excel.node.test.ts`: a workbook stating
 * every workbook and calculation setting (`helpers/workbook-settings-oracle.ts`), saved by Microsoft Excel in each
 * format, and this library's writing of it in each format, opened and saved by Excel as XLSX.
 *
 * Excel's own XLSB and XLS show where it puts each setting, which the reader must find; Excel's saving of this
 * library's files shows that what the writer puts there is what Excel reads.
 *
 * Run: `node --import @oxc-node/core/register scripts/generate-workbook-settings-fixture.ts` (macOS, with Microsoft
 * Excel installed and no workbook open in it). `--source-only` writes the library's files and skips Excel.
 *
 * Writes, under `src/modules/excel/__tests__/data/workbook-settings/`:
 * - `source.xlsx`: the workbook;
 * - `excel.xlsx`, `excel.xlsb`, `excel.xls`: Excel's saving of it in each format;
 * - `written.xlsx`, `written.xlsb`, `written.xls`: this library's reading of `source.xlsx`, written in each format;
 * - `written-<format>.excel.xlsx`: Excel's saving of each as XLSX.
 */
import { copyFileSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import process from "node:process";

import { packZipSync, unpackZipSync } from "../src/modules/archive/zip-one-shot.ts";
import {
  QUOTED_CELL,
  withQuotedCell,
  withQuotePrefixFormat,
  withSettings
} from "../src/modules/excel/__tests__/helpers/workbook-settings-oracle.ts";
import { Cell, Workbook } from "../src/modules/excel/index.ts";
import { excelSandbox, saveWithExcel } from "./lib/excel-mac.ts";

const OUT = join(import.meta.dirname, "../src/modules/excel/__tests__/data/workbook-settings");
const SANDBOX = excelSandbox("documonster-workbook-settings");
const FORMATS = ["xlsx", "xlsb", "xls"] as const;

async function build(): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Cell.setValue(ws, "A1", 1);
  Cell.setValue(ws, "A2", { formula: "A1*2" });
  // A format's `quotePrefix`, which XLSB and XLS hold as an XF bit: the cell is given it below.
  Cell.setValue(ws, QUOTED_CELL, "007");
  const parts = new Map(
    [...unpackZipSync(await Workbook.toBuffer(wb))].map(([path, entry]) => [
      path,
      new TextDecoder().decode(entry.data)
    ])
  );
  const book = parts.get("xl/workbook.xml")!;
  parts.set("xl/workbook.xml", withSettings(withSettings(book, "workbookPr"), "calcPr"));
  parts.set(
    "xl/worksheets/sheet1.xml",
    withQuotedCell(withSettings(parts.get("xl/worksheets/sheet1.xml")!, "sheetPr"))
  );
  parts.set("xl/styles.xml", withQuotePrefixFormat(parts.get("xl/styles.xml")!));
  return packZipSync(parts);
}

async function main(): Promise<void> {
  mkdirSync(OUT, { recursive: true });
  const source = await build();
  writeFileSync(join(OUT, "source.xlsx"), source);
  for (const format of FORMATS) {
    const written = await Workbook.toBuffer(
      await Workbook.read(source),
      format === "xlsx" ? {} : { format, unsupported: "ignore" }
    );
    writeFileSync(join(OUT, `written.${format}`), written);
  }
  process.stdout.write(`wrote source.xlsx and written.* under ${OUT}\n`);
  if (process.argv.includes("--source-only")) {
    return;
  }
  rmSync(SANDBOX, { recursive: true, force: true });
  mkdirSync(SANDBOX, { recursive: true });
  copyFileSync(join(OUT, "source.xlsx"), join(SANDBOX, "source.xlsx"));
  for (const format of FORMATS) {
    saveWithExcel(join(SANDBOX, "source.xlsx"), join(SANDBOX, `excel.${format}`), format);
    copyFileSync(join(SANDBOX, `excel.${format}`), join(OUT, `excel.${format}`));
    copyFileSync(join(OUT, `written.${format}`), join(SANDBOX, `written.${format}`));
    saveWithExcel(
      join(SANDBOX, `written.${format}`),
      join(SANDBOX, `written-${format}.excel.xlsx`),
      "xlsx"
    );
    copyFileSync(
      join(SANDBOX, `written-${format}.excel.xlsx`),
      join(OUT, `written-${format}.excel.xlsx`)
    );
    process.stdout.write(`saved excel.${format} and written-${format}.excel.xlsx\n`);
  }
  rmSync(SANDBOX, { recursive: true, force: true });
}

if (import.meta.main) {
  await main();
}
