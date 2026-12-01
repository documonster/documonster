/**
 * The `.xls` writer against an external reader.
 *
 * A writer and a reader written together can agree with each other and both be wrong, so the files this writer
 * produces are opened by LibreOffice — converted to XLSX — and the XLSX read back with this library. What survives
 * that trip is what another application understood. Skipped when `soffice` is not installed.
 *
 * Four things LibreOffice does on its own account, so they are not asserted through it (`structure.node.test.ts`
 * checks the records themselves): it has no boolean or error cell type and turns both into `TRUE()`/`NA()` formulas;
 * it has no very-hidden state and reads one as hidden; and a headless conversion does not carry the sheet view's
 * panes — its own `.xls` of a frozen sheet loses them the same way.
 */
import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";

import { extractAll } from "@archive/unzip/extract";
import { Cell, Column, DataValidation, Row, Workbook } from "@excel";
import { buildFeatureWorkbook } from "@excel/xls/__tests__/write/feature-workbook";
import { writeXlsPackage } from "@excel/xls/write/package";
import { describe, expect, it } from "vitest";

const execFileAsync = promisify(execFile);

const SOFFICE = [
  process.env.LIBREOFFICE_BIN,
  "/opt/homebrew/bin/soffice",
  "/Applications/LibreOffice.app/Contents/MacOS/soffice",
  "/usr/bin/soffice"
].find((candidate): candidate is string => candidate !== undefined && existsSync(candidate));

/** Write `workbook` as `.xls`, convert it with LibreOffice, and read the XLSX it produced. */
async function throughLibreOffice(
  workbook: Workbook.Handle,
  name: string
): Promise<{
  readonly back: Workbook.Handle;
  readonly xlsx: Uint8Array;
  readonly unsupported: readonly string[];
}> {
  const written = await writeXlsPackage(Workbook.getModel(workbook));
  // A directory of its own per run: two runs sharing one (and its LibreOffice profile) removed each other's files.
  const dir = await mkdtemp(join(tmpdir(), `documonster-xls-${name}-`));
  try {
    const input = join(dir, `${name}.xls`);
    await writeFile(input, written.bytes);
    await execFileAsync(
      SOFFICE!,
      [
        `-env:UserInstallation=file://${join(dir, "profile")}`,
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        dir,
        input
      ],
      { timeout: 120_000 }
    );
    const xlsx = new Uint8Array(await readFile(join(dir, `${name}.xlsx`)));
    return { back: await Workbook.read(xlsx), xlsx, unsupported: written.unsupported };
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

describe.skipIf(SOFFICE === undefined)("xls writer, read by LibreOffice", () => {
  it("keeps values, formulas, styles, layout, names and validations", async () => {
    const { back, xlsx, unsupported } = await throughLibreOffice(
      buildFeatureWorkbook(),
      "features"
    );
    expect(unsupported).toEqual([]);
    const form = Workbook.getWorksheet(back, "RFP Form")!;
    expect(form).toBeDefined();

    expect.soft(Cell.getValue(form, "B1")).toBe("Acme Supplies Ltd.");
    expect.soft(Cell.getValue(form, "B2")).toBe(42);
    expect.soft(Cell.getValue(form, "B3")).toBe(19.99);
    expect.soft(Cell.getFormula(form, "B4")).toBe("B2*B3");
    expect.soft(Cell.getResult(form, "B4")).toBeCloseTo(839.58);
    expect.soft(Cell.getResult(form, "B5")).toBe(true);
    expect.soft(Cell.getValue(form, "B6")).toEqual(new Date(Date.UTC(2026, 11, 31)));
    expect.soft(Cell.getNumFmt(form, "B6")).toBe("yyyy\\-mm\\-dd");
    expect.soft(Cell.getResult(form, "B7")).toEqual({ error: "#N/A" });
    expect.soft(Cell.getFormula(form, "B8")).toBe('IF(B5,"Yes","No")');
    expect.soft(Cell.getResult(form, "B8")).toBe("Yes");
    expect.soft(Cell.getFormula(form, "B9")).toBe("SUM(Lists!B1:B3)");
    expect.soft(Cell.getResult(form, "B9")).toBe(6);
    expect.soft(Cell.getText(form, "B10")).toBe("Bold and red");
    expect.soft(Cell.getText(form, "B11")).toBe("中文 Ünïcødé");
    expect.soft(Cell.getValue(form, "B12")).toBe(123456789.123);
    expect.soft(Cell.getFormula(form, "B13")).toBe("SUM(Prices)");
    expect.soft(Cell.getFormula(form, "B14")).toBe("IFERROR(1/0,-1)");
    expect.soft(Cell.getResult(form, "B14")).toBe(-1);
    expect.soft(Cell.getFormula(form, "B15")).toBe("EOMONTH(DATE(2026,1,15),0)");
    expect.soft(Cell.getResult(form, "B15")).toBe(46053);

    expect.soft(Cell.getFont(form, "A1")).toMatchObject({ bold: true, size: 14, name: "Arial" });
    expect.soft(Cell.getFont(form, "A1")?.color?.argb?.slice(-6)).toBe("003366");
    const fill = (address: string): string | undefined =>
      (
        Cell.getFill(form, address) as { fgColor?: { argb?: string } } | undefined
      )?.fgColor?.argb?.slice(-6);
    expect.soft(Cell.getFill(form, "B1")).toMatchObject({ type: "pattern", pattern: "solid" });
    expect.soft(fill("B1")).toBe("FFFF99");
    // Not in the default palette: carried by overriding a palette slot.
    expect.soft(fill("B2")).toBe("12AB34");
    expect.soft(Cell.getBorder(form, "B3")).toMatchObject({
      top: { style: "thin" },
      bottom: { style: "double" },
      left: { style: "medium" },
      right: { style: "dashed" }
    });
    expect.soft(Cell.getNumFmt(form, "B3")).toBe("#,##0.00");
    expect.soft(Cell.getAlignment(form, "A4")).toMatchObject({
      horizontal: "center",
      vertical: "middle",
      wrapText: true
    });
    // This library's XLSX reader does not model cell protection, so the XF LibreOffice wrote for B1 is read directly.
    const parts = await extractAll(xlsx);
    const sheetXml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml")!.data);
    const stylesXml = new TextDecoder().decode(parts.get("xl/styles.xml")!.data);
    const b1Style = Number(/<c r="B1" s="(\d+)"/.exec(sheetXml)?.[1]);
    const cellXfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)![1]!.split("</xf>");
    expect.soft(cellXfs[b1Style]).toContain('locked="false"');

    expect.soft(Column.getWidth(form, "A")).toBeCloseTo(24, 0);
    expect.soft(Column.getWidth(form, "B")).toBeCloseTo(30, 0);
    expect.soft(Column.isHidden(form, "D")).toBe(true);
    expect.soft(Row.getHeight(form, 1)).toBeCloseTo(30, 0);
    expect.soft(Row.isHidden(form, 20)).toBe(true);
    expect.soft(Cell.getMergeMasterAddress(form, "C18")).toBe("A17");
    expect.soft(sheetXml).toContain('<tabColor rgb="FF1F7A3D"/>');

    expect.soft(Workbook.getWorksheet(back, "Lists")!.state).toBe("hidden");
    expect.soft(Workbook.getWorksheet(back, "Secret")!.state).not.toBe("visible");

    const model = Workbook.getModel(back);
    const names = model.definedNames.map(
      name => `${name.name}@${name.localSheetId ?? "*"}=${name.ranges.join(",")}`
    );
    expect.soft(names).toContain("Tiers@*=Lists!$A$1:$A$3");
    expect.soft(names).toContain("Prices@*='RFP Form'!$B$1:$B$3");
    expect.soft(names).toContain("LocalQty@0='RFP Form'!$B$2");
    expect.soft(form.pageSetup.printArea).toBe("A1:C20");
    expect.soft(form.pageSetup.printTitlesRow).toBe("1:1");

    // LibreOffice writes a `formula2` of 0 for a rule with none, so only the first is compared.
    const list = DataValidation.find(form, "C3") as { formulae?: unknown[] } | undefined;
    expect.soft(list).toMatchObject({
      type: "list",
      allowBlank: true,
      error: "Choose a tier from the list",
      errorTitle: "Pick one"
    });
    expect.soft(list?.formulae?.[0]).toBe("Tiers");
    const explicit = DataValidation.find(form, "C6") as { formulae?: unknown[] } | undefined;
    expect.soft(explicit?.formulae?.[0]).toBe('"Yes,No,Maybe"');
    expect.soft(DataValidation.find(form, "B2")).toMatchObject({
      type: "whole",
      operator: "between",
      formulae: [1, 1000],
      prompt: "1 to 1000",
      promptTitle: "Quantity"
    });
    const custom = DataValidation.find(form, "C7") as { formulae?: unknown[] } | undefined;
    expect.soft(custom?.formulae?.[0]).toBe("LEN(C7)<10");
    const crossSheet = DataValidation.find(form, "C10") as { formulae?: unknown[] } | undefined;
    expect.soft(crossSheet?.formulae?.[0]).toBe("Lists!$A$1:$A$3");
  }, 180_000);
});
