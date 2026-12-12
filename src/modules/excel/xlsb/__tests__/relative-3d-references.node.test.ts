/**
 * A rule's and a validation's reference to another sheet without `$` — `=Sheet2!A1>0` on `B2:B4` — moves with the
 * cell it is applied to, and in XLSB its `PtgRef3d` / `PtgArea3d` holds each relative axis as an offset from the
 * range's top-left cell. MS-XLSB says a 3D token holds positions outside a defined name; Excel writes offsets, and the
 * two read differently for every range that does not start at A1.
 *
 * `relative-3d-references.excel.xlsb` and its `.xlsx` twin are Excel's: Excel for Mac (16.x) opened an XLSX holding
 * `Sheet2!A1>0` on `B2:B4` (red), `SUM(Sheet2!A1:B1)>0` on `D3:D5` (green) and a custom validation `Sheet2!A1>0` on
 * `C2:C4`, over Sheet2's `A1:B3` = `1 0 / 0 0 / 1 1`, and saved it in both formats — so the records are Excel's
 * encoding of those rules, whoever stated them first.
 */
import { readFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { extractAll } from "@archive/unzip/extract";
import { Cell, ConditionalFormatting, DataValidation, Workbook } from "@excel";
import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import { iterateBiffRecords, XlsbReader } from "@excel/xlsb/binary";
import { readFrtHeader } from "@excel/xlsb/frt-header";
import { recordSpec } from "@excel/xlsb/spec/records";
import { describe, expect, it } from "vitest";

const DATA = join(dirname(fileURLToPath(import.meta.url)), "data");

const fixture = async (extension: "xlsb" | "xlsx") =>
  new Uint8Array(await readFile(join(DATA, `relative-3d-references.excel.${extension}`)));

/**
 * The formulas of the sheet's `BrtBeginCFRule14` and `BrtDVal14` records, as hex token streams, in order. Each starts
 * with its 3D token, whose `ixti` — an index into the workbook's `BrtExternSheet` table, which this writer numbers by
 * sheet and Excel by first use — is shown as `????`.
 */
async function templateTokens(bytes: Uint8Array): Promise<string[]> {
  const sheet = (await extractAll(bytes)).get("xl/worksheets/sheet1.bin")!.data;
  const out: string[] = [];
  for (const record of iterateBiffRecords(sheet, "sheet")) {
    const name = recordSpec(record.id)?.name;
    if (name === "BrtBeginCFRule14" || name === "BrtDVal14") {
      const { formulas } = readFrtHeader(new XlsbReader(record.payload, 0, name), name);
      out.push(
        ...formulas.map(
          formula =>
            `${name} ${Buffer.from(formula.rgce)
              .toString("hex")
              .replace(/^(3a|5a|7a|3b|5b|7b)[0-9a-f]{4}/, "$1????")}`
        )
      );
    }
  }
  return out;
}

const EXPECTED_RULES = [
  { ref: "B2:B4", formulae: ["Sheet2!A1>0"] },
  { ref: "D3:D5", formulae: ["SUM(Sheet2!A1:B1)>0"] }
];

function formulas(workbook: Workbook.Handle) {
  const sheet = Workbook.getWorksheet(workbook, "Sheet1")!;
  return {
    rules: ConditionalFormatting.list(sheet).map(block => ({
      ref: block.ref,
      formulae: (block.rules[0] as { formulae?: unknown }).formulae
    })),
    validations: DataValidation.list(sheet).map(validation => [
      validation.ref,
      (validation.rule as { formulae?: unknown }).formulae
    ])
  };
}

describe("a relative reference to another sheet in a rule or a validation", () => {
  it("reads Excel's offsets as the references the XLSX twin states", async () => {
    const expected = { rules: EXPECTED_RULES, validations: [["C2:C4", ["Sheet2!A1>0"]]] };
    expect(formulas(await Workbook.read(await fixture("xlsb")))).toEqual(expected);
    expect(formulas(await Workbook.read(await fixture("xlsx")))).toEqual(expected);
  });

  it("writes the tokens Excel wrote, from the XLSB and from its XLSX twin", async () => {
    const excel = await templateTokens(await fixture("xlsb"));
    // Row and column -1 from B2; rows -2, columns -3 and -2 from D3; row -1, column -2 from C2.
    expect(excel).toEqual([
      "BrtBeginCFRule14 5a????ffff0f00ffff1e00000d",
      "BrtBeginCFRule14 3b????feff0f00feff0f00fdfffeff191000001e00000d",
      "BrtDVal14 5a????ffff0f00feff1e00000d"
    ]);
    for (const source of ["xlsb", "xlsx"] as const) {
      const workbook = await Workbook.read(await fixture(source));
      // An edit, so the package is rebuilt rather than passed through.
      Cell.setValue(Workbook.getWorksheet(workbook, "Sheet1")!, "Z99", "rebuilt");
      const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
      await expectValidXlsb(written);
      expect(await templateTokens(written), source).toEqual(excel);
      expect(formulas(await Workbook.read(written)), source).toEqual(formulas(workbook));
    }
  });

  it("writes a rule made through the API the same way", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Sheet1");
    Workbook.addWorksheet(workbook, "Sheet2");
    ConditionalFormatting.add(sheet, {
      ref: "B2:B4",
      rules: [{ type: "expression", priority: 1, formulae: ["Sheet2!A1>0"] } as never]
    });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
    expect(await templateTokens(written)).toEqual(["BrtBeginCFRule14 5a????ffff0f00ffff1e00000d"]);
    expect(formulas(await Workbook.read(written)).rules).toEqual([EXPECTED_RULES[0]]);
  });
});
