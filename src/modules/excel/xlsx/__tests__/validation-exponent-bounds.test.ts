/**
 * A `whole` or `textLength` validation bound Excel writes with an exponent — `-1E+307`, `9.99999999999999E+307`, the
 * bounds of a rule accepting any whole number — is read as the number it is (issue #295). It was read with `parseInt`,
 * which stops at the `E`, so the rule came back as "between -1 and 9" and a save narrowed it to that. The XLSB and
 * XLS readers took the stored number all along; the three now agree.
 */
import { Archive } from "@archive";
import { Cell, DataValidation, Workbook } from "@excel";
import { expectValidXlsx } from "@excel/__tests__/helpers/expect-valid-xlsx";
import { describe, expect, it } from "vitest";

/** An XLSX whose Sheet1 carries `rules` — `<dataValidation>` markup — as its `<dataValidations>`. */
async function withValidations(rules: string): Promise<Uint8Array> {
  const handle = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(handle, "Sheet1"), "A1", "Capacity");
  const files = await Archive.unpackZip(await Workbook.toBuffer(handle));
  const entries = new Map([...files].map(([path, entry]) => [path, entry.data]));
  const sheet = new TextDecoder()
    .decode(entries.get("xl/worksheets/sheet1.xml"))
    .replace("</sheetData>", `</sheetData><dataValidations count="1">${rules}</dataValidations>`);
  entries.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  return Archive.packZip(entries);
}

const bounded = (type: string, sqref: string) =>
  `<dataValidation type="${type}" allowBlank="1" showErrorMessage="1" sqref="${sqref}">` +
  `<formula1>-1E+307</formula1><formula2>9.99999999999999E+307</formula2></dataValidation>`;

describe("a validation bound written with an exponent", () => {
  it.each(["whole", "textLength", "decimal"])("reads %s bounds whole", async type => {
    const workbook = await Workbook.read(await withValidations(bounded(type, "A2:A4")));
    expect(DataValidation.find(Workbook.getWorksheet(workbook, "Sheet1")!, "A3")).toMatchObject({
      type,
      formulae: [-1e307, 9.99999999999999e307]
    });
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "keeps a whole-number rule accepting any whole number through %s",
    async format => {
      const read = await Workbook.read(await withValidations(bounded("whole", "A2:A4")));
      const written = await Workbook.toBuffer(read, { format });
      if (format === "xlsx") {
        await expectValidXlsx(written);
      }
      const back = await Workbook.read(written);
      expect(DataValidation.find(Workbook.getWorksheet(back, "Sheet1")!, "A2")).toMatchObject({
        type: "whole",
        formulae: [-1e307, 9.99999999999999e307]
      });
    }
  );

  it("still reads a plain whole bound as an integer, and a formula as its text", async () => {
    const workbook = await Workbook.read(
      await withValidations(
        `<dataValidation type="whole" operator="between" sqref="B2"><formula1>10</formula1>` +
          `<formula2>$C$1+1</formula2></dataValidation>`
      )
    );
    expect(DataValidation.find(Workbook.getWorksheet(workbook, "Sheet1")!, "B2")).toMatchObject({
      formulae: [10, "$C$1+1"]
    });
  });
});
