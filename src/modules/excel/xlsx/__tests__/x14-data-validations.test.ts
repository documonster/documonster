/**
 * A data validation Excel keeps in the worksheet's `x14` extension rather than in `<dataValidations>` — what it does
 * with a rule whose formula refers to another sheet — is read into the same model, and written back in
 * `<dataValidations>`, which Excel reads as the same rule (issue #296). The extension was never mapped, so such a rule
 * was dropped on read with nothing in the read report, and every save removed it.
 */
import { Archive } from "@archive";
import { Cell, DataValidation, Workbook } from "@excel";
import { expectValidXlsx } from "@excel/__tests__/helpers/expect-valid-xlsx";
import { describe, expect, it } from "vitest";

const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";

/**
 * An XLSX with sheets `Form` and `Lists`, `Form` carrying `rules` (`x14:dataValidation` markup) in the extension and
 * `classic` — a whole `<dataValidations>` element — where the schema puts it.
 */
async function withX14Validations(
  rules: string,
  { classic = "", container = "" }: { classic?: string; container?: string } = {}
): Promise<Uint8Array> {
  const handle = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(handle, "Form"), "A1", "Hazmat");
  const lists = Workbook.addWorksheet(handle, "Lists");
  Cell.setValue(lists, "A1", "Yes");
  Cell.setValue(lists, "A2", "No");
  const files = await Archive.unpackZip(await Workbook.toBuffer(handle));
  const entries = new Map([...files].map(([path, entry]) => [path, entry.data]));
  const sheet = new TextDecoder()
    .decode(entries.get("xl/worksheets/sheet1.xml"))
    .replace("</sheetData>", `</sheetData>${classic}`)
    .replace(
      "</worksheet>",
      `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}">` +
        `<x14:dataValidations count="1" xmlns:xm="${XM}"${container}>${rules}</x14:dataValidations>` +
        `</ext></extLst></worksheet>`
    );
  entries.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  return Archive.packZip(entries);
}

async function sheetXml(bytes: Uint8Array, path = "xl/worksheets/sheet1.xml"): Promise<string> {
  const files = await Archive.unpackZip(bytes);
  return new TextDecoder().decode(files.get(path)!.data);
}

const LIST =
  `<x14:dataValidation type="list" allowBlank="1" showErrorMessage="1">` +
  `<x14:formula1><xm:f>Lists!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>A2:A4</xm:sqref></x14:dataValidation>`;

describe("data validation kept in the x14 extension", () => {
  it("reads a list on another sheet as any other validation, and a save keeps it", async () => {
    const input = await withX14Validations(LIST);
    const { workbook, lost } = await Workbook.readWithDiagnostics(input);
    expect(lost).toEqual([]);
    const form = Workbook.getWorksheet(workbook, "Form")!;
    expect(DataValidation.list(form)).toEqual([
      {
        ref: "A2:A4",
        rule: {
          type: "list",
          formulae: ["Lists!$A$1:$A$2"],
          allowBlank: true,
          showErrorMessage: true
        }
      }
    ]);
    expect(DataValidation.find(form, "A2")).toEqual(DataValidation.list(form)[0]!.rule);

    const written = await Workbook.toBuffer(workbook);
    expect(await sheetXml(written)).toContain(
      '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="A2:A4">' +
        "<formula1>Lists!$A$1:$A$2</formula1></dataValidation></dataValidations>"
    );
    await expectValidXlsx(written);
    expect(
      DataValidation.list(Workbook.getWorksheet(await Workbook.read(written), "Form")!)
    ).toEqual(DataValidation.list(form));
  });

  it("reads both bounds, the operator, the texts and a multi-range sqref", async () => {
    const input = await withX14Validations(
      `<x14:dataValidation type="whole" operator="notBetween" showInputMessage="1" promptTitle="Rate" prompt="1 to 9">` +
        `<x14:formula1><xm:f>Lists!$B$1</xm:f></x14:formula1><x14:formula2><xm:f>Lists!$B$2</xm:f></x14:formula2>` +
        `<xm:sqref>B2:B3 D5</xm:sqref></x14:dataValidation>`
    );
    const form = Workbook.getWorksheet(await Workbook.read(input), "Form")!;
    const rule = {
      type: "whole",
      operator: "notBetween",
      formulae: ["Lists!$B$1", "Lists!$B$2"],
      showInputMessage: true,
      promptTitle: "Rate",
      prompt: "1 to 9"
    };
    expect(DataValidation.find(form, "B3")).toEqual(rule);
    expect(DataValidation.find(form, "D5")).toEqual(rule);
    expect(DataValidation.find(form, "C2")).toBeUndefined();
  });

  it("keeps the classic rules beside the extension's", async () => {
    const input = await withX14Validations(LIST, {
      classic:
        '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="C2">' +
        "<formula1>0</formula1></dataValidation></dataValidations>"
    });
    const form = Workbook.getWorksheet(await Workbook.read(input), "Form")!;
    expect(DataValidation.find(form, "C2")).toEqual({
      type: "whole",
      operator: "greaterThan",
      formulae: [0]
    });
    expect(DataValidation.find(form, "A3")).toMatchObject({ type: "list" });
  });

  it("keeps the container's settings where there is no classic container", async () => {
    const input = await withX14Validations(LIST, { container: ' disablePrompts="1"' });
    const written = await Workbook.toBuffer(await Workbook.read(input));
    expect(await sheetXml(written)).toContain('<dataValidations count="1" disablePrompts="1">');
    await expectValidXlsx(written);
  });

  it("keeps the extension container's settings beside the classic container's", async () => {
    const input = await withX14Validations(LIST, {
      container: ' disablePrompts="1"',
      classic:
        '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="C2">' +
        "<formula1>0</formula1></dataValidation></dataValidations>"
    });
    const written = await Workbook.toBuffer(await Workbook.read(input));
    expect(await sheetXml(written)).toContain('<dataValidations count="2" disablePrompts="1">');
  });

  it("does not lend a sheet's extension rules to the next sheet", async () => {
    const workbook = await Workbook.read(await withX14Validations(LIST));
    expect(DataValidation.list(Workbook.getWorksheet(workbook, "Lists")!)).toEqual([]);
  });
});
