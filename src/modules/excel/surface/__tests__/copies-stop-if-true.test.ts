import { extractAll } from "@archive/unzip/extract";
import { ConditionalFormatting, Workbook } from "@excel";
import { requireEntryText } from "@excel/__tests__/helpers/zip-text";
import { describe, expect, it } from "vitest";

type Format = "xlsx" | "xlsb" | "xls";
const FORMATS: readonly Format[] = ["xlsx", "xlsb", "xls"];

async function roundTrip(workbook: Workbook.Handle, format: Format): Promise<Workbook.Handle> {
  return Workbook.read(await Workbook.toBuffer(workbook, { format }), { format });
}

function build(copies: number | undefined, stopIfTrue: boolean | undefined): Workbook.Handle {
  const workbook = Workbook.create();
  const sheet = Workbook.addWorksheet(workbook, "S", {
    pageSetup: copies === undefined ? {} : { copies }
  });
  ConditionalFormatting.add(sheet, {
    ref: "A1:A5",
    rules: [
      {
        type: "expression",
        formulae: ["A1>2"],
        priority: 1,
        ...(stopIfTrue === undefined ? {} : { stopIfTrue }),
        style: { font: { bold: true } }
      }
    ]
  });
  return workbook;
}

function sheetModel(workbook: Workbook.Handle) {
  return Workbook.getModel(workbook).worksheets[0]!;
}

describe.each(FORMATS)("%s", format => {
  it("keeps the number of copies", async () => {
    expect(sheetModel(await roundTrip(build(3, undefined), format)).pageSetup.copies).toBe(3);
  });

  it("reads no copy count back as absent", async () => {
    expect(
      sheetModel(await roundTrip(build(undefined, undefined), format)).pageSetup.copies
    ).toBeUndefined();
  });

  it("keeps a rule's stopIfTrue", async () => {
    const [on] = sheetModel(await roundTrip(build(undefined, true), format)).conditionalFormattings;
    expect(on!.rules[0]!.stopIfTrue).toBe(true);
    const [off] = sheetModel(
      await roundTrip(build(undefined, undefined), format)
    ).conditionalFormattings;
    expect(off!.rules[0]!.stopIfTrue).toBeUndefined();
  });
});

describe("XLSX markup", () => {
  it("writes copies and stopIfTrue as attributes", async () => {
    const bytes = await Workbook.toBuffer(build(2, true), { format: "xlsx" });
    const xml = requireEntryText(await extractAll(bytes), "xl/worksheets/sheet1.xml");
    expect(xml).toMatch(/<pageSetup[^>]* copies="2"/);
    expect(xml).toMatch(/<cfRule[^>]* stopIfTrue="1"/);
  });

  it("refuses a stopIfTrue that is not a boolean", () => {
    const sheet = Workbook.addWorksheet(Workbook.create(), "S");
    expect(() =>
      ConditionalFormatting.add(sheet, {
        ref: "A1",
        rules: [{ type: "expression", formulae: ["1"], stopIfTrue: "yes" as never }]
      })
    ).toThrow(/stopIfTrue/);
  });
});
