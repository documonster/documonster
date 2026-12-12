/**
 * The `x14` conditional formatting of an XLSB, read from Excel's own records.
 *
 * The payloads below are copied byte for byte from workbooks Excel 365 saved (formulon's corpus, Apache-2.0: the
 * `cfcompanion/formula_other_sheet` and `win/x14_structural/single_databar_0_base` fixtures), and each expected model
 * is what this library reads from Excel's XLSX save of the same workbook. They are here, rather than only in the
 * pinned corpus, so the layout is checked without a download; `x14-corpus.node.test.ts` holds the whole files to it.
 */
import { Archive } from "@archive";
import { extractAll } from "@archive/unzip/extract";
import { packZipSync } from "@archive/zip-one-shot";
import { Cell, ConditionalFormatting, Workbook } from "@excel";
import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import { keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { encodeBiffRecord, iterateBiffRecords } from "@excel/xlsb/binary";
import { encodeCfFormula } from "@excel/xlsb/conditional-format";
import {
  formatGuid,
  readCfIcon,
  readCfvo14,
  readDatabar14,
  readIconSet14
} from "@excel/xlsb/conditional-format-14";
import { requireRecordSpec } from "@excel/xlsb/spec/records";
import { concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

const hex = (text: string): Uint8Array =>
  Uint8Array.from(text.match(/../g)!.map(byte => Number.parseInt(byte, 16)));

/** Records by name and hex payload, framed. */
function records(list: readonly (readonly [string, string?])[]): Uint8Array {
  return concatUint8Arrays(
    list.map(([name, payload]) =>
      encodeBiffRecord(requireRecordSpec(name).id, payload === undefined ? undefined : hex(payload))
    )
  );
}

/** An XLSB with sheets `names`, `block` spliced into the first sheet before `before`. */
async function withRecords(
  names: readonly string[],
  block: Uint8Array,
  before: string
): Promise<Uint8Array> {
  const workbook = Workbook.create();
  for (const name of names) {
    Cell.setValue(Workbook.addWorksheet(workbook, name), "A1", 1);
  }
  const files = await extractAll(await Workbook.toBuffer(workbook, { format: "xlsb" }));
  const entries = new Map([...files].map(([path, file]) => [path, file.data]));
  const sheet = entries.get("xl/worksheets/sheet1.bin")!;
  const at = [...iterateBiffRecords(sheet, "sheet1")].find(
    entry => entry.id === requireRecordSpec(before).id
  )!.offset;
  entries.set(
    "xl/worksheets/sheet1.bin",
    concatUint8Arrays([sheet.subarray(0, at), block, sheet.subarray(at)])
  );
  return packZipSync(entries);
}

describe("x14 conditional formatting in XLSB", () => {
  it("formats a GUID as XLSX writes an x14 id", () => {
    expect(formatGuid(hex("110c2a3f0000004080000000000000b1"))).toBe(
      "{3F2A0C11-0000-4000-8000-0000000000B1}"
    );
  });

  it("reads an expression naming another sheet, with its own format", async () => {
    // `A1>Sheet2!$A$1` on A1:A10, filled #FFC7CE: Excel's `BrtBeginConditionalFormattings` block, as it wrote it.
    const block = records([
      ["BrtFRTBegin", "020e0000"],
      ["BrtBeginConditionalFormattings"],
      [
        "BrtBeginConditionalFormatting14",
        "02000000010000000200000001000000000000000900000000000000000000000100000000000000"
      ],
      [
        "BrtBeginCFRule14",
        "04000000010000000200000011000000000000004c0000000000c05a01000000000000000d0200000001000000000000000100" +
          "0000000000000000000000000000000013000000000000000000000000000000000000000e000000000000000100000001000000"
      ],
      ["BrtBeginDXFs", "0000000001000000"],
      ["BrtDXF", "00000000008000000300000005000101000c0005ff0000ffc7ceff02000c0005ff0000ffc7ceff"],
      ["BrtEndDXFs"],
      ["BrtEndCFRule14"],
      ["BrtEndConditionalFormatting14"],
      ["BrtEndConditionalFormattings"],
      ["BrtFRTEnd"]
    ]);
    const bytes = await withRecords(["Sheet1", "Sheet2"], block, "BrtEndSheet");
    const { workbook, lost } = await Workbook.readWithDiagnostics(bytes);
    expect(lost).toEqual([]);
    expect(ConditionalFormatting.list(Workbook.getWorksheet(workbook, "Sheet1")!)).toEqual([
      {
        ref: "A1:A10",
        rules: [
          expect.objectContaining({
            type: "expression",
            priority: 1,
            x14Id: "{00000000-000E-0000-0000-000001000000}",
            formulae: ["A1>Sheet2!$A$1"],
            style: expect.objectContaining({
              fill: {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FFFFC7CE" },
                bgColor: { argb: "FFFFC7CE" }
              }
            })
          })
        ]
      }
    ]);
  });

  it("pairs a classic data bar with its x14 half by the GUID in BrtCFRuleExt", async () => {
    const classic = records([
      ["BrtBeginConditionalFormatting", "01000000000000000100000000000000050000000000000000000000"],
      [
        "BrtBeginCFRule",
        "0400000003000000ffffffff010000000000000000000000000000000000000000000000000000000000ffffffff"
      ],
      ["BrtBeginDatabar", "0a5a01"],
      ["BrtCFVO", "020000000000000000000000000000000000000000000000"],
      ["BrtCFVO", "030000000000000000000000000000000000000000000000"],
      ["BrtColor", "05ff0000638ec6ff"],
      ["BrtEndDatabar"],
      ["BrtFRTBegin", "020e0000"],
      ["BrtCFRuleExt", "000000001a8c8d390dace94e95b03f8cc7e59667"],
      ["BrtFRTEnd"],
      ["BrtEndCFRule"],
      ["BrtEndConditionalFormatting"]
    ]);
    const x14 = records([
      ["BrtFRTBegin", "020e0000"],
      ["BrtBeginConditionalFormattings"],
      [
        "BrtBeginConditionalFormatting14",
        "02000000010000000200000001000000000000000500000000000000000000000100000000000000"
      ],
      [
        "BrtBeginCFRule14",
        "00000000040000000000000000000000ffffffff000000000000000000000000000000000000000000000000000000000000" +
          "1a8c8d390dace94e95b03f8cc7e5966701000000"
      ],
      ["BrtBeginDatabar14", "0000000000640100010600"],
      ["BrtCFVO14", "00000000020000000000000000000000000000000000000000000000"],
      ["BrtCFVO14", "00000000030000000000000000000000000000000000000000000000"],
      ["BrtColor14", "0000000005ff0000638ec6ff"],
      ["BrtColor14", "0000000005ff0000000000ff"],
      ["BrtEndDatabar14"],
      ["BrtEndCFRule14"],
      ["BrtEndConditionalFormatting14"],
      ["BrtEndConditionalFormattings"],
      ["BrtFRTEnd"]
    ]);
    const workbook = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(workbook, "Sheet1"), "A1", 1);
    const files = await extractAll(await Workbook.toBuffer(workbook, { format: "xlsb" }));
    const entries = new Map([...files].map(([path, file]) => [path, file.data]));
    const sheet = entries.get("xl/worksheets/sheet1.bin")!;
    const list = [...iterateBiffRecords(sheet, "sheet1")];
    // The classic block after the sheet data, the x14 block among the future records at the end.
    const data = list.findIndex(entry => entry.id === requireRecordSpec("BrtEndSheetData").id);
    const end = list.find(entry => entry.id === requireRecordSpec("BrtEndSheet").id)!;
    const afterData = list[data + 1]!.offset;
    entries.set(
      "xl/worksheets/sheet1.bin",
      concatUint8Arrays([
        sheet.subarray(0, afterData),
        classic,
        sheet.subarray(afterData, end.offset),
        x14,
        sheet.subarray(end.offset)
      ])
    );
    const read = await Workbook.read(packZipSync(entries));
    // As the XLSX reader reads Excel's XLSX save of this workbook.
    expect(ConditionalFormatting.list(Workbook.getWorksheet(read, "Sheet1")!)).toEqual([
      {
        ref: "A1:A6",
        rules: [
          {
            type: "dataBar",
            priority: 1,
            cfvo: [{ type: "min" }, { type: "max" }],
            color: { argb: "FF638EC6" },
            x14Id: "{398D8C1A-AC0D-4EE9-95B0-3F8CC7E59667}",
            minLength: 0,
            maxLength: 100,
            border: false,
            gradient: true,
            negativeBarColorSameAsPositive: false,
            negativeBarBorderColorSameAsPositive: true,
            axisPosition: "middle",
            direction: "context",
            negativeFillColor: { argb: "FF638EC6" },
            axisColor: { argb: "FF000000" }
          }
        ]
      }
    ]);
  });

  it("names a data bar's colours by the flags that say which follow", () => {
    // Excel's V7: a bar of its own with a border and custom negative colours — five colours, in their fixed order.
    const bar = readDatabar14(hex("00000000055f000200" + "0d00"), true)!;
    expect(bar.settings).toMatchObject({
      minLength: 5,
      maxLength: 95,
      showValue: false,
      direction: "rightToLeft",
      axisPosition: "auto",
      border: true,
      gradient: false,
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: false
    });
    expect(bar.colors).toEqual([
      "color",
      "borderColor",
      "negativeFillColor",
      "negativeBorderColor",
      "axisColor"
    ]);
    // The x14 half of a classic bar has no positive colour here, and no axis colour when there is no axis.
    expect(readDatabar14(hex("00000000006401000206" + "00"), false)!.colors).toEqual([
      "negativeFillColor"
    ]);
  });

  it("reads a custom icon set and its icons", () => {
    // Excel's custom_iconset: 3Arrows with fCustom, then 3Triangles #0, no icon, 5Boxes #4.
    expect(readIconSet14(hex("00000000000000003900"))).toEqual({
      iconSet: "3Arrows",
      reverse: false,
      showValue: true
    });
    expect(readCfIcon(hex("000000001200000000000000"))).toEqual({
      iconSet: "3Triangles",
      iconId: 0
    });
    expect(readCfIcon(hex("00000000ffffffffffffffff"))).toEqual({ iconSet: "NoIcons", iconId: 0 });
    expect(readCfIcon(hex("000000001300000004000000"))).toEqual({ iconSet: "5Boxes", iconId: 4 });
  });

  it("reads a threshold's formula from the FRTHeader, and a number from numParam", () => {
    // Excel's F1: `$D$1`, then a plain 33%.
    expect(
      readCfvo14(
        hex(
          "04000000010000000200000007000000000000004400000000030007000000000000000000000000000000000000000007000000"
        ),
        "sheet1",
        {},
        "A1:A10"
      )
    ).toEqual({ type: "formula", value: "$D$1" });
    expect(
      readCfvo14(
        hex("00000000040000000000000000804040010000000100000000000000"),
        "sheet1",
        {},
        "A1:A10"
      )
    ).toEqual({ type: "percent", value: 33 });
  });

  it("writes a rule naming another sheet to the x14 extension, and reads it back", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "expression",
          priority: 1,
          formulae: ["Settings!$B$1=1"],
          style: {
            fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFF0000" } }
          } as never
        }
      ]
    });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
    await expectValidXlsb(written);
    const sheet = (await extractAll(written)).get("xl/worksheets/sheet1.bin")!.data;
    const names = [...iterateBiffRecords(sheet, "sheet")].map(record => record.id);
    expect(names).not.toContain(requireRecordSpec("BrtBeginCFRule").id);
    expect(names).toContain(requireRecordSpec("BrtBeginCFRule14").id);
    expect(
      ConditionalFormatting.list(Workbook.getWorksheet(await Workbook.read(written), "S")!)
    ).toMatchObject([
      { ref: "A1:A3", rules: [{ type: "expression", formulae: ["Settings!$B$1=1"] }] }
    ]);
  });

  it("writes a data bar's Excel 2010 settings in its x14 half instead of reporting them lost", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    const bar = {
      type: "dataBar",
      priority: 1,
      cfvo: [{ type: "min" }, { type: "max" }],
      color: { argb: "FF638EC6" },
      gradient: false,
      border: true,
      borderColor: { argb: "FF000000" },
      negativeFillColor: { argb: "FFFF0000" },
      axisPosition: "middle",
      direction: "rightToLeft",
      minLength: 0,
      maxLength: 100
    };
    ConditionalFormatting.add(ws, { ref: "B1:B5", rules: [bar as never] });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
    await expectValidXlsb(written);
    const sheet = (await extractAll(written)).get("xl/worksheets/sheet1.bin")!.data;
    const ids = [...iterateBiffRecords(sheet, "sheet")].map(record => record.id);
    expect(ids).toContain(requireRecordSpec("BrtCFRuleExt").id);
    expect(ids).toContain(requireRecordSpec("BrtBeginDatabar14").id);
    const [block] = ConditionalFormatting.list(
      Workbook.getWorksheet(await Workbook.read(written), "S")!
    );
    const { priority: _priority, ...expected } = bar;
    expect(block!.rules[0]).toMatchObject(expected);
  });

  /** The `BrtBeginCFRule` and `BrtBeginCFRule14` payloads of a sheet, in order. */
  async function rulePayloads(bytes: Uint8Array) {
    const sheet = (await extractAll(bytes)).get("xl/worksheets/sheet1.bin")!.data;
    const classic = requireRecordSpec("BrtBeginCFRule").id;
    const x14 = requireRecordSpec("BrtBeginCFRule14").id;
    return [...iterateBiffRecords(sheet, "sheet")]
      .filter(record => record.id === classic || record.id === x14)
      .map(record => ({
        x14: record.id === x14,
        view: new DataView(record.payload.buffer, record.payload.byteOffset)
      }));
  }

  it("numbers priorities once, in the sheet's order, across the classic and the x14 rules", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [{ type: "expression", formulae: ["Settings!$B$1=1"] } as never]
    });
    ConditionalFormatting.add(ws, {
      ref: "B1:B3",
      rules: [{ type: "expression", formulae: ["B1>0"] } as never]
    });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
    // The classic records come first in the sheet, the extension after them: the first rule is written second.
    expect((await rulePayloads(written)).map(rule => rule.x14)).toEqual([false, true]);
    const back = ConditionalFormatting.list(
      Workbook.getWorksheet(await Workbook.read(written), "S")!
    );
    expect(back.map(block => [block.ref, block.rules[0]!.priority])).toEqual([
      ["B1:B3", 2],
      ["A1:A3", 1]
    ]);
  });

  it("writes fStopTrue clear for a graphical rule, as the specification requires", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "colorScale",
          priority: 1,
          stopIfTrue: true,
          cfvo: [{ type: "min" }, { type: "max" }],
          color: [{ argb: "FFFF0000" }, { argb: "FF00FF00" }]
        } as never
      ]
    });
    const [rule] = await rulePayloads(await Workbook.toBuffer(workbook, { format: "xlsb" }));
    // iType, iTemplate, dxfId, iPri, iParam, reserved1, reserved2: the flag word is at 28.
    expect(rule!.view.getUint16(28, true) & 0b10).toBe(0);
  });

  it("refuses custom icons that do not match the thresholds one for one", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    expect(() =>
      ConditionalFormatting.add(ws, {
        ref: "A1:A3",
        rules: [
          {
            type: "iconSet",
            priority: 1,
            iconSet: "3Arrows",
            cfvo: [
              { type: "percent", value: 0 },
              { type: "percent", value: 33 },
              { type: "percent", value: 67 }
            ],
            icons: [{ iconSet: "3Stars", iconId: 0 }]
          }
        ]
      })
    ).toThrow(/icons/);
  });

  it("reports custom icons a file gives that do not match its thresholds", async () => {
    // Read from a file, the rule reaches the writer unchecked: `fCustom` then promises an icon per threshold.
    const source = Workbook.create();
    Workbook.addWorksheet(source, "S");
    const files = await Archive.unpackZip(await Workbook.toBuffer(source));
    const entries = new Map([...files].map(([path, entry]) => [path, entry.data]));
    const sheet = new TextDecoder()
      .decode(entries.get("xl/worksheets/sheet1.xml"))
      .replace(
        "</worksheet>",
        '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ' +
          'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>' +
          '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
          '<x14:cfRule type="iconSet" priority="1" id="{00000000-000E-0000-0000-000001000000}">' +
          '<x14:iconSet iconSet="3Arrows" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
          '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
          '<x14:cfIcon iconSet="3Stars" iconId="0"/></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref>' +
          "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"
      );
    entries.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
    const workbook = await Workbook.read(await Archive.packZip(entries));
    const error = await Workbook.toBuffer(workbook, { format: "xlsb" }).catch(
      (cause: unknown) => cause
    );
    expect(error).toBeInstanceOf(ExcelUnsupportedFeatureError);
    expect((error as ExcelUnsupportedFeatureError).items.join("\n")).toContain(
      "1 custom icon(s) for 3 threshold(s)"
    );
  });

  it("writes a custom icon set typed through the API, an icon stating no position taking its slot's", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "iconSet",
          priority: 1,
          iconSet: "3Arrows",
          cfvo: [
            { type: "percent", value: 0 },
            { type: "percent", value: 33 },
            { type: "percent", value: 67 }
          ],
          icons: [
            { iconSet: "3Stars", iconId: 2 },
            { iconSet: "NoIcons", iconId: 0 },
            { iconSet: "3Flags" }
          ]
        }
      ]
    });
    const expected = [
      { iconSet: "3Stars", iconId: 2 },
      { iconSet: "NoIcons", iconId: 0 },
      { iconSet: "3Flags", iconId: 2 }
    ];
    for (const format of ["xlsx", "xlsb"] as const) {
      const back = await Workbook.read(await Workbook.toBuffer(workbook, { format }));
      expect(
        (
          ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!)[0]!.rules[0] as {
            icons?: unknown;
          }
        ).icons,
        format
      ).toEqual(expected);
    }
  });

  it("keeps a block's pivot scope through an XLSB round trip", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "Settings");
    const block = {
      ref: "A1:A3",
      rules: [{ type: "expression", priority: 1, formulae: ["Settings!$A$1>0"] }]
    };
    ConditionalFormatting.add(
      ws,
      withKeptAttributes(block, "conditionalFormatting", { pivot: "1" }) as never
    );
    const back = await Workbook.read(await Workbook.toBuffer(workbook, { format: "xlsb" }));
    const [read] = ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!);
    expect(keptAttributesOf(read, "conditionalFormatting")).toEqual({ pivot: "1" });
  });

  it("leaves no BrtExternSheet entry behind for a rule it could not write", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    Workbook.addWorksheet(workbook, "One");
    Workbook.addWorksheet(workbook, "Two");
    // The first operand is encoded — a span of sheets, which appends an entry — before the second is refused.
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "cellIs",
          operator: "between",
          priority: 1,
          formulae: ["One:Two!$A$1", "RANK(A1,{1,2,3})"]
        } as never
      ]
    });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb", unsupported: "ignore" });
    await expectValidXlsb(written);
    const book = (await extractAll(written)).get("xl/workbook.bin")!.data;
    const externSheet = requireRecordSpec("BrtExternSheet").id;
    expect(
      [...iterateBiffRecords(book, "workbook")].some(record => record.id === externSheet)
    ).toBe(false);
  });

  it("writes a data bar's colours exactly when its settings call for them, as XLSX does", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    const bar = {
      type: "dataBar",
      priority: 1,
      cfvo: [{ type: "min" }, { type: "max" }],
      color: { argb: "FF638EC6" },
      border: true,
      axisPosition: "none",
      // Stated for a slot the bar does not have: negative bars take the positive colour.
      negativeBarColorSameAsPositive: true,
      negativeFillColor: { argb: "FF00FF00" }
    };
    ConditionalFormatting.add(ws, { ref: "A1:A3", rules: [bar as never] });
    const expected = {
      border: true,
      borderColor: { argb: "FF638EC6" },
      axisPosition: "none",
      negativeBarColorSameAsPositive: true
    };
    for (const format of ["xlsb", "xlsx"] as const) {
      const back = await Workbook.read(await Workbook.toBuffer(workbook, { format }));
      const [rule] = ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!)[0]!
        .rules as unknown as Record<string, unknown>[];
      expect(rule, format).toMatchObject(expected);
      expect(rule!.negativeFillColor, format).toBeUndefined();
      expect(rule!.axisColor, format).toBeUndefined();
    }
  });

  it("keeps a pivot block and a cell block on the same range apart", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(
      ws,
      withKeptAttributes(
        { ref: "A1:A5", rules: [{ type: "expression", priority: 1, formulae: ["A1>0"] }] },
        "conditionalFormatting",
        { pivot: "1" }
      ) as never
    );
    ConditionalFormatting.add(ws, {
      ref: "A1:A5",
      rules: [{ type: "expression", priority: 2, formulae: ["A1>1"] } as never]
    });
    const back = await Workbook.read(await Workbook.toBuffer(workbook, { format: "xlsb" }));
    const blocks = ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!);
    expect(
      blocks.map(block => [
        keptAttributesOf(block, "conditionalFormatting")?.pivot,
        block.rules.length
      ])
    ).toEqual([
      ["1", 1],
      [undefined, 1]
    ]);
  });

  it("refuses a 3D reference error in a classic record, and writes it in an x14 one", () => {
    const context = {
      sheetNames: ["S", "Other"],
      externSheets: [
        { first: 0, last: 0 },
        { first: 1, last: 1 }
      ]
    };
    const origin = { row: 0, column: 0 };
    expect(encodeCfFormula("Other!#REF!>0", context, origin, false)).toMatchObject({
      reason: expect.stringContaining("Other!#REF!")
    });
    expect(encodeCfFormula("Other!#REF!>0", context, origin, true)).toHaveProperty("rgce");
  });

  it("asks for a border with a border colour, and a negative border of its own with its colour", async () => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A3",
      rules: [
        {
          type: "dataBar",
          priority: 1,
          cfvo: [{ type: "min" }, { type: "max" }],
          color: { argb: "FF638EC6" },
          borderColor: { argb: "FF0000FF" },
          negativeBorderColor: { argb: "FF00FF00" }
        } as never
      ]
    });
    for (const format of ["xlsx", "xlsb"] as const) {
      const back = await Workbook.read(await Workbook.toBuffer(workbook, { format }));
      expect(
        ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!)[0]!.rules[0],
        format
      ).toMatchObject({
        border: true,
        borderColor: { argb: "FF0000FF" },
        negativeBarBorderColorSameAsPositive: false,
        negativeBorderColor: { argb: "FF00FF00" }
      });
    }
  });
});
