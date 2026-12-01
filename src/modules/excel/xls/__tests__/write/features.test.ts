/**
 * The records behind the features added after the first `.xls` writer: the version stamp and recalculation id,
 * hyperlinks, notes and their drawing, autofilters, legacy protection passwords and RC4 CryptoAPI encryption.
 */
import { Cell, ConditionalFormatting, Hyperlink, Workbook, Worksheet } from "@excel";
import { ExcelError } from "@excel/errors";
import {
  substream,
  u16,
  u32,
  workbookRecords,
  type WrittenRecord
} from "@excel/xls/__tests__/write/records";
import { BiffId } from "@excel/xls/biff/record-ids";
import { RECALC_ENGINE_ID } from "@excel/xls/biff/writer";
import { encryptWorkbookStream } from "@excel/xls/write/crypto";
import { writeXlsPackage } from "@excel/xls/write/package";
import { describe, expect, it } from "vitest";

async function write(
  workbook: Workbook.Handle,
  password?: string
): Promise<{
  readonly bytes: Uint8Array;
  records: WrittenRecord[];
  unsupported: readonly string[];
}> {
  const written = await writeXlsPackage(
    Workbook.getModel(workbook),
    password === undefined ? {} : { password }
  );
  return { ...written, records: workbookRecords(written.bytes) };
}

function ids(records: readonly WrittenRecord[]): number[] {
  return records.map(record => record.id);
}

describe("xls writer: version stamp", () => {
  it("stamps every BOF as Excel 2016 does and names Excel 2007's calc engine in RecalcId", async () => {
    const workbook = Workbook.create();
    Workbook.addWorksheet(workbook, "S");
    const { records } = await write(workbook);
    for (const bof of records.filter(record => record.id === BiffId.Bof)) {
      expect(u16(bof.data, 4)).toBe(0x4f5a);
      expect(u16(bof.data, 6)).toBe(0x07cd);
      expect(u32(bof.data, 8)).toBe(0x000200c1);
      expect(u32(bof.data, 12)).toBe(0x00000806);
    }
    const recalc = records.find(record => record.id === BiffId.RecalcId)!;
    expect(u16(recalc.data, 0)).toBe(BiffId.RecalcId);
    expect(u32(recalc.data, 4)).toBe(RECALC_ENGINE_ID);
    expect(RECALC_ENGINE_ID).toBe(124_519);
  });
});

describe("xls writer: hyperlinks", () => {
  it("writes an HLink per linked cell and an HLinkTooltip after one with a tip", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "B3", { text: "site", hyperlink: "https://example.com/", tooltip: "tip" });
    Cell.setValue(sheet, "A1", { text: "in", hyperlink: "#S!C3" });
    const { records, unsupported } = await write(workbook);
    expect(unsupported).toEqual([]);
    const sheetRecords = substream(records, 1);
    const links = sheetRecords.filter(record => record.id === BiffId.HLink);
    expect(links.map(link => [u16(link.data, 0), u16(link.data, 4)])).toEqual([
      [0, 0],
      [2, 1]
    ]);
    const order = ids(sheetRecords);
    expect(order[order.indexOf(BiffId.HLink, order.indexOf(BiffId.HLink) + 1) + 1]).toBe(
      BiffId.HLinkTooltip
    );
    // The in-document link has a location and no moniker; the URL has both moniker and absolute flags.
    expect(u32(links[0]!.data, 28) & 0x0b).toBe(0x08);
    expect(u32(links[1]!.data, 28) & 0x03).toBe(0x03);
  });

  it("writes a place inside an external target as the location beside the moniker, and a URL's #fragment in it", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "A1", "text");
    Hyperlink.add(sheet, "A1", { target: "other.xls", location: "Sheet1!B2" });
    Cell.setValue(sheet, "B1", { text: "site", hyperlink: "https://e.com/x#frag" });
    const { records } = await write(workbook);
    const records1 = substream(records, 1).filter(record => record.id === BiffId.HLink);
    // By first column: A1, then B1.
    const links = [0, 1].map(col => records1.find(record => u16(record.data, 4) === col));
    const utf16 = (text: string) =>
      new Uint8Array([...text].flatMap(char => [char.charCodeAt(0), 0]));
    const contains = (data: Uint8Array, needle: Uint8Array) =>
      data.some((_, at) => needle.every((byte, k) => data[at + k] === byte));
    // A1: a file moniker naming only the file, then the location string.
    expect(u32(links[0]!.data, 28) & 0x09).toBe(0x09);
    expect(contains(links[0]!.data, utf16("Sheet1!B2\0"))).toBe(true);
    expect(contains(links[0]!.data, new TextEncoder().encode("other.xls\0"))).toBe(true);
    // B1: the whole URL in its moniker, and no location.
    expect(u32(links[1]!.data, 28) & 0x08).toBe(0);
    expect(contains(links[1]!.data, utf16("https://e.com/x#frag\0"))).toBe(true);
  });
});

describe("xls writer: notes", () => {
  it("writes the drawing group, one shape + Obj + TxO per note, then the Note records", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setNote(sheet, "B2", "first");
    Cell.setNote(sheet, "C4", "second");
    const { records, unsupported } = await write(workbook);
    expect(unsupported).toEqual([]);
    expect(ids(substream(records, 0))).toContain(BiffId.MsoDrawingGroup);
    const order = ids(substream(records, 1)).filter(id =>
      [BiffId.MsoDrawing, BiffId.Obj, BiffId.TxO, BiffId.Continue, BiffId.Note].includes(
        id as never
      )
    );
    expect(order).toEqual([
      BiffId.MsoDrawing,
      BiffId.Obj,
      BiffId.MsoDrawing,
      BiffId.TxO,
      BiffId.Continue,
      BiffId.Continue,
      BiffId.MsoDrawing,
      BiffId.Obj,
      BiffId.MsoDrawing,
      BiffId.TxO,
      BiffId.Continue,
      BiffId.Continue,
      BiffId.Note,
      BiffId.Note
    ]);
    const notes = substream(records, 1).filter(record => record.id === BiffId.Note);
    expect(notes.map(note => [u16(note.data, 0), u16(note.data, 2), u16(note.data, 6)])).toEqual([
      [1, 1, 1],
      [3, 2, 2]
    ]);
  });

  it("declares container lengths that add up across the split MsoDrawing records", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setNote(sheet, "A1", "a");
    Cell.setNote(sheet, "A2", "b");
    const { records } = await write(workbook);
    const escher = substream(records, 1)
      .filter(record => record.id === BiffId.MsoDrawing)
      .reduce((total, record) => total + record.data.length, 0);
    const first = substream(records, 1).find(record => record.id === BiffId.MsoDrawing)!;
    expect(u16(first.data, 2)).toBe(0xf002);
    expect(u32(first.data, 4) + 8).toBe(escher);
  });
});

describe("xls writer: autofilter", () => {
  it("writes AutoFilterInfo, a drop-down per column and the hidden _FilterDatabase name", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "A1", "h1");
    Worksheet.setAutoFilter(sheet, "A1:C5");
    const { records, unsupported } = await write(workbook);
    expect(unsupported).toEqual([]);
    const info = substream(records, 1).find(record => record.id === BiffId.AutoFilterInfo)!;
    expect(u16(info.data, 0)).toBe(3);
    expect(substream(records, 1).filter(record => record.id === BiffId.Obj)).toHaveLength(3);
    const name = substream(records, 0).find(record => record.id === BiffId.Lbl)!;
    expect(u16(name.data, 0) & 0x21).toBe(0x21); // hidden, built-in
    expect(name.data[15]).toBe(0x0d);
    expect(u16(name.data, 8)).toBe(1);
  });
});

describe("xls writer: protection passwords", () => {
  it("writes a legacy workbook password verifier into Password", async () => {
    const workbook = Workbook.create();
    Workbook.addWorksheet(workbook, "S");
    const model = Workbook.getModel(workbook);
    model.protection = { lockStructure: true, workbookPassword: "CC1A" } as never;
    const written = await writeXlsPackage(model);
    expect(written.unsupported).toEqual([]);
    const password = substream(workbookRecords(written.bytes), 0).find(
      record => record.id === BiffId.Password
    )!;
    expect(u16(password.data, 0)).toBe(0xcc1a);
  });
});

describe("xls writer: encryption", () => {
  it("leaves BOF, FilePass and BoundSheet8.lbPlyPos clear and reads back with the password", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    for (let row = 1; row <= 300; row++) {
      Cell.setValue(sheet, `A${row}`, `text ${row}`);
    }
    const plain = await write(workbook);
    const encrypted = await write(workbook, "secret");
    const records = encrypted.records;
    expect(records[1]!.id).toBe(BiffId.FilePass);
    expect(u16(records[1]!.data, 0)).toBe(1);
    expect([u16(records[1]!.data, 2), u16(records[1]!.data, 4)]).toEqual([2, 2]);
    const sheets = records.filter(record => record.id === BiffId.BoundSheet8);
    const plainSheets = plain.records.filter(record => record.id === BiffId.BoundSheet8);
    expect(u32(sheets[0]!.data, 0)).toBe(
      u32(plainSheets[0]!.data, 0) + 4 + records[1]!.data.length
    );
    const back = await Workbook.read(encrypted.bytes, { format: "xls", password: "secret" });
    expect(Cell.getValue(Workbook.getWorksheet(back, "S")!, "A300")).toBe("text 300");
    await expect(
      Workbook.read(encrypted.bytes, { format: "xls", password: "wrong" })
    ).rejects.toThrow();
  });

  it("refuses a stream with no FilePass reserved", () => {
    expect(() => encryptWorkbookStream(new Uint8Array(24), "pw")).toThrow(ExcelError);
  });
});

describe("xls writer: conditional formatting", () => {
  it("writes CondFmt with its cellIs and expression rules, and reports a data bar", async () => {
    const workbook = Workbook.create();
    Workbook.addWorksheet(workbook, "S");
    const model = Workbook.getModel(workbook);
    (model.worksheets[0] as unknown as Record<string, unknown>).conditionalFormattings = [
      {
        ref: "A1:A10",
        rules: [
          {
            type: "cellIs",
            operator: "between",
            formulae: ["2", "3"],
            priority: 1,
            style: { font: { bold: true } }
          },
          { type: "expression", formulae: ["MOD(A1,2)=0"], priority: 2, style: {} },
          { type: "top10", rank: 3, priority: 3 }
        ]
      }
    ];
    const written = await writeXlsPackage(model);
    expect(written.unsupported).toEqual([
      'S: A1:A10: conditional formatting rule "top10" (an Excel 2007 rule this writer cannot express in an .xls)'
    ]);
    const records = substream(workbookRecords(written.bytes), 1);
    const condFmt = records.find(record => record.id === BiffId.CondFmt)!;
    expect(u16(condFmt.data, 0)).toBe(2);
    const rules = records.filter(record => record.id === BiffId.CF);
    expect(rules.map(rule => [rule.data[0], rule.data[1]])).toEqual([
      [1, 1],
      [2, 0]
    ]);
    // The bold font block is present (ibitAtrFnt), and the expression's relative A1 is a PtgRefN.
    expect(u32(rules[0]!.data, 6) & (1 << 26)).not.toBe(0);
    const rgce = rules[1]!.data.subarray(rules[1]!.data.length - u16(rules[1]!.data, 2));
    expect(rgce[0]! & 0x1f).toBe(0x0c);
  });
});

describe("xls writer: Excel 2007 conditional formatting", () => {
  // `CF12` payloads from the .xls Excel for Mac saved from an XLSX holding these rules. The bytes Excel leaves
  // uninitialised — the `CFGradient`/`CFDatabar`/`CFMultistate` `unused` word and each icon threshold's `unused`
  // dword — are zeros here, as this writer writes them.
  const EXCEL_CF12: Record<string, string> = {
    colorScale:
      "7a08000000000000000000000300000000000000000000000000010100020010000000000000000000000000000000000000000202030200000000000000000000030000000000000000f03f000000000000000002000000f8696bff0000000000000000000000000000f03f0200000063be7bff0000000000000000",
    dataBar:
      "7a080000000000000000000004000000000000000000000000000102000300100000000000000000000000000000000000000000006402000000638ec6ff0000000000000000020000030000",
    iconSet:
      "7a080000000000000000000006000000000000000000000000000103000400100000000000000000000000000000000000000003030004000000000000000000000100000000040000000000000080404001000000000400000000000000c050400100000000"
  };

  it("writes colour scales, data bars and icon sets as Excel writes them, and reads them back", async () => {
    const workbook = Workbook.create();
    Workbook.addWorksheet(workbook, "S");
    const model = Workbook.getModel(workbook);
    const rules = [
      {
        type: "colorScale",
        priority: 1,
        cfvo: [{ type: "min" }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
      },
      {
        type: "dataBar",
        priority: 2,
        minLength: 0,
        maxLength: 100,
        cfvo: [{ type: "min" }, { type: "max" }],
        color: { argb: "FF638EC6" }
      },
      {
        type: "iconSet",
        priority: 3,
        iconSet: "3TrafficLights1",
        cfvo: [
          { type: "percent", value: 0 },
          { type: "percent", value: 33 },
          { type: "percent", value: 67 }
        ]
      }
    ];
    (model.worksheets[0] as unknown as Record<string, unknown>).conditionalFormattings = rules.map(
      (rule, index) => ({ ref: `${"ABC"[index]}1:${"ABC"[index]}10`, rules: [rule] })
    );
    const written = await writeXlsPackage(model);
    expect(written.unsupported).toEqual([]);
    const records = substream(workbookRecords(written.bytes), 1);
    const hex = (bytes: Uint8Array): string =>
      [...bytes].map(byte => byte.toString(16).padStart(2, "0")).join("");
    expect(
      records.filter(record => record.id === BiffId.CF12).map(record => hex(record.data))
    ).toEqual([EXCEL_CF12.colorScale, EXCEL_CF12.dataBar, EXCEL_CF12.iconSet]);
    // Each in its own `CondFmt12`, numbered 1…3 with fToughRecalc, as Excel numbers them.
    expect(
      records.filter(record => record.id === BiffId.CondFmt12).map(record => u16(record.data, 14))
    ).toEqual([3, 5, 7]);

    const back = Workbook.getModel(await Workbook.read(written.bytes));
    const read = (
      back.worksheets[0] as unknown as { conditionalFormattings: { rules: unknown[] }[] }
    ).conditionalFormattings;
    expect(read.map(formatting => formatting.rules[0])).toEqual(rules);
  });

  it("writes a threshold formula, a theme colour and the icon-set flags", async () => {
    const workbook = Workbook.create();
    Workbook.addWorksheet(workbook, "S");
    const model = Workbook.getModel(workbook);
    const rules = [
      {
        type: "colorScale",
        priority: 1,
        cfvo: [
          { type: "num", value: 2 },
          { type: "percentile", value: 50 },
          { type: "formula", value: "$H$1*2" }
        ],
        color: [{ argb: "FF112233" }, { theme: 4, tint: 0.4 }, { argb: "FF445566" }]
      },
      {
        type: "iconSet",
        priority: 2,
        iconSet: "5Arrows",
        reverse: true,
        showValue: false,
        cfvo: [
          { type: "num", value: 0 },
          { type: "num", value: 2 },
          { type: "percentile", value: 50 },
          { type: "formula", value: "$H$2" },
          { type: "num", value: 9 }
        ]
      },
      {
        type: "dataBar",
        priority: 3,
        minLength: 5,
        maxLength: 80,
        showValue: false,
        cfvo: [{ type: "num", value: 3 }, { type: "max" }],
        color: { theme: 5 }
      }
    ];
    (model.worksheets[0] as unknown as Record<string, unknown>).conditionalFormattings = [
      { ref: "A1:A10", rules }
    ];
    const written = await writeXlsPackage(model);
    expect(written.unsupported).toEqual([]);
    const back = Workbook.getModel(await Workbook.read(written.bytes));
    const read = (
      back.worksheets[0] as unknown as { conditionalFormattings: { rules: unknown[] }[] }
    ).conditionalFormattings;
    expect(read).toHaveLength(1);
    expect(read[0]!.rules).toEqual(rules);
  });
});

describe("xls writer: a name a formula uses that nothing defines", () => {
  it("is written as Excel writes it, an empty Lbl, and reads back as the same formula", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "A1", { formula: "Other*2", result: { error: "#NAME?" } });
    Cell.setValue(sheet, "A2", { formula: "COS(NA)", result: { error: "#NAME?" } });
    const written = await writeXlsPackage(Workbook.getModel(workbook));
    expect(written.unsupported).toEqual([]);
    // As Excel for Mac saves the same formulas: `Lbl` with no flags and `cce` 0, named `Other` and `NA`.
    const names = workbookRecords(written.bytes).filter(record => record.id === BiffId.Lbl);
    const empty = names
      .filter(record => u16(record.data, 4) === 0)
      .map(record => new TextDecoder().decode(record.data.subarray(15, 15 + record.data[3]!)));
    expect(empty).toEqual(["Other", "NA"]);
    const back = Workbook.getWorksheet(await Workbook.read(written.bytes), "S")!;
    expect(Cell.getValue(back, "A1")).toMatchObject({ formula: "Other*2" });
    expect(Cell.getValue(back, "A2")).toMatchObject({ formula: "COS(NA)" });
  });
});

describe("CFEx", () => {
  // Excel 16 for Mac saves a formula rule without a format as `fHasDXF` 0 and no `DXFN12`; this is its record.
  it("writes no DXFN12 for a rule whose format has nothing in it, as Excel does", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(sheet, {
      ref: "D1:D5",
      rules: [{ type: "expression", priority: 4, formulae: ["A1>20"] }]
    } as never);
    const { records, bytes } = await write(workbook);
    const cfEx = records.filter(record => record.id === BiffId.CFEx);
    expect(cfEx.map(record => [record.data.length, record.data[25]])).toEqual([[43, 0]]);
    const back = Workbook.getWorksheet(await Workbook.read(bytes), "S")!;
    expect(ConditionalFormatting.list(back)[0]!.rules[0]).toMatchObject({ priority: 1 });
  });

  it("leaves a data bar's default lengths out when reading, as the XLSB reader does", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    ConditionalFormatting.add(sheet, {
      ref: "A1:A5",
      rules: [{ type: "dataBar", priority: 1, cfvo: [{ type: "min" }, { type: "max" }] }]
    } as never);
    const { bytes } = await write(workbook);
    const back = Workbook.getWorksheet(await Workbook.read(bytes), "S")!;
    const rule = ConditionalFormatting.list(back)[0]!.rules[0] as unknown as Record<
      string,
      unknown
    >;
    expect([rule.minLength, rule.maxLength]).toEqual([undefined, undefined]);
  });
});
