/**
 * `BrtDVal14` (MS-XLSB 2.4.357): where Excel keeps a validation whose formula refers to another sheet, which
 * `BrtDVal`'s `DVParsedFormula` cannot hold (issue #296). Only `BrtDVal` was read, so such a rule was dropped with
 * nothing in the read report.
 *
 * No corpus workbook carries one, so the payloads here are built field by field from the specification: an
 * `FRTHeader` with its `FRTSqrefs` and `FRTFormulas`, then `BrtDVal`'s flag word and `DValStrings`.
 */
import { extractAll } from "@archive/unzip/extract";
import { packZipSync } from "@archive/zip-one-shot";
import { Cell, DataValidation, Sparkline, Workbook } from "@excel";
import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import { namesAnotherSheet } from "@excel/utils/sheet-references";
import {
  encodeBiffRecord,
  encodeNullableWideString,
  encodeRange,
  iterateBiffRecords,
  tryDecodeRange,
  XlsbReader
} from "@excel/xlsb/binary";
import { encodeValidation14, readValidation14 } from "@excel/xlsb/data-validation";
import { encodeFormula, type PtgContext } from "@excel/xlsb/formula/ptg";
import { readFrtHeader } from "@excel/xlsb/frt-header";
import { requireRecordSpec } from "@excel/xlsb/spec/records";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

const SHEETS: PtgContext = { sheetNames: ["Form", "Lists"] };

/** A `BrtDVal14` payload: `ranges`, `formulas` (encoded against `context`), the flag word and four strings. */
function dval14(
  ranges: readonly string[],
  formulas: readonly string[],
  flags: number,
  context: PtgContext = SHEETS,
  strings: readonly (string | undefined)[] = [undefined, undefined, undefined, undefined]
): Uint8Array {
  const encoded = formulas.map(text => encodeFormula(text, { ...context, role: "list" }, "test"));
  const parts: Uint8Array[] = [
    // FRTHeader: fSqref, and fFormula when there is a formula.
    new BinaryWriter().writeUint32((1 << 1) | (encoded.length > 0 ? 1 << 2 : 0)).toUint8Array(),
    // FRTSqrefs: one FRTSqref (fDoAdjust set), its UncheckedSqRfX.
    new BinaryWriter()
      .writeUint32(1)
      .writeUint32(1 << 1)
      .writeInt32(ranges.length)
      .toUint8Array(),
    ...ranges.map(range => encodeRange(tryDecodeRange(range)!))
  ];
  if (encoded.length > 0) {
    parts.push(new BinaryWriter().writeUint32(encoded.length).toUint8Array());
    for (const { rgce, extra } of encoded) {
      // FRTFormula: its flag word (reserved2 MUST be 1), then FRTParsedFormula — cce, cb, rgce, rgcb.
      parts.push(
        new BinaryWriter()
          .writeUint32(1 << 1)
          .writeUint32(rgce.length)
          .writeUint32(extra.length)
          .toUint8Array(),
        rgce,
        extra
      );
    }
  }
  parts.push(new BinaryWriter().writeUint32(flags >>> 0).toUint8Array());
  parts.push(...strings.map(value => encodeNullableWideString(value)));
  return concatUint8Arrays(parts);
}

/** valType `list`, fAllowBlank, fShowErrorMsg, fDVMinFmla. */
const LIST_FLAGS = 3 | (1 << 8) | (1 << 19) | (1 << 24);

describe("BrtDVal14", () => {
  it("reads a list on another sheet, with its ranges and flags", () => {
    const read = readValidation14(dval14(["A2:A4"], ["Lists!$A$1:$A$2"], LIST_FLAGS), "s", SHEETS);
    expect(read).toEqual({
      ranges: ["A2:A4"],
      rule: {
        type: "list",
        formulae: ["Lists!$A$1:$A$2"],
        allowBlank: true,
        showErrorMessage: true
      }
    });
  });

  it("reads both bounds of a comparison, the operator and the strings in their order", () => {
    // valType `whole`, typOperator `notBetween` (1), fDVMinFmla and fDVMaxFmla.
    const flags = 1 | (1 << 20) | (1 << 24) | (1 << 25);
    const read = readValidation14(
      dval14(["B2", "D4:D5"], ["Lists!$B$1", "Lists!$B$2"], flags, SHEETS, [
        "Error title",
        "Error",
        "Prompt title",
        "Prompt"
      ]),
      "s",
      SHEETS
    );
    expect(read).toEqual({
      ranges: ["B2", "D4:D5"],
      rule: {
        type: "whole",
        operator: "notBetween",
        formulae: ["Lists!$B$1", "Lists!$B$2"],
        errorTitle: "Error title",
        error: "Error",
        promptTitle: "Prompt title",
        prompt: "Prompt"
      }
    });
  });

  it("refuses a record with no range rather than inventing one", () => {
    expect(readValidation14(dval14([], ["Lists!$A$1:$A$2"], LIST_FLAGS), "s", SHEETS)).toBe(
      undefined
    );
  });

  it("survives a truncated payload without costing the sheet", () => {
    const payload = dval14(["A2:A4"], ["Lists!$A$1:$A$2"], LIST_FLAGS);
    expect(readValidation14(payload.subarray(0, payload.length - 9), "s", SHEETS)).toBe(undefined);
  });

  it("reaches the workbook from a sheet part, as Excel lays the records out", async () => {
    const workbook = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(workbook, "Form"), "A1", "Hazmat");
    const lists = Workbook.addWorksheet(workbook, "Lists");
    Cell.setValue(lists, "A1", "Yes");
    Cell.setValue(lists, "A2", "No");
    const files = await extractAll(await Workbook.toBuffer(workbook, { format: "xlsb" }));
    const entries = new Map([...files].map(([path, file]) => [path, file.data]));
    const sheet = entries.get("xl/worksheets/sheet1.bin")!;

    // Excel's own layout: a future-record block before `BrtEndSheet`.
    const id = (name: string) => requireRecordSpec(name).id;
    const block = concatUint8Arrays([
      encodeBiffRecord(id("BrtFRTBegin"), new BinaryWriter().writeUint32(0).toUint8Array()),
      encodeBiffRecord(
        id("BrtBeginDVals14"),
        concatUint8Arrays([new Uint8Array(4), new Uint8Array(18)])
      ),
      encodeBiffRecord(id("BrtDVal14"), dval14(["A2:A4"], ["Lists!$A$1:$A$2"], LIST_FLAGS)),
      encodeBiffRecord(id("BrtEndDVals14")),
      encodeBiffRecord(id("BrtFRTEnd"))
    ]);
    const records = [...iterateBiffRecords(sheet, "sheet1")];
    const end = records.find(entry => entry.id === id("BrtEndSheet"))!;
    entries.set(
      "xl/worksheets/sheet1.bin",
      concatUint8Arrays([sheet.subarray(0, end.offset), block, sheet.subarray(end.offset)])
    );

    const { workbook: read, lost } = await Workbook.readWithDiagnostics(packZipSync(entries));
    expect(lost).toEqual([]);
    const form = Workbook.getWorksheet(read, "Form")!;
    expect(DataValidation.find(form, "A3")).toEqual({
      type: "list",
      formulae: ["Lists!$A$1:$A$2"],
      allowBlank: true,
      showErrorMessage: true
    });
  });
});

/** The record names of a written sheet part, in order. */
async function sheetRecords(bytes: Uint8Array, path = "xl/worksheets/sheet1.bin") {
  const files = await extractAll(bytes);
  const part = files.get(path)!.data;
  const names = new Map<number, string>();
  for (const name of [
    "BrtBeginDVals",
    "BrtDVal",
    "BrtEndDVals",
    "BrtFRTBegin",
    "BrtFRTEnd",
    "BrtBeginDVals14",
    "BrtDVal14",
    "BrtEndDVals14",
    "BrtBeginSparklineGroups",
    "BrtEndSheet"
  ]) {
    names.set(requireRecordSpec(name).id, name);
  }
  return [...iterateBiffRecords(part, path)]
    .filter(entry => names.has(entry.id))
    .map(entry => ({ name: names.get(entry.id)!, payload: entry.payload }));
}

/** A workbook with `Form` and `Lists`, `build` adding the validations. */
function workbookWith(build: (form: ReturnType<typeof Workbook.addWorksheet>) => void) {
  const workbook = Workbook.create();
  const form = Workbook.addWorksheet(workbook, "Form");
  const lists = Workbook.addWorksheet(workbook, "Lists");
  Cell.setValue(lists, "A1", "Yes");
  Cell.setValue(lists, "A2", "No");
  build(form);
  return workbook;
}

describe("writing BrtDVal14", () => {
  it("lays the record out as the specification does, and reads it back", () => {
    const validation = {
      ranges: ["A2:A4"],
      rule: {
        type: "list",
        formulae: ["Lists!$A$1:$A$2"],
        allowBlank: true,
        showErrorMessage: true
      } as never
    };
    const written = encodeValidation14(validation, SHEETS, "test")!;
    // The same bytes the reader's fixture builds field by field from MS-XLSB 2.4.357 — so the writer agrees with the
    // specification, not merely with the reader.
    expect(written).toEqual(dval14(["A2:A4"], ["Lists!$A$1:$A$2"], LIST_FLAGS));
    expect(readValidation14(written, "s", SHEETS)).toEqual(validation);
  });

  it("flags both formulas of a two-bound comparison", () => {
    const written = encodeValidation14(
      {
        ranges: ["B2"],
        rule: {
          type: "whole",
          operator: "between",
          formulae: ["Lists!$B$1", "Lists!$B$2"]
        } as never
      },
      SHEETS,
      "test"
    )!;
    // The flag word sits between the header and the four strings, each absent one four bytes (`0xFFFFFFFF`).
    const flags = new DataView(written.buffer, written.byteOffset).getUint32(
      written.length - 4 * 4 - 4,
      true
    );
    expect(flags >>> 24).toBe(0b11);
    expect((flags >>> 20) & 0x0f).toBe(0); // between
  });

  it("writes a cross-sheet rule in DVALS14, among the future records, and a same-sheet one in DVALS", async () => {
    const workbook = workbookWith(form => {
      DataValidation.add(form, "A2:A4", {
        type: "list",
        allowBlank: true,
        showErrorMessage: true,
        formulae: ["Lists!$A$1:$A$2"]
      });
      DataValidation.add(form, "C2:C4", { type: "whole", operator: "greaterThan", formulae: [0] });
      Sparkline.add(form, {
        type: "line",
        sparklines: [{ cellRef: "E2", dataRef: "Form!C2:C4" }]
      } as never);
    });
    const bytes = await Workbook.toBuffer(workbook, { format: "xlsb" });
    await expectValidXlsb(bytes);
    expect((await sheetRecords(bytes)).map(entry => entry.name)).toEqual([
      "BrtBeginDVals",
      "BrtDVal",
      "BrtEndDVals",
      "BrtFRTBegin",
      "BrtBeginDVals14",
      "BrtDVal14",
      "BrtEndDVals14",
      "BrtFRTEnd",
      "BrtFRTBegin",
      "BrtBeginSparklineGroups",
      "BrtFRTEnd",
      "BrtEndSheet"
    ]);

    const form = Workbook.getWorksheet(await Workbook.read(bytes), "Form")!;
    expect(DataValidation.find(form, "A3")).toEqual({
      type: "list",
      formulae: ["Lists!$A$1:$A$2"],
      allowBlank: true,
      showErrorMessage: true
    });
    expect(DataValidation.find(form, "C3")).toEqual({
      type: "whole",
      operator: "greaterThan",
      formulae: [0]
    });
  });

  it("resolves the other sheet through the workbook's BrtExternSheet table", async () => {
    // A cell formula across sheets gives the workbook an `ixti` table, so the token's index is an entry of it rather
    // than the sheet's position.
    const workbook = workbookWith(form => {
      Cell.setValue(form, "Z1", { formula: "Lists!A2&Lists!A1", result: "NoYes" });
      DataValidation.add(form, "A2:A4", { type: "list", formulae: ["Lists!$A$1:$A$2"] });
    });
    const bytes = await Workbook.toBuffer(workbook, { format: "xlsb" });
    await expectValidXlsb(bytes);
    const form = Workbook.getWorksheet(await Workbook.read(bytes), "Form")!;
    expect(DataValidation.find(form, "A4")).toEqual({
      type: "list",
      formulae: ["Lists!$A$1:$A$2"]
    });
    expect(Cell.getValue(form, "Z1")).toMatchObject({ formula: "Lists!A2&Lists!A1" });
  });

  it("keeps a same-sheet relative reference beside the cross-sheet one, relative to the rule's corner", async () => {
    const workbook = workbookWith(form => {
      DataValidation.add(form, "B2:B4", { type: "custom", formulae: ["B2<Lists!$C$1"] });
    });
    const bytes = await Workbook.toBuffer(workbook, { format: "xlsb" });
    await expectValidXlsb(bytes);
    // `B2` is an offset from the corner — a `PtgRefN`, base 0x0C — and not the position `PtgRef` would hold.
    const record = (await sheetRecords(bytes)).find(entry => entry.name === "BrtDVal14")!;
    const { formulas } = readFrtHeader(new XlsbReader(record.payload, 0, "sheet1"), "BrtDVal14");
    expect(formulas[0]!.rgce[0]! & 0x1f).toBe(0x0c);
    const form = Workbook.getWorksheet(await Workbook.read(bytes), "Form")!;
    // Stated from the range's top-left, as every validation of a range is.
    expect(DataValidation.find(form, "B3")).toEqual({
      type: "custom",
      formulae: ["B2<Lists!$C$1"]
    });
  });

  it("writes a relative reference to another sheet as offsets from the range's corner, as Excel does", async () => {
    const workbook = workbookWith(form => {
      DataValidation.add(form, "A2:A4", { type: "list", formulae: ["Lists!A1:A2"] });
    });
    const written = await Workbook.toBuffer(workbook, { format: "xlsb" });
    // Read back, the offsets from A2 name `Lists!A1:A2` again — see `relative-3d-references.node.test.ts`.
    expect(
      DataValidation.find(Workbook.getWorksheet(await Workbook.read(written), "Form")!, "A3")
    ).toMatchObject({ type: "list", formulae: ["Lists!A1:A2"] });
  });
});

describe("a validation naming another workbook", () => {
  it("takes the record that can hold a 3D token, as a rule naming another sheet does", () => {
    // `[1]Book!A1` is an error node with an external reference; the detector missed it, so the validation went to
    // `BrtDVal`, which refused it, and was lost.
    expect(namesAnotherSheet("[1]Sheet1!$A$1:$A$5")).toBe(true);
    expect(namesAnotherSheet("[1]Sheet1!#REF!")).toBe(true);
    expect(namesAnotherSheet("$A$1:$A$5")).toBe(false);
  });
});
