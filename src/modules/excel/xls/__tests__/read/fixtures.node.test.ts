import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { writeCfb } from "@archive/cfb/cfb";
import { readXlsInto } from "@excel/core/workbook-format";
import { getWorkbookModel } from "@excel/core/workbook-model";
import { ExcelDecryptionError, ExcelEncryptedError, ExcelLimitExceededError } from "@excel/errors";
import {
  Cell,
  Column,
  DataValidation,
  DefinedNames,
  Hyperlink,
  Range,
  Row,
  Workbook,
  Worksheet
} from "@excel/index";
import { buildFeaturesWorkbook } from "@excel/xls/__tests__/read/features-source";
import { isXlsWorkbook } from "@excel/xls/detect";
import { decryptWorkbookStream } from "@excel/xls/read/crypto";
import { parseXlsWorkbook } from "@excel/xls/read/workbook";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

async function readXls(name: string, options: Parameters<typeof readXlsInto>[3] = {}) {
  return readXlsInto(Workbook.create(), data(name), name, options);
}

/** Cells LibreOffice changes on the way to `.xls`, so they cannot match the source. */
const LIBREOFFICE_CHANGES = new Set([
  // A boolean and an error constant become formulas (`=TRUE`, `=#N/A`): Calc has no such cell types.
  "D1",
  "E1",
  // Calc writes no cached text result for a formula, only 0.
  "D2",
  "F2",
  "B3",
  "C3",
  "G3",
  // A rich run is split where Calc substituted a font for the CJK characters.
  "A2",
  // A 3D reference to one cell becomes a 3D area.
  "H3",
  // A hyperlink cell, compared separately.
  "A17"
]);

describe("reading a legacy .xls", () => {
  it("recognises the container", () => {
    expect(isXlsWorkbook(data("features-libreoffice.xls"))).toBe(true);
    expect(isXlsWorkbook(data("enc-rc4.xls"))).toBe(true);
    expect(isXlsWorkbook(Uint8Array.of(0x50, 0x4b, 3, 4))).toBe(false);
  });

  it("tells an encrypted OOXML package from a workbook by its directory, not its bytes", () => {
    const utf16 = (text: string) => Uint8Array.from([...text].flatMap(ch => [ch.charCodeAt(0), 0]));
    // A workbook whose cell text spells the two stream names is still a workbook.
    const text = new Uint8Array([...utf16("EncryptionInfo"), ...utf16("EncryptedPackage")]);
    expect(isXlsWorkbook(writeCfb([{ name: "Workbook", data: text }]))).toBe(true);
    const encrypted = writeCfb([
      { name: "EncryptionInfo", data: new Uint8Array(8) },
      { name: "EncryptedPackage", data: new Uint8Array(8) }
    ]);
    expect(isXlsWorkbook(encrypted)).toBe(false);
    // A stream named Workbook inside a storage is an embedded object, not this file's workbook.
    expect(isXlsWorkbook(writeCfb([{ name: "Workbook", path: ["Embedded"], data: text }]))).toBe(
      false
    );
  });

  it("reads values and formulas as the source workbook holds them", async () => {
    const source = buildFeaturesWorkbook();
    const read = await readXls("features-libreoffice.xls");
    for (const name of ["Data", "Other", "Hidden Sheet", "VeryHidden"]) {
      const expected = Workbook.getWorksheet(source, name)!;
      const actual = Workbook.getWorksheet(read, name)!;
      expect(actual).toBeDefined();
      Row.each(expected, (rowNumber: number) => {
        for (let col = 1; col <= 8; col++) {
          const address = `${String.fromCharCode(64 + col)}${rowNumber}`;
          if (name === "Data" && LIBREOFFICE_CHANGES.has(address)) {
            continue;
          }
          const want = Cell.getValue(expected, address);
          const got = Cell.getValue(actual, address);
          if (got !== null && typeof got === "object" && "sharedFormula" in got) {
            // A follower of a shared formula, which Calc made of the source's repeated ones; checked below.
            continue;
          }
          if (want !== null && typeof want === "object" && "formula" in want) {
            expect(got, address).toMatchObject({ formula: (want as { formula: string }).formula });
          } else if (want !== null && typeof want === "object" && "sharedFormula" in want) {
            continue;
          } else {
            expect(got, `${name}!${address}`).toEqual(want);
          }
        }
      });
    }
    const data1 = Workbook.getWorksheet(read, "Data")!;
    expect(Cell.getValue(data1, "B5")).toMatchObject({
      formula: "A5*10",
      shareType: "shared",
      ref: "B5:B10"
    });
    expect(Cell.getValue(data1, "B7")).toMatchObject({ sharedFormula: "B5", result: 70 });
    expect(Cell.getValue(data1, "A2")).toMatchObject({
      richText: expect.arrayContaining([expect.objectContaining({ text: "text" })])
    });
    expect(Cell.getValue(data1, "H2")).toMatchObject({
      formula: "1/0",
      result: { error: "#DIV/0!" }
    });
    expect(Cell.getValue(data1, "D3")).toMatchObject({ formula: "SUM({1,2;3,4})", result: 10 });
    expect(Cell.getValue(data1, "A17")).toMatchObject({ hyperlink: "https://example.com/" });
    // Calc gives the note's text a run in its own font, which the note keeps.
    expect(Cell.getNote(data1, "B17")).toMatchObject({ texts: [{ text: "A note" }] });
  });

  it("reads styles, number formats and colours", async () => {
    const ws = Workbook.getWorksheet(await readXls("features-libreoffice.xls"), "Data")!;
    expect(Cell.getFont(ws, "A12")).toMatchObject({
      name: "Arial",
      size: 14,
      bold: true,
      italic: true,
      underline: true,
      color: { argb: "FFFF0000" }
    });
    expect(Cell.getFill(ws, "A12")).toMatchObject({
      pattern: "solid",
      fgColor: { argb: "FFFFFF00" }
    });
    expect(Cell.getBorder(ws, "A12")).toMatchObject({
      top: { style: "thin", color: { argb: "FF0000FF" } },
      bottom: { style: "double" },
      left: { style: "medium" },
      right: { style: "dashed" }
    });
    expect(Cell.getAlignment(ws, "A12")).toMatchObject({
      horizontal: "center",
      vertical: "top",
      wrapText: true
    });
    expect(Cell.getAlignment(ws, "B12")).toMatchObject({ textRotation: 45, indent: 2 });
    expect(Cell.getAlignment(ws, "F12")).toMatchObject({ shrinkToFit: true });
    expect(Cell.getProtection(ws, "E12")).toMatchObject({ locked: false, hidden: true });
    expect(Cell.getNumFmt(ws, "C12")).toBe("0.00%");
    expect(Cell.getValue(ws, "G12")).toEqual(new Date(Date.UTC(2024, 5, 30, 13, 45)));
  });

  it("reads sheet layout, states, names and validations", async () => {
    const wb = await readXls("features-libreoffice.xls");
    const ws = Workbook.getWorksheet(wb, "Data")!;
    expect(Column.getWidth(ws, 1)).toBeCloseTo(20, 1);
    expect(Column.getWidth(ws, 3)).toBeCloseTo(5.5, 1);
    expect(Column.isHidden(ws, 4)).toBe(true);
    expect(Row.getHeight(ws, 2)).toBe(30);
    expect(Row.isHidden(ws, 4)).toBe(true);
    expect(Worksheet.getModel(ws).mergeCells).toEqual(["A14:C15"]);
    expect(ws.properties.tabColor).toEqual({ argb: "FFFF0000" });
    // As the XLSX reader gives it: the name's sheet is the one it applies to, so the prefix and the `$`s go.
    expect(ws.pageSetup.printArea).toBe("A1:H20");
    expect(ws.pageSetup.printTitlesRow).toBe("1:1");
    // Calc writes no "very hidden", only hidden.
    expect(Workbook.getWorksheet(wb, "Hidden Sheet")!.state).toBe("hidden");

    const names = DefinedNames.getModel(Workbook.getDefinedNames(wb));
    expect(names).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ name: "Choices", ranges: ["'Hidden Sheet'!$A$2:$A$4"] }),
        expect.objectContaining({ name: "LocalName", localSheetId: 1 })
      ])
    );

    expect(DataValidation.find(ws, "A20")).toMatchObject({
      type: "list",
      formulae: ["Choices"],
      allowBlank: true,
      showErrorMessage: true,
      errorTitle: "Bad",
      error: "Pick one"
    });
    expect(DataValidation.find(ws, "B21")).toMatchObject({
      type: "list",
      formulae: ['"Yes,No,Maybe"']
    });
    expect(DataValidation.find(ws, "C20")).toMatchObject({
      type: "whole",
      operator: "between",
      formulae: [1, 10],
      prompt: "1 to 10"
    });
    expect(DataValidation.find(ws, "D20")).toMatchObject({
      operator: "greaterThan",
      formulae: [0.5],
      errorStyle: "warning"
    });
    expect(DataValidation.find(ws, "F20")).toMatchObject({
      type: "custom",
      formulae: ["ISNUMBER(F20)"]
    });
  });

  it("reads a shared-string table whose strings cross Continue records", async () => {
    const ws = Workbook.getWorksheet(await readXls("strings-libreoffice.xls"), "Strings")!;
    for (let i = 0; i < 400; i++) {
      const text =
        i % 200 === 0
          ? `long-${i}-` + "abcdefghij".repeat(900)
          : i % 7 === 0
            ? `中文字符串 ${i} ` + "测试".repeat(i % 40)
            : `string number ${i} ${"x".repeat(i % 30)}`;
      // Calc splits a CJK string into runs where it substitutes a font, so the text is compared flattened.
      const value = Cell.getValue(ws, `A${i + 1}`);
      const flat =
        typeof value === "object" && value !== null && "richText" in value
          ? (value as { richText: { text: string }[] }).richText.map(run => run.text).join("")
          : value;
      expect(flat, `A${i + 1}`).toBe(text);
      expect(Cell.getValue(ws, `B${i + 1}`)).toBe(i * 1.5);
    }
    const mixed = Cell.getValue(ws, "D1") as { richText: { text: string }[] };
    expect(mixed.richText.map(run => run.text).join("")).toBe(
      "mixed ASCII then 中文 straddling " + "é".repeat(5000) + "中".repeat(5000)
    );
    expect(Cell.getValue(ws, "E1")).toMatchObject({
      richText: [
        { text: "Bold ", font: { bold: true } },
        { text: "Italic ", font: { italic: true } },
        { text: "plain" }
      ]
    });
  });

  it("decrypts RC4 and RC4 CryptoAPI, and the default password", async () => {
    for (const name of ["enc-rc4.xls", "enc-cryptoapi.xls"]) {
      const ws = Workbook.getWorksheet(await readXls(name, { password: "secret" }), "Data")!;
      expect(Cell.getValue(ws, "A1")).toBe("Text");
      await expect(readXls(name)).rejects.toBeInstanceOf(ExcelEncryptedError);
      await expect(readXls(name, { password: "wrong" })).rejects.toBeInstanceOf(
        ExcelDecryptionError
      );
    }
    const ws = Workbook.getWorksheet(await readXls("enc-default.xls"), "Data")!;
    expect(Cell.getValue(ws, "B1")).toBe(42);
    // A workbook with no password to open is encrypted with Excel's default whatever password the read is given.
    const withPassword = await readXls("enc-default.xls", { password: "anything" });
    expect(Cell.getValue(Workbook.getWorksheet(withPassword, "Data")!, "B1")).toBe(42);
  });

  it("decrypts XOR obfuscation in a BIFF8 workbook", async () => {
    // Checked against msoffcrypto-tool, which decrypts the file to the same workbook.
    const ws = Workbook.getWorksheet(await readXls("enc-xor.xls", { password: "secret" }), "Data")!;
    expect(Cell.getValue(ws, "A3")).toBe("naïve € ß Œ — “quoted”");
    expect(Cell.getFormula(ws, "B9")).toBe("SUM(Data:Other!A1)");
    await expect(readXls("enc-xor.xls")).rejects.toBeInstanceOf(ExcelEncryptedError);
    await expect(readXls("enc-xor.xls", { password: "wrong" })).rejects.toBeInstanceOf(
      ExcelDecryptionError
    );
  });

  it("refuses an RC4 CryptoAPI header whose verifier hash is not SHA-1's", () => {
    const filePass = new Uint8Array(14 + 32 + 4 + 16 + 16 + 4 + 20);
    const view = new DataView(filePass.buffer);
    view.setUint16(0, 1, true);
    view.setUint16(2, 4, true);
    view.setUint16(4, 2, true);
    view.setUint32(10, 32, true);
    view.setUint32(14 + 16, 128, true);
    view.setUint32(46, 16, true);
    view.setUint32(46 + 36, 16, true);
    const error = (() => {
      try {
        decryptWorkbookStream(new Uint8Array(0), filePass, "secret", "test", 8);
      } catch (caught) {
        return caught;
      }
      return undefined;
    })();
    expect(error).toBeInstanceOf(ExcelDecryptionError);
    expect((error as ExcelDecryptionError).reason).toBe("malformed");
  });

  it("counts formatted rows without cells against maxEmptyRows, not maxRows", async () => {
    const source = Workbook.create();
    const ws = Workbook.addWorksheet(source, "Rows");
    for (let row = 1; row <= 5; row++) {
      Row.setHeight(ws, row, 30);
    }
    const bytes = await Workbook.toBuffer(source, { format: "xls" });
    await expect(
      parseXlsWorkbook(bytes, "x", { maxRows: 1, maxEmptyRows: 3 })
    ).rejects.toMatchObject({ limit: "maxEmptyRows", allowed: 3 });
    await expect(
      parseXlsWorkbook(bytes, "x", { maxRows: 1, maxEmptyRows: 5 })
    ).resolves.toBeDefined();
  });

  it("reports what it cannot hold, and refuses under unsupported: error", async () => {
    const parsed = await parseXlsWorkbook(data("features-libreoffice.xls"));
    expect(parsed.diagnostics.undecodedFormulas).toEqual([]);
    const target = Workbook.create();
    Workbook.addWorksheet(target, "Keep");
    const cached = await parseXlsWorkbook(data("features-libreoffice.xls"), "x", {
      formulas: "cached"
    });
    expect(cached.diagnostics.cachedOnlyFormulas).toContain("Data!B2");
    await expect(
      readXlsInto(target, data("features-libreoffice.xls"), "x", { maxRows: 3 })
    ).rejects.toBeInstanceOf(ExcelLimitExceededError);
    expect(Workbook.listWorksheets(target).map(ws => Worksheet.getName(ws))).toEqual(["Keep"]);
  });

  it("collapses styled blanks into rectangles", async () => {
    const source = Workbook.create();
    const ws = Workbook.addWorksheet(source, "Blanks");
    for (const address of ["A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"]) {
      Cell.setFill(ws, address, {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFFFF00" }
      });
    }
    Cell.setValue(ws, "E1", "data");
    const bytes = await Workbook.toBuffer(source, { format: "xls" });

    const collapsed = await parseXlsWorkbook(bytes, "x", { blankCells: "collapse" });
    const sheet = getWorkbookModel(collapsed.workbook).worksheets.find(
      entry => entry.name === "Blanks"
    )!;
    const rectangles = (sheet.styledBlankRanges ?? []).map(range => ({
      firstRow: range.firstRow,
      lastRow: range.lastRow,
      firstColumn: range.firstColumn,
      lastColumn: range.lastColumn,
      fill: range.style.fill
    }));
    const yellow = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
    // One record per cell in the file; one rectangle in the model.
    expect(rectangles).toEqual([
      {
        firstRow: 0,
        lastRow: 2,
        firstColumn: 0,
        lastColumn: 2,
        fill: expect.objectContaining(yellow)
      }
    ]);
    expect(sheet.rows?.some(row => row.cells.some(cell => cell.address === "B2"))).toBe(false);

    const kept = Workbook.getWorksheet(await Workbook.read(bytes, { format: "xls" }), "Blanks")!;
    const read = Workbook.create();
    await readXlsInto(read, bytes, "x", { blankCells: "collapse" });
    const fromCollapsed = Workbook.getWorksheet(read, "Blanks")!;
    for (const address of ["A1", "C2", "B3", "B2"]) {
      expect(Cell.getFill(fromCollapsed, address), address).toEqual(Cell.getFill(kept, address));
    }
    expect(Cell.getValue(fromCollapsed, "E1")).toBe("data");
  });

  it("gives back the blanks a hyperlink covers as the XLSB reader does, without listing the link's range", async () => {
    // A link over most of the sheet: every one of its 16 million addresses used to be listed to find the four blanks
    // it shares with the rectangle — 627 ms against 23 for the XLSB reader on the same workbook.
    const source = Workbook.create();
    const ws = Workbook.addWorksheet(source, "Blanks");
    Range.setStyle(ws, "A1:C3", {
      fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } }
    });
    Cell.setValue(ws, "E1", "data");
    Hyperlink.add(ws, "B2:IV65536", { target: "https://example.com" });
    const given = async (format: "xls" | "xlsb") => {
      const read = await Workbook.read(await Workbook.toBuffer(source, { format }), {
        blankCells: "collapse"
      });
      const sheet = Workbook.getWorksheet(read, "Blanks")!;
      return ["A1", "B1", "A2", "B2", "C2", "B3", "C3"].filter(address => Cell.has(sheet, address));
    };
    expect(await given("xls")).toEqual(["B2", "C2", "B3", "C3"]);
    expect(await given("xls")).toEqual(await given("xlsb"));
  });
});
