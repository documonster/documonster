import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { readCfb } from "@archive/cfb/cfb";
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { Cell, Workbook, Worksheet } from "@excel/index";
import { legacyPasswordHash } from "@excel/utils/legacy-password";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

async function xlsRoundTrip(workbook: Workbook.Handle): Promise<Workbook.Handle> {
  return Workbook.read(await Workbook.toBuffer(workbook, { format: "xls" }));
}

function modelSheet(workbook: Workbook.Handle, index = 0): Record<string, any> {
  return (Workbook.getModel(workbook) as any).worksheets[index];
}

describe("the legacy protection password", () => {
  it("is the verifier Excel computes", () => {
    expect(legacyPasswordHash("password")).toBe("83AF");
    expect(legacyPasswordHash("test")).toBe("CBEB");
    expect(legacyPasswordHash("")).toBeUndefined();
    // Longer than 15 characters: hashed whole, as Excel hashes it.
    expect(legacyPasswordHash("abcdefghijklmnopqrst")).toBe("CDA3");
    expect(legacyPasswordHash("Geheim€")).toBeUndefined();
  });

  it("is computed by protect, so a .xls keeps a newly protected sheet's password", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    await Worksheet.protect(ws, { password: "password" });
    expect((ws as any).sheetProtection.legacyPasswordHash).toBe("83AF");
    await Workbook.protect(wb, { password: "test" });
    const back = await xlsRoundTrip(wb);
    const sheet = Workbook.getWorksheet(back, "S")!;
    expect((sheet as any).sheetProtection.legacyPasswordHash).toBe("83AF");
    expect(await Worksheet.verifyPassword(sheet, "password")).toBe(true);
    expect(await Worksheet.verifyPassword(sheet, "wrong")).toBe(false);
    expect(await Workbook.verifyPassword(back, "test")).toBe(true);
  });

  it("travels through XLSX and XLSB only when it is the only hash", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    await Worksheet.protect(ws, { password: "password" });
    // Beside the SHA-512 hash it is left out, as Excel leaves it out — see `legacyPasswordHash`.
    const xlsx = await Workbook.read(await Workbook.toBuffer(wb, { format: "xlsx" }));
    expect(
      (Workbook.getWorksheet(xlsx, "S") as any).sheetProtection.legacyPasswordHash
    ).toBeUndefined();
    const fromXlsLegacy = await xlsRoundTrip(wb);
    const xlsxLegacy = await Workbook.read(
      await Workbook.toBuffer(fromXlsLegacy, { format: "xlsx" })
    );
    expect((Workbook.getWorksheet(xlsxLegacy, "S") as any).sheetProtection.legacyPasswordHash).toBe(
      "83AF"
    );
    // A sheet read from a .xls holds only the legacy verifier, which `BrtSheetProtection.protpwd` carries. (Beside a
    // SHA-512 hash MS-XLSB requires it to be 0.)
    const fromXls = await xlsRoundTrip(wb);
    const xlsb = await Workbook.read(await Workbook.toBuffer(fromXls, { format: "xlsb" }));
    const sheet = Workbook.getWorksheet(xlsb, "S")!;
    expect((sheet as any).sheetProtection.legacyPasswordHash).toBe("83AF");
    expect(await Worksheet.verifyPassword(sheet, "password")).toBe(true);
  });

  it("is reported lost by a .xls write when only the SHA-512 hash is known", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    // A character outside ASCII has no verifier every Excel computes alike (see `legacyPasswordHash`).
    await Worksheet.protect(ws, { password: "pässwörd" });
    await expect(Workbook.toBuffer(wb, { format: "xls" })).rejects.toThrow(
      /sheet protection password/
    );
  });
});

describe("content a read dropped", () => {
  it("is reported by every later write, so the default refuses", async () => {
    const wb = await Workbook.read(data("excel-features.xls"));
    for (const format of ["xls", "xlsx", "xlsb"] as const) {
      const error = await Workbook.toBuffer(wb, { format }).catch(caught => caught);
      expect(error, format).toBeInstanceOf(ExcelUnsupportedFeatureError);
      expect((error as ExcelUnsupportedFeatureError).items, format).toContain(
        "Filtered: autofilter whose range (the sheet's _FilterDatabase name) is missing (dropped when read)"
      );
    }
    await expect(
      Workbook.toBuffer(wb, { format: "xlsx", unsupported: "ignore" })
    ).resolves.toBeInstanceOf(Uint8Array);
  });

  it("is nothing for a workbook built in memory", async () => {
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", 1);
    await expect(Workbook.toBuffer(wb, { format: "xls" })).resolves.toBeInstanceOf(Uint8Array);
  });
});

describe("document properties", () => {
  it("are written in code page 1252, and as VT_LPWSTR where 1252 cannot hold them", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "S");
    Object.assign(wb, { title: "Café 标题", creator: "Jörg €" });
    const bytes = await Workbook.toBuffer(wb, { format: "xls" });
    const summary = readCfb(bytes).find(entry => entry.name === "\u0005SummaryInformation")!.data;
    const view = new DataView(summary.buffer, summary.byteOffset, summary.byteLength);
    const set = view.getUint32(44, true);
    const types = new Map<number, number>();
    for (let index = 0; index < view.getUint32(set + 4, true); index++) {
      const id = view.getUint32(set + 8 + index * 8, true);
      const at = set + view.getUint32(set + 12 + index * 8, true);
      types.set(id, view.getUint16(at, true));
      if (id === 1) {
        expect(view.getUint16(at + 4, true)).toBe(1252);
      }
    }
    expect(types.get(2)).toBe(0x1f); // title: VT_LPWSTR
    expect(types.get(4)).toBe(0x1e); // author: VT_LPSTR in 1252
    const back = await Workbook.read(bytes);
    expect((back as any).title).toBe("Café 标题");
    expect((back as any).creator).toBe("Jörg €");
  });
});

describe("sheet layout", () => {
  it("keeps a note's box size, the header/footer flags, the default width and the active cell", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A3", "x");
    Cell.setNote(ws, "A3", { texts: [{ text: "a note" }], width: 150, height: 90 });
    (ws as any).headerFooter = { ...(ws as any).headerFooter, alignWithMargins: false };
    (ws as any).properties.defaultColWidth = 12.5;
    (ws as any).views = [{ state: "normal", activeCell: "C4" }];
    const back = await xlsRoundTrip(wb);
    const sheet = modelSheet(back);
    const note = sheet.rows.find((row: any) => row.number === 3).cells[0].comment.note;
    expect(note.width).toBeCloseTo(150, -1);
    expect(note.height).toBeCloseTo(90, -1);
    expect(sheet.headerFooter.alignWithMargins).toBe(false);
    expect(sheet.properties.defaultColWidth).toBe(12.5);
    expect(sheet.views[0].activeCell).toBe("C4");
  });

  it("keeps the header/footer flags on by default", async () => {
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", 1);
    const sheet = modelSheet(await xlsRoundTrip(wb));
    expect(sheet.headerFooter?.alignWithMargins).not.toBe(false);
    expect(sheet.headerFooter?.scaleWithDoc).not.toBe(false);
  });
});

describe("styles", () => {
  it("keeps theme colours through XFExt, and the font by name rather than by scheme", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "x");
    Cell.setStyle(ws, "A1", {
      font: { name: "Calibri", size: 11, color: { theme: 1 }, scheme: "minor" },
      fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E79" } }
    });
    const back = await xlsRoundTrip(wb);
    const style = Cell.findStyle(Workbook.getWorksheet(back, "S")!, "A1")!;
    expect(style.font?.color).toEqual({ theme: 1 });
    // No theme travels in the file, so the scheme is left out and the font is named.
    expect(style.font?.scheme).toBeUndefined();
    expect(style.font?.name).toBe("Calibri");
    expect((style.fill as any).fgColor).toEqual({ argb: "FF1F4E79" });
  });

  it("states no colour or scheme for a font the model gives none", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "x");
    Cell.setStyle(ws, "A1", { font: { name: "Arial", size: 10, bold: true } });
    const back = await xlsRoundTrip(wb);
    const font = Cell.findStyle(Workbook.getWorksheet(back, "S")!, "A1")!.font!;
    expect(font.color).toBeUndefined();
    expect(font.scheme).toBeUndefined();
    expect((back as any)._defaultFont).toMatchObject({ color: { theme: 1 } });
  });

  it("reads Excel for Mac's built-in styles as built in, keeping only the ones cells use", async () => {
    const wb = await Workbook.read(data("excel-features.xls"));
    const names = ((Workbook.getModel(wb) as any).cellStyles ?? []).map((style: any) => style.name);
    expect(names).not.toContain("20% - Accent1");
    expect(names).not.toContain("Heading 1");
  });
});

describe("columns", () => {
  it("marks a hidden column's width as set, so Excel keeps it hidden", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", 1);
    const model: any = Worksheet.getModel(ws);
    model.cols = [{ min: 6, max: 6, width: 0, hidden: true, isCustomWidth: false }];
    model.properties = { ...model.properties, defaultColWidth: 8.83203125 };
    Worksheet.setModel(ws, model);
    const bytes = await Workbook.toBuffer(wb, { format: "xls" });
    const stream = readCfb(bytes).find(entry => entry.name === "Workbook")!.data;
    const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
    let flags: number | undefined;
    for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true)) {
      if (view.getUint16(at, true) === 0x007d && view.getUint16(at + 4, true) === 5) {
        flags = view.getUint16(at + 12, true);
      }
    }
    expect(flags).toBe(0x0003);
  });
});
