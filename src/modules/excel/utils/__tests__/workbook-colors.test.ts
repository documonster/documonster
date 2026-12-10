import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import {
  PALETTE_THEME_SHOWN,
  paletteThemeWorkbook
} from "@excel/__tests__/helpers/palette-theme-workbook";
import { ExcelArgumentError } from "@excel/errors";
import { Cell, Stream, Workbook } from "@excel/index";
import type { Color } from "@excel/types";
import { theme1Xml } from "@excel/xlsx/xml/theme1";
import { describe, expect, it } from "vitest";

const CELLS = ["A1", "A2", "A3", "A4", "A5", "A6"];

function shownFills(wb: Workbook.Handle): (string | undefined)[] {
  const ws = Workbook.getWorksheet(wb, "Sheet1")!;
  return CELLS.map(address => {
    const fill = Cell.getFill(ws, address);
    return Workbook.resolveColor(wb, fill?.type === "pattern" ? fill.fgColor : undefined);
  });
}

function partText(bytes: Uint8Array, path: string): string | undefined {
  const entry = unpackZipSync(bytes).get(path);
  return entry === undefined ? undefined : new TextDecoder().decode(entry.data);
}

function stylesXml(bytes: Uint8Array): string {
  return partText(bytes, "xl/styles.xml")!;
}

/** `paletteThemeWorkbook` with its parts edited. */
function editedWorkbook(edit: (parts: Map<string, string>) => void): Uint8Array {
  const parts = new Map(
    [...unpackZipSync(paletteThemeWorkbook())].map(([path, entry]) => [
      path,
      new TextDecoder().decode(entry.data)
    ])
  );
  edit(parts);
  return packZipSync(parts);
}

describe("Workbook.resolveColor", () => {
  it("gives what Excel shows for an RGB, a palette index and a tinted theme colour, from the workbook's own theme and palette (issue #285)", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    expect(shownFills(wb)).toEqual(PALETTE_THEME_SHOWN);
  });

  it("resolves the default theme and palette for a workbook that carries neither", () => {
    const wb = Workbook.create();
    const resolve = (color: Partial<Color> | undefined) => Workbook.resolveColor(wb, color);
    expect(resolve({ argb: "80FF0000" })).toBe("FF0000");
    expect(resolve({ theme: 4 })).toBe("4472C4");
    expect(resolve({ theme: 4, tint: 0.3999755851924192 })).toBe("8EA9DB");
    expect(resolve({ theme: 1 })).toBe("000000");
    expect(resolve({ indexed: 44 })).toBe("99CCFF");
    expect(resolve({ indexed: 2 })).toBe("FF0000");
    // What has no colour of its own has none to give: Excel shows a font in system colour 64 black, a fill white.
    expect(resolve({ indexed: 64 })).toBeUndefined();
    expect(resolve({ indexed: 65 })).toBeUndefined();
    expect(resolve({ indexed: 81 })).toBeUndefined();
    expect(resolve({ theme: 12 })).toBeUndefined();
    expect(resolve({})).toBeUndefined();
    expect(resolve(undefined)).toBeUndefined();
  });

  it("resolves against the default theme on a streaming writer, which writes it", () => {
    const writer = new Stream.WorkbookWriter({});
    expect(Workbook.resolveColor(writer, { theme: 4 })).toBe("4472C4");
  });

  it("refuses what is not a colour or not a workbook", () => {
    const wb = Workbook.create();
    expect(() => Workbook.resolveColor(wb, 42 as never)).toThrow(ExcelArgumentError);
    expect(() => Workbook.resolveColor(wb, { theme: "4" } as never)).toThrow(/color\.theme/);
    expect(() => Workbook.resolveColor({} as never, { theme: 4 })).toThrow(ExcelArgumentError);
  });
});

describe("the workbook's palette (`<colors>`)", () => {
  it("is written back as read, so a palette colour shows the same after a save", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    const bytes = await Workbook.toBuffer(wb);
    const styles = stylesXml(bytes);
    expect(styles).toMatch(
      /<tableStyles [^>]*\/><colors><indexedColors>(?:<rgbColor rgb="FF[0-9A-F]{6}"\/>){64}<\/indexedColors><mruColors><color rgb="FF00B050"\/><color theme="4" tint="0.5999938962981048"\/><\/mruColors><\/colors><extLst>/
    );
    expect(styles).toContain('<rgbColor rgb="FF00B050"/><rgbColor rgb="FFFF99CC"/>');
    expect(shownFills(await Workbook.read(bytes))).toEqual(PALETTE_THEME_SHOWN);
  });

  it("is carried by a copy of the model", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    const copy = Workbook.create();
    Workbook.setModel(copy, Workbook.getModel(wb));
    expect(shownFills(copy)).toEqual(PALETTE_THEME_SHOWN);
    expect(stylesXml(await Workbook.toBuffer(copy))).toContain('<rgbColor rgb="FF00B050"/>');
  });

  it("is written nowhere for a workbook that has none", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "S");
    expect(stylesXml(await Workbook.toBuffer(wb))).not.toContain("<colors>");
  });

  it("is written to an .xlsb as Excel writes it, and read back from one", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    const xlsb = await Workbook.toBuffer(wb, { format: "xlsb", unsupported: "ignore" });
    await expectValidXlsb(xlsb);
    const back = await Workbook.read(xlsb);
    expect(shownFills(back)).toEqual(PALETTE_THEME_SHOWN);
    // And from the .xlsb into an .xlsx again, recent colours included.
    expect(stylesXml(await Workbook.toBuffer(back))).toContain(
      '<rgbColor rgb="FF00B050"/><rgbColor rgb="FFFF99CC"/>'
    );
    expect(Workbook.getModel(back).colors?.mru).toEqual([
      { argb: "FF00B050" },
      { theme: 4, tint: 0.5999938962981048 }
    ]);
  });

  it("decides the colours a .xls save gives the cells", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    const xls = await Workbook.read(
      await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" })
    );
    expect(shownFills(xls)).toEqual(PALETTE_THEME_SHOWN);
    const ws = Workbook.getWorksheet(xls, "Sheet1")!;
    const a6 = Cell.getFill(ws, "A6");
    expect(a6?.type === "pattern" ? a6.fgColor : undefined).toEqual({ argb: "FF00B050" });
  });
});

// Checked against Excel for Mac 16.115.3: it takes the theme the workbook part relates to, whatever the part is
// called, and ignores a theme part the workbook does not relate to.
describe("the workbook's theme", () => {
  it("is the part the workbook relates to, whatever it is called, and is saved as the workbook's", async () => {
    const bytes = editedWorkbook(parts => {
      parts.set("xl/theme/theme2.xml", parts.get("xl/theme/theme1.xml")!);
      // A theme part nothing relates to: the 2013 Office theme, which Excel does not use here.
      parts.set("xl/theme/theme1.xml", theme1Xml);
      parts.set(
        "xl/_rels/workbook.xml.rels",
        parts.get("xl/_rels/workbook.xml.rels")!.replace("theme/theme1.xml", "theme/theme2.xml")
      );
      parts.set(
        "[Content_Types].xml",
        parts
          .get("[Content_Types].xml")!
          .replace(
            "</Types>",
            '<Override PartName="/xl/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'
          )
      );
    });
    const wb = await Workbook.read(bytes);
    expect(shownFills(wb)).toEqual(PALETTE_THEME_SHOWN);
    const saved = await Workbook.toBuffer(wb);
    expect(partText(saved, "xl/theme/theme1.xml")).toContain("156082");
    expect(partText(saved, "xl/theme/theme2.xml")).toBeUndefined();
    expect(shownFills(await Workbook.read(saved))).toEqual(PALETTE_THEME_SHOWN);
  });

  it("is none for a workbook that relates to none, whatever theme parts the package holds", async () => {
    const bytes = editedWorkbook(parts => {
      parts.set(
        "xl/_rels/workbook.xml.rels",
        parts.get("xl/_rels/workbook.xml.rels")!.replace(/<Relationship Id="rId3"[^>]*\/>/, "")
      );
    });
    const wb = await Workbook.read(bytes);
    // The default Office theme's accent6, lighter 40 % — not the 2023 theme's in the unrelated part.
    const ws = Workbook.getWorksheet(wb, "Sheet1")!;
    const fill = Cell.getFill(ws, "A3");
    expect(Workbook.resolveColor(wb, fill?.type === "pattern" ? fill.fgColor : undefined)).toBe(
      "A9D08E"
    );
    expect(partText(await Workbook.toBuffer(wb), "xl/theme/theme1.xml")).toBe(theme1Xml);
  });
});

describe("a workbook naming a built-in theme", () => {
  /**
   * Theme indexes 0–11 as Excel for Mac 16.115.3 shows them, untinted, under each `defaultThemeVersion`, whatever the
   * theme part — here the 2023 Office theme with `accent5` `0000FF` (issue #291). A version naming no built-in theme
   * is the part's.
   */
  const SHOWN: Readonly<Record<string, string>> = {
    "124226": "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080",
    "123820": "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080",
    "166925": "FFFFFF 000000 E7E6E6 44546A 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72",
    "202300": "FFFFFF 000000 E8E8E8 0E2841 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D",
    "164011": "FFFFFF 000000 E8E8E8 0E2841 156082 E97132 196B24 0F9ED5 0000FF 4EA72E 467886 96607D"
  };

  function naming(version: string): Uint8Array {
    return editedWorkbook(parts => {
      parts.set(
        "xl/theme/theme1.xml",
        parts.get("xl/theme/theme1.xml")!.replace('val="A02B93"', 'val="0000FF"')
      );
      parts.set(
        "xl/workbook.xml",
        parts
          .get("xl/workbook.xml")!
          .replace("<sheets>", `<workbookPr defaultThemeVersion="${version}"/><sheets>`)
      );
    });
  }

  const slots = (resolve: (color: Partial<Color>) => string | undefined): string =>
    Array.from({ length: 12 }, (_, theme) => resolve({ theme }) ?? "").join(" ");

  it.each(Object.keys(SHOWN))(
    "resolves its theme colours against the theme %s names, in every format it is saved as",
    async version => {
      const wb = await Workbook.read(naming(version));
      expect(slots(color => Workbook.resolveColor(wb, color))).toBe(SHOWN[version]);
      for (const format of ["xlsx", "xlsb", "xls"] as const) {
        const back = await Workbook.read(await Workbook.toBuffer(wb, { format }));
        expect(slots(color => Workbook.resolveColor(back, color))).toBe(SHOWN[version]);
      }
    }
  );

  it.each(["xlsx", "xlsb"] as const)("does so on a streaming reader of an .%s", async format => {
    const bytes =
      format === "xlsx"
        ? naming("124226")
        : await Workbook.toBuffer(await Workbook.read(naming("124226")), { format });
    const reader = new Stream.WorkbookReader(bytes, { styles: "cache" });
    for await (const _worksheet of reader) {
      // The theme and the styles are read before the first worksheet is handed out.
      break;
    }
    expect(slots(color => Workbook.resolveColor(reader, color))).toBe(SHOWN["124226"]);
  });
});
