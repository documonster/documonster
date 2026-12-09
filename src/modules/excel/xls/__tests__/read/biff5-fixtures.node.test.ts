import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { extractAll } from "@archive/unzip/extract";
import { getImage } from "@excel/core/workbook-core";
import { getSheetWorkbook } from "@excel/core/worksheet-core";
import { ExcelDecryptionError, ExcelEncryptedError } from "@excel/errors";
import { Cell, DefinedNames, Image, Workbook, Worksheet } from "@excel/index";
import { LEGACY_INDEXED_PALETTE } from "@utils/theme-colors";
import { describe, expect, it } from "vitest";

/**
 * The BIFF5 workbooks Microsoft Excel saved, each read beside Excel's own reading of it: the file Excel wrote when it
 * opened the `.xls` and saved it again as XLSX (`*.excel.xlsx`, see `data/README.md`). The two are compared through what
 * the model holds — values, formulas, styles, layout, names — so a field read differently from Excel shows as a
 * difference, whichever of the two the reader got wrong.
 */

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

type Color = { argb?: string; indexed?: number; theme?: number; tint?: number } | undefined;
type Style = Record<string, any> | undefined;

/** A colour as RGB, through the palette the file states; automatic and the default text colour as `auto`. */
function rgb(color: Color, palette: readonly string[]): string {
  if (color?.argb !== undefined) {
    return color.argb.slice(2).toUpperCase();
  }
  if (color?.indexed !== undefined && color.indexed < 64) {
    return palette[color.indexed < 8 ? color.indexed : color.indexed - 8]!;
  }
  if (color?.theme !== undefined && !(color.theme === 1 && !color.tint)) {
    return `theme ${color.theme}`;
  }
  return "auto";
}

function styleOf(style: Style, palette: readonly string[]): unknown {
  const font = style?.font ?? {};
  const fill =
    style?.fill?.type === "pattern" && style.fill.pattern !== "none" ? style.fill : undefined;
  const edge = (border: any) =>
    border?.style ? `${border.style} ${rgb(border.color, palette)}` : "none";
  const sorted = (value: object | undefined) =>
    Object.fromEntries(Object.entries(value ?? {}).sort(([a], [b]) => a.localeCompare(b)));
  return {
    numFmt: style?.numFmt ?? "General",
    font: [
      font.name ?? "Calibri",
      font.size ?? 11,
      font.bold === true,
      font.italic === true,
      font.underline ?? false,
      font.strike === true,
      font.vertAlign ?? "",
      rgb(font.color, palette)
    ],
    fill:
      fill === undefined
        ? "none"
        : [
            fill.pattern,
            rgb(fill.fgColor, palette),
            fill.pattern === "solid" ? "" : rgb(fill.bgColor, palette)
          ],
    border: ["top", "left", "bottom", "right"].map(side => edge(style?.border?.[side])),
    alignment: sorted(style?.alignment),
    protection: sorted(style?.protection)
  };
}

/** A cell, or `undefined` for one that holds nothing: no value, no note and the default format. */
function cellOf(cell: Record<string, any> | undefined, palette: readonly string[]): unknown {
  if (
    cell === undefined ||
    (cell.type === 0 &&
      cell.comment === undefined &&
      JSON.stringify(styleOf(cell.style, palette)) === JSON.stringify(styleOf(undefined, palette)))
  ) {
    return undefined;
  }
  const value = cell.value?.richText
    ? cell.value.richText.map((run: any) => [
        run.text,
        run.font ? styleOf({ font: run.font }, palette) : ""
      ])
    : cell.value instanceof Date
      ? cell.value.toISOString()
      : cell.value;
  return {
    value: value ?? null,
    formula: cell.formula,
    sharedFormula: cell.sharedFormula,
    shareType: cell.shareType,
    ref: cell.ref,
    result: cell.result instanceof Date ? cell.result.toISOString() : cell.result,
    note: cell.comment?.note?.texts?.map((run: any) => run.text).join(""),
    style: styleOf(cell.style, palette)
  };
}

/** Everything a sheet holds that BIFF5 can, as plain data. */
function sheetOf(ws: Worksheet.Handle, palette: readonly string[]): Record<string, unknown> {
  const model = Worksheet.getModel(ws) as any;
  const cells: Record<string, unknown> = {};
  for (const row of model.rows ?? []) {
    for (const cell of row.cells) {
      const value = cellOf(cell, palette);
      if (value !== undefined) {
        cells[cell.address] = value;
      }
    }
  }
  const view = ws.views?.[0] as any;
  return {
    state: ws.state,
    cells,
    columns: (model.cols ?? []).map((col: any) => [
      col.min,
      col.max,
      col.width,
      col.hidden === true
    ]),
    rows: (model.rows ?? [])
      .filter((row: any) => row.hidden || row.outlineLevel || row.customHeight)
      .map((row: any) => [
        row.number,
        row.customHeight ? row.height : undefined,
        row.hidden === true,
        row.outlineLevel
      ]),
    merges: model.mergeCells ?? [],
    view: view && {
      state: view.state,
      xSplit: view.xSplit,
      ySplit: view.ySplit,
      topLeftCell: view.topLeftCell,
      zoom: view.zoomScale ?? 100,
      gridLines: view.showGridLines !== false,
      tabSelected: view.tabSelected === true
    },
    pageSetup: {
      orientation: ws.pageSetup?.orientation,
      scale: ws.pageSetup?.scale,
      margins: ws.pageSetup?.margins,
      printArea: ws.pageSetup?.printArea,
      printTitlesRow: ws.pageSetup?.printTitlesRow
    },
    breaks: [model.rowBreaks ?? [], model.colBreaks ?? []],
    header: [ws.headerFooter?.oddHeader ?? null, ws.headerFooter?.oddFooter ?? null],
    protected: ws.sheetProtection?.sheet === true,
    autoFilter: ws.autoFilter ?? null,
    // A picture's image, by its PNG header (its size), how it moves with its cells and where its corners are.
    pictures: Image.list(ws).map(picture => {
      const model = Image.getModel(picture) as any;
      const png = (getImage(getSheetWorkbook(ws), model.imageId) as any).buffer as Uint8Array;
      const corner = (at: any): number[] => [
        at.nativeCol,
        at.nativeColOff,
        at.nativeRow,
        at.nativeRowOff
      ];
      return [
        Array.from(png.subarray(16, 24)),
        model.range?.editAs ?? "twoCell",
        corner(model.range.tl),
        corner(model.range.br)
      ];
    })
  };
}

/** What Excel read: its re-save of the `.xls`, with the palette that file states. */
async function excelReading(name: string) {
  const bytes = data(name);
  const styles = new TextDecoder().decode((await extractAll(bytes)).get("xl/styles.xml")!.data);
  const indexed = [...styles.matchAll(/<rgbColor rgb="[0-9A-F]{2}([0-9A-F]{6})"/g)].map(
    match => match[1]!
  );
  return {
    workbook: await Workbook.read(bytes),
    palette: indexed.length === 0 ? LEGACY_INDEXED_PALETTE : indexed.slice(8)
  };
}

/** Sheets that Excel shows with a view of its own defaults where the file states none; neither reading differs. */
function withoutDefaultView(sheet: Record<string, unknown>): Record<string, unknown> {
  const view = sheet.view as Record<string, unknown> | undefined;
  return view?.state === "normal" && view.zoom === 100 && view.gridLines && !view.tabSelected
    ? { ...sheet, view: undefined }
    : sheet;
}

async function compare(xls: string, excel: string, recalculated: readonly string[] = []) {
  const ours = await Workbook.read(data(xls));
  const theirs = await excelReading(excel);
  expect(DefinedNames.list(Workbook.getDefinedNames(ours) as never)).toEqual(
    DefinedNames.list(Workbook.getDefinedNames(theirs.workbook) as never)
  );
  expect(Workbook.getWorksheets(ours).map(ws => Worksheet.getName(ws))).toEqual(
    Workbook.getWorksheets(theirs.workbook).map(ws => Worksheet.getName(ws))
  );
  for (const expected of Workbook.getWorksheets(theirs.workbook)) {
    const name = Worksheet.getName(expected);
    const mine = sheetOf(Workbook.getWorksheet(ours, name)!, []);
    const excelSheet = sheetOf(expected, theirs.palette);
    for (const address of recalculated) {
      const [sheet, cell] = address.split("!");
      if (sheet === name) {
        delete (mine.cells as Record<string, unknown>)[cell!];
        delete (excelSheet.cells as Record<string, unknown>)[cell!];
      }
    }
    expect(withoutDefaultView(mine), name).toEqual(withoutDefaultView(excelSheet));
  }
  return ours;
}

describe("reading the Excel 5.0/95 workbooks Microsoft Excel saved", () => {
  it("reads values, formulas, styles, layout and names as Excel reads them", async () => {
    // Excel recalculates on open: the source cached 0 for `IFERROR`, which Excel 95 has no function for, so Excel wrote
    // the formula as `#N/A` and computes that.
    const workbook = await compare("excel-biff5.xls", "excel-biff5.excel.xlsx", ["Data!B28"]);
    const ws = Workbook.getWorksheet(workbook, "Data")!;
    // The code page is Mac Roman (10000): accented letters, the euro sign and typographic quotes are in it.
    expect(Cell.getValue(ws, "A3")).toBe("naïve € ß Œ — “quoted”");
    // Another workbook is numbered as the file first lists it — here `ext.xls`, then `ext book.xls` — as Excel numbers
    // its links.
    expect(Cell.getFormula(ws, "B39")).toBe("'[2]Sheet One'!$A$1+[1]Sheet1!B2");
    expect(Cell.getFormula(ws, "B40")).toBe("SUM([1]Sheet1:Sheet2!A1)");
    expect(Cell.getFormula(ws, "B9")).toBe("SUM(Data:Other!A1)");
    expect(Cell.getFormula(ws, "B29")).toBe("EDATE(C2,1)");
    expect(Cell.getFormula(ws, "B37")).toBe("SUM(A:A)");
  });

  it("reads a workbook with a picture, protection and a filter as Excel reads it", async () => {
    await compare("excel-features-biff5.xls", "excel-features-biff5.excel.xlsx");
  });

  it("reads a workbook on the 1904 date system as Excel reads it", async () => {
    const workbook = await compare("excel-date1904-biff5.xls", "excel-date1904-biff5.excel.xlsx");
    expect(workbook.properties.date1904).toBe(true);
  });

  it("reports what BIFF5 holds and the model does not", async () => {
    const report = async (name: string) => {
      const { lost, unknownRecords, undecodedFormulas } = await Workbook.readWithDiagnostics(
        data(name)
      );
      return { lost, unknownRecords: [...unknownRecords], undecodedFormulas };
    };
    expect(await report("excel-biff5.xls")).toEqual({
      lost: [],
      unknownRecords: [],
      undecodedFormulas: []
    });
    expect((await report("excel-features-biff5.xls")).lost).toEqual([
      "Other: defined name with no definition"
    ]);
  });

  it("decrypts the workbook Excel saved as Excel 5.0/95 with a password to open", async () => {
    const encrypted = data("excel-biff5-enc.xls");
    await expect(Workbook.read(encrypted)).rejects.toBeInstanceOf(ExcelEncryptedError);
    await expect(Workbook.read(encrypted, { password: "wrong" })).rejects.toBeInstanceOf(
      ExcelDecryptionError
    );
    const read = await Workbook.read(encrypted, { password: "secret" });
    const ws = Workbook.getWorksheet(read, "Data")!;
    expect(Cell.getValue(ws, "A3")).toBe("naïve € ß Œ — “quoted”");
    expect(Cell.getFormula(ws, "B9")).toBe("SUM(Data:Other!A1)");
    expect(Workbook.getWorksheets(read).map(sheet => Worksheet.getName(sheet))).toEqual([
      "Data",
      "Other",
      "Hidden"
    ]);
  });

  it("places rich text's runs by byte in a double-byte code page, as Excel does", async () => {
    // Saved by Excel 16 running in Japanese, which writes BIFF5 in code page 932.
    const runs = async (file: string, password?: string): Promise<unknown> => {
      const ws = Workbook.getWorksheet(
        await Workbook.read(data(file), password === undefined ? {} : { password }),
        "S"
      )!;
      return ["A1", "A2"].map(address =>
        (
          Cell.getValue(ws, address) as {
            richText: { text: string; font?: { bold?: boolean; italic?: boolean } }[];
          }
        ).richText.map(run => [run.text, run.font?.bold === true, run.font?.italic === true])
      );
    };
    const excel = await runs("excel-dbcs-biff5.excel.xlsx");
    expect(excel).toEqual([
      [
        ["日本", false, false],
        ["語abc", true, false],
        ["テスト", false, true]
      ],
      [
        ["ab", false, false],
        ["漢字", true, false],
        ["cd", false, false]
      ]
    ]);
    expect(await runs("excel-dbcs-biff5.xls")).toEqual(excel);
    // The same, with the password `パス`, which Excel encoded in code page 932.
    expect(await runs("excel-dbcs-biff5-enc.xls", "パス")).toEqual(excel);
  });

  it("reads a picture stored as a Windows metafile, as Excel reads it", async () => {
    // Excel 16 writes no metafile into a BIFF5 file; this one is Excel's own BIFF5 with its picture's `ImData` replaced
    // by a metafile in Excel 5.0/95's form, and its `.excel.xlsx` is Excel 16 reading it.
    const image = async (file: string): Promise<number[]> => {
      const wb = await Workbook.read(data(file));
      const placement = Image.list(Workbook.getWorksheet(wb, "P")!)[0]!;
      return Array.from(
        wb.media[(Image.getModel(placement) as unknown as { imageId: number }).imageId]!.buffer!
      );
    };
    expect(await image("biff5-metafile.xls")).toEqual(await image("biff5-metafile.excel.xlsx"));
    expect((await Workbook.readWithDiagnostics(data("biff5-metafile.xls"))).lost).toEqual([]);
  });

  it("finds the code page a password to open was encoded in", async () => {
    // Excel for Mac encoded `café` in Mac Roman, its é 0x8E, which the file names only in a record the password
    // encrypts.
    const encrypted = data("excel-biff5-enc-mac.xls");
    const read = await Workbook.read(encrypted, { password: "café" });
    expect(Cell.getValue(Workbook.getWorksheet(read, "Data")!, "A3")).toBe(
      "naïve € ß Œ — “quoted”"
    );
    await expect(Workbook.read(encrypted, { password: "cafe" })).rejects.toBeInstanceOf(
      ExcelDecryptionError
    );
  });

  it("reads the other workbooks its formulas name, with their cached values, as Excel does", async () => {
    for (const name of ["excel-biff5", "excel-external-links-biff5"]) {
      const links = async (file: string): Promise<unknown> =>
        (await Workbook.read(data(file))).externalLinks.map(
          ({ rId: _rId, preserved: _kept, ...link }) => link
        );
      expect(await links(`${name}.xls`), name).toEqual(await links(`${name}.excel.xlsx`));
    }
  });

  it("writes what it read, as XLSX and as BIFF8", async () => {
    const read = await Workbook.read(data("excel-biff5.xls"));
    for (const format of ["xlsx", "xls"] as const) {
      const again = await Workbook.read(
        await Workbook.toBuffer(read, { format, unsupported: "ignore" } as never)
      );
      const ws = Workbook.getWorksheet(again, "Data")!;
      expect(Cell.getValue(ws, "A2"), format).toBe("café");
      expect(Cell.getFormula(ws, "B6"), format).toBe("B2*2+Other!A1");
      expect(Cell.getFormula(ws, "B18"), format).toBe("Other!LocalName*2");
    }
  });
});
