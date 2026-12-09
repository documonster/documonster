import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { inflateSync } from "node:zlib";

import { readXlsInto } from "@excel/core/workbook-format";
import { ExcelEncryptedError } from "@excel/errors";
import {
  Cell,
  ConditionalFormatting,
  DataValidation,
  Image,
  Row,
  Workbook,
  Worksheet
} from "@excel/index";
import {
  buildDate1904Workbook,
  buildExcelWorkbook,
  largePng,
  LONG_NOTE
} from "@excel/xls/__tests__/read/excel-source";
import { parseXlsWorkbook } from "@excel/xls/read/workbook";
import { concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

/**
 * A PNG as its chunks, with the compressed image data inflated: what it shows, not how its compressor packed it —
 * the source PNG was deflated by Node's zlib, and Bun's packs the same pixels into other bytes.
 */
function pngContent(png: Uint8Array): { type: string; data: Uint8Array }[] {
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const chunks: { type: string; data: Uint8Array }[] = [];
  const idat: Uint8Array[] = [];
  for (let at = 8; at < png.length;) {
    const length = view.getUint32(at);
    const type = String.fromCharCode(...png.subarray(at + 4, at + 8));
    const body = png.subarray(at + 8, at + 8 + length);
    if (type === "IDAT") {
      idat.push(body);
    } else {
      chunks.push({ type, data: body });
    }
    at += 12 + length;
  }
  return [
    { type: "signature", data: png.subarray(0, 8) },
    ...chunks,
    { type: "IDAT", data: new Uint8Array(inflateSync(concatUint8Arrays(idat))) }
  ];
}

/** The source workbook as the XLSX reader gives it — what Excel was handed. */
async function readSource(build: () => Promise<Workbook.Handle> | Workbook.Handle) {
  return Workbook.read(await Workbook.toBuffer(await build()));
}

/** Cells whose value Excel changed on the way: it recalculated them on open (`fullCalcOnLoad`). */
const RECALCULATED = new Set([
  // The source caches 0; Excel finds no match and caches #N/A.
  "Data!C3",
  // The source's `Other:'Hidden Sheet'!A1` is not how Excel spells a 3D reference: it reads `Other` as a name.
  "Data!H3"
]);

describe("reading the .xls Microsoft Excel saved", () => {
  it("reads every cell value and formula the source holds", async () => {
    const source = await readSource(buildExcelWorkbook);
    const read = await readXlsInto(Workbook.create(), data("excel-features.xls"), undefined, {});
    for (const expected of Workbook.getWorksheets(source)) {
      const name = Worksheet.getName(expected);
      const actual = Workbook.getWorksheet(read, name)!;
      expect(actual, name).toBeDefined();
      expect(actual.state, name).toBe(expected.state);
      Row.each(expected, (rowNumber: number) => {
        for (let col = 1; col <= 8; col++) {
          const address = `${String.fromCharCode(64 + col)}${rowNumber}`;
          if (RECALCULATED.has(`${name}!${address}`)) {
            continue;
          }
          const want = Cell.getValue(expected, address);
          const got = Cell.getValue(actual, address);
          if (want !== null && typeof want === "object" && "formula" in want) {
            // Excel made the source's repeated `A5*10 … A10*10` one shared formula.
            if (got !== null && typeof got === "object" && "sharedFormula" in got) {
              expect((got as { result: unknown }).result).toEqual(
                (want as { result: unknown }).result
              );
            } else {
              expect(got, `${name}!${address}`).toMatchObject(want);
            }
          } else if (want !== null && typeof want === "object" && "richText" in want) {
            // A run's colour is a palette index in BIFF8: Excel writes the nearest one.
            const runs = (got as { richText: { text: string }[] }).richText;
            expect(runs.map(run => run.text)).toEqual(
              (want as { richText: { text: string }[] }).richText.map(run => run.text)
            );
          } else {
            expect(got, `${name}!${address}`).toEqual(want);
          }
        }
      });
    }
  });

  it("reads conditional formatting, colour scales and data bars included", async () => {
    const source = await readSource(buildExcelWorkbook);
    const read = await readXlsInto(Workbook.create(), data("excel-features.xls"), undefined, {});
    const expected = ConditionalFormatting.list(Workbook.getWorksheet(source, "Data")!);
    const actual = ConditionalFormatting.list(Workbook.getWorksheet(read, "Data")!);
    expect(actual).toHaveLength(3);
    expect(actual[0]).toEqual(expected[0]);
    expect(actual[1]).toEqual(expected[1]);
    // The XLSX source carries the `x14` extension's defaults beside the rule; BIFF8 has no place for them.
    expect(actual[2]).toEqual({
      ref: "C5:C10",
      rules: [
        {
          type: "dataBar",
          priority: 4,
          cfvo: [{ type: "min" }, { type: "max" }],
          color: { argb: "FF638EC6" },
          minLength: 0,
          maxLength: 100
        }
      ]
    });
  });

  it("reads validations, notes, the picture, headers and page setup", async () => {
    const source = await readSource(buildExcelWorkbook);
    const read = await readXlsInto(Workbook.create(), data("excel-features.xls"), undefined, {});
    const ws = Workbook.getWorksheet(read, "Data")!;
    const sourceWs = Workbook.getWorksheet(source, "Data")!;
    for (const address of ["A20", "B21", "C20", "D20", "E20", "F20"]) {
      expect(DataValidation.find(ws, address), address).toEqual(
        DataValidation.find(sourceWs, address)
      );
    }
    // Excel puts a new note's box a few pixels from where this library writes an unplaced one, by the rows' heights,
    // so the box is read where Excel put it — and written back there.
    const note = Cell.getNote(ws, "B17") as {
      texts: unknown;
      left: number;
      top: number;
      width: number;
    };
    expect(note).toMatchObject({ texts: [{ text: "A note" }], left: 51.8, top: -0.7, height: 62 });
    const again = await Workbook.read(await Workbook.toBuffer(read, { format: "xls" }));
    expect(Cell.getNote(Workbook.getWorksheet(again, "Data")!, "B17")).toMatchObject({
      left: expect.closeTo(note.left, 0),
      top: expect.closeTo(note.top, 0),
      width: expect.closeTo(note.width, 0)
    });
    expect(Cell.getNote(ws, "C25")).toMatchObject({
      texts: [{ text: "Bold note", font: { bold: true } }]
    });
    expect(Worksheet.getModel(ws).mergeCells).toEqual(["A14:C15"]);
    expect(ws.pageSetup.printArea).toBe("A1:H20");
    expect(ws.pageSetup.printTitlesRow).toBe("1:1");

    const other = Workbook.getWorksheet(read, "Other")!;
    const [picture] = Image.list(other);
    const range = (image: Parameters<typeof Image.getModel>[0]) =>
      (Image.getModel(image) as { range?: unknown }).range;
    expect(range(picture!)).toEqual(range(Image.list(Workbook.getWorksheet(source, "Other")!)[0]!));

    const filtered = Workbook.getWorksheet(read, "Filtered")!;
    expect(filtered.headerFooter).toMatchObject({
      differentFirst: true,
      differentOddEven: true,
      evenHeader: "&CEven",
      firstHeader: "&CFirst",
      firstFooter: "&RPage &P"
    });
    expect(filtered.sheetProtection).toMatchObject({ sheet: true, formatCells: true });
    expect(DataValidation.find(filtered, "C2")).toMatchObject({
      type: "list",
      formulae: ["Choices"]
    });
  });

  it("names exactly what it could not read", async () => {
    const { diagnostics } = await parseXlsWorkbook(data("excel-features.xls"), undefined, {});
    expect(diagnostics.lost).toEqual([
      // Excel's own: it read the source's `Other:'Hidden Sheet'!A1` as a name `Other`, which it then defined as nothing.
      "Other: defined name with no definition"
    ]);
    expect(diagnostics.unknownRecords.size).toBe(0);
  });

  it("reads a filter whose range the workbook does not name over its arrows' row, as Excel does", async () => {
    // The source XLSX had no `_xlnm._FilterDatabase` name, so Excel wrote the filter without one; Excel 16 reads the file
    // back with the filter over `A1:B1`, the cells its drop-down arrows stand on.
    const read = await readXlsInto(Workbook.create(), data("excel-features.xls"), undefined, {});
    expect(Workbook.getWorksheet(read, "Filtered")!.autoFilter).toBe("A1:B1");
  });

  it("reads the other workbooks its formulas name, with their cached values, as Excel does", async () => {
    const links = async (file: string): Promise<unknown> =>
      (await Workbook.read(data(file))).externalLinks.map(
        ({ rId: _rId, preserved: _kept, ...link }) => link
      );
    expect(await links("excel-external-links.xls")).toEqual(
      await links("excel-external-links.excel.xlsx")
    );
    const read = await Workbook.readWithDiagnostics(data("excel-external-links.xls"));
    expect(read.lost).toEqual([]);
    expect(Cell.getFormula(Workbook.getWorksheet(read.workbook, "Main")!, "A4")).toBe(
      "'[2]Sheet One'!A1*2"
    );
  });

  it("reads EMF and WMF pictures, the files and their cells as Excel reads them", async () => {
    // Excel 16 keeps both metafiles in the drawing's BLIP store, DEFLATE-compressed, and saves them back unchanged —
    // naming the WMF `.emf`, which this reader names for what it is.
    const pictures = async (file: string): Promise<unknown> => {
      const wb = await Workbook.read(data(file));
      const ws = Workbook.getWorksheet(wb, "P")!;
      return Image.list(ws).map(placement => {
        const model = Image.getModel(placement) as unknown as {
          imageId: number;
          range: { tl: object; br: object; editAs?: string };
        };
        const medium = wb.media[model.imageId]!;
        return {
          bytes: Array.from(medium.buffer!),
          tl: model.range.tl,
          br: model.range.br,
          editAs: model.range.editAs
        };
      });
    };
    expect(await pictures("excel-metafiles.xls")).toEqual(
      await pictures("excel-metafiles.excel.xlsx")
    );
    const read = await Workbook.read(data("excel-metafiles.xls"));
    expect(read.media.map(medium => medium.extension)).toEqual(["emf", "wmf"]);
  });

  it("decrypts the workbook Excel saved with a password to open", async () => {
    await expect(
      readXlsInto(Workbook.create(), data("excel-features-enc.xls"), undefined, {})
    ).rejects.toBeInstanceOf(ExcelEncryptedError);
    const read = await readXlsInto(Workbook.create(), data("excel-features-enc.xls"), undefined, {
      password: "secret"
    });
    expect(Cell.getValue(Workbook.getWorksheet(read, "Data")!, "A1")).toBe("Text");
    expect(ConditionalFormatting.list(Workbook.getWorksheet(read, "Data")!)).toHaveLength(3);
  });

  it("reads the 1904 date system", async () => {
    const source = await readSource(buildDate1904Workbook);
    const read = await readXlsInto(Workbook.create(), data("excel-date1904.xls"), undefined, {});
    expect(Workbook.getModel(read).properties.date1904).toBe(true);
    const ws = Workbook.getWorksheet(read, "Dates")!;
    expect(Cell.getValue(ws, "A1")).toEqual(
      Cell.getValue(Workbook.getWorksheet(source, "Dates")!, "A1")
    );
    expect(Cell.getValue(ws, "A2")).toBe(1);
  });

  describe("excel-extras.xls", () => {
    const read = () => readXlsInto(Workbook.create(), data("excel-extras.xls"), undefined, {});

    it("reads a picture whose BLIP store runs on in Continue records", async () => {
      const wb = await read();
      const [picture] = Image.list(Workbook.getWorksheet(wb, "Extras")!);
      const model = Image.getModel(picture!) as { imageId: string | number };
      const media = (Workbook.getModel(wb).media as { buffer?: Uint8Array }[])[
        Number(model.imageId)
      ];
      expect(media?.buffer && pngContent(media.buffer)).toEqual(pngContent(largePng()));
    });

    it("reads a note longer than one Continue record, with its formatting", async () => {
      const ws = Workbook.getWorksheet(await read(), "Extras")!;
      expect(Cell.getNote(ws, "E2")).toMatchObject({
        texts: [
          { text: LONG_NOTE.texts[0]!.text, font: { bold: true } },
          { text: LONG_NOTE.texts[1]!.text },
          { text: LONG_NOTE.texts[2]!.text, font: { italic: true } }
        ]
      });
    });

    it("anchors a validation over several ranges at their bounding box's top-left, as Excel does", async () => {
      // Excel stores `B5>0` over `C5:C9 A1:A3` as a `PtgRefN` of +4 rows, +1 column and shows it as `B5>0` in A1 and
      // `D9>0` in C5: the anchor is A1, the bounding box's top-left — not C5, the first range's, which is
      // LibreOffice's rule. The model holds the rule per range, each with its formula as its own top-left sees it,
      // which is what the XLSX reader gives for Excel's XLSX of the same workbook.
      const ws = Workbook.getWorksheet(await read(), "Extras")!;
      expect(DataValidation.find(ws, "C5")).toMatchObject({ type: "custom", formulae: ["D9>0"] });
      expect(DataValidation.find(ws, "A1")).toMatchObject({ type: "custom", formulae: ["B5>0"] });
    });

    it("reads a colour scale whose threshold is a formula", async () => {
      // `cfvoType` 7 ([MS-XLS] 2.5.33), and `$A$1` unqualified although BIFF8 stores it as `PtgRef3d` — Excel's XLSX
      // of the same rule holds `<cfvo type="formula" val="$A$1"/>`.
      const actual = ConditionalFormatting.list(Workbook.getWorksheet(await read(), "Extras")!);
      expect(actual).toEqual([
        {
          ref: "B1:B10",
          rules: [
            {
              type: "colorScale",
              priority: 1,
              cfvo: [{ type: "formula", value: "$A$1" }, { type: "max" }],
              color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
            }
          ]
        }
      ]);
    });
  });
});
