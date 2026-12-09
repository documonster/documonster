import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { decodePngPixels, isPng } from "@archive/png-decode";
import { registerWorkbookImage } from "@excel/core/workbook-core";
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { Column, Image, Row, Workbook } from "@excel/index";
import type { ImageData } from "@excel/types";
import { largePng } from "@excel/xls/__tests__/read/excel-source";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

/**
 * The workbook `written-pictures.excel.xlsx` is Excel 16's reading of, written as `.xls` by this library: a PNG placed
 * twice (by its corners, and by a size in pixels), a GIF, an EMF, a WMF and a linked picture, around a wider column and
 * a taller row.
 */
function picturesWorkbook(): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "P");
  Column.setWidth(ws, "C", 20);
  Row.setHeight(ws, 3, 40);
  const png = Image.add(wb, { buffer: largePng(), extension: "png" });
  const gif = Image.add(wb, { buffer: data("picture.gif"), extension: "gif" });
  const emf = registerWorkbookImage(wb, {
    buffer: data("picture.emf"),
    extension: "emf"
  } as unknown as ImageData);
  const wmf = registerWorkbookImage(wb, {
    buffer: data("picture.wmf"),
    extension: "wmf"
  } as unknown as ImageData);
  const link = registerWorkbookImage(wb, { link: "https://example.com/a.png", extension: "png" });
  Image.place(ws, png, { tl: { col: 1, row: 1 }, br: { col: 2.5, row: 3.5 } });
  Image.place(ws, png, {
    tl: { col: 4, row: 1 },
    ext: { width: 96, height: 48 },
    editAs: "oneCell"
  });
  Image.place(ws, gif, { tl: { col: 6, row: 1 }, br: { col: 7, row: 3 }, editAs: "absolute" });
  Image.place(ws, emf, { tl: { col: 1, row: 6 }, br: { col: 3, row: 9 } });
  Image.place(ws, wmf, { tl: { col: 4, row: 6 }, br: { col: 6, row: 9 } });
  Image.place(ws, link, { tl: { col: 7, row: 6 }, br: { col: 8, row: 8 } });
  return wb;
}

/** Each picture: its image's bytes (or link), the cells its corners are in, and how it moves with them. */
async function pictures(bytes: Uint8Array): Promise<unknown[]> {
  const wb = await Workbook.read(bytes);
  return Image.list(Workbook.getWorksheet(wb, "P")!).map(placement => {
    const model = Image.getModel(placement) as unknown as {
      imageId: number;
      range: {
        tl: { nativeCol: number; nativeRow: number };
        br: { nativeCol: number; nativeRow: number };
        editAs?: string;
      };
    };
    const medium = wb.media[model.imageId]!;
    return {
      // A PNG by its pixels: its compressed bytes are the runtime's DEFLATE, and Bun's are not Node's.
      image:
        medium.buffer === undefined
          ? medium.link
          : isPng(medium.buffer)
            ? decodePngPixels(medium.buffer)
            : Array.from(medium.buffer),
      cells: [
        model.range.tl.nativeCol,
        model.range.tl.nativeRow,
        model.range.br.nativeCol,
        model.range.br.nativeRow
      ],
      editAs: model.range.editAs ?? "twoCell"
    };
  });
}

describe("pictures written to .xls", () => {
  it("are what Excel 16 reads from the file: the images, their cells, how they move", async () => {
    const written = await Workbook.toBuffer(picturesWorkbook(), { format: "xls" });
    // A GIF has no BLIP and is written as the PNG of its frame, as Excel saves one; Excel names the WMF `.emf`.
    expect(await pictures(written)).toEqual(await pictures(data("written-pictures.excel.xlsx")));
  });

  it("place a corner by its EMU offset into the column, as the reader reads it back", async () => {
    const written = await Workbook.read(
      await Workbook.toBuffer(picturesWorkbook(), { format: "xls" })
    );
    const first = Image.getModel(
      Image.list(Workbook.getWorksheet(written, "P")!)[0]!
    ) as unknown as {
      range: { br: { nativeColOff: number; nativeRowOff: number } };
    };
    // Half of column C (20 characters, 140 pixels) and of row 4 (15 points, 20 pixels).
    expect(first.range.br).toMatchObject({ nativeColOff: 70 * 9525, nativeRowOff: 10 * 9525 });
  });

  it("carry a picture's hyperlink and screen tip, out of the workbook or into it, as Excel reads them", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "P");
    const id = Image.add(wb, { buffer: largePng(), extension: "png" });
    Image.place(ws, id, {
      tl: { col: 1, row: 1 },
      br: { col: 3, row: 4 },
      hyperlinks: { hyperlink: "https://example.com/page", tooltip: "Go there" }
    });
    Image.place(ws, id, {
      tl: { col: 5, row: 1 },
      br: { col: 7, row: 4 },
      hyperlinks: { hyperlink: "#'P'!D10" }
    });
    const links = async (bytes: Uint8Array): Promise<unknown> =>
      Image.list(Workbook.getWorksheet(await Workbook.read(bytes), "P")!).map(
        placement => (Image.getModel(placement) as { hyperlinks?: unknown }).hyperlinks
      );
    // `written-picture-links.excel.xlsx` is Excel 16 reading the `.xls` this writes.
    expect(await links(await Workbook.toBuffer(wb, { format: "xls" }))).toEqual(
      await links(data("written-picture-links.excel.xlsx"))
    );
  });

  it("report a background picture that cannot become a bitmap", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "P");
    const emf = registerWorkbookImage(wb, {
      buffer: data("picture.emf"),
      extension: "emf"
    } as unknown as ImageData);
    Image.setBackground(ws, emf);
    const error = await Workbook.toBuffer(wb, { format: "xls" }).catch(caught => caught);
    expect(error).toBeInstanceOf(ExcelUnsupportedFeatureError);
    expect((error as ExcelUnsupportedFeatureError).items).toEqual([
      "P: background image in emf format, which this writer cannot turn into a bitmap"
    ]);
  });
});
