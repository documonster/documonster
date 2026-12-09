import { registerWorkbookImage } from "@excel/core/workbook-core";
import { Cell, Image, Workbook } from "@excel/index";
import type { ImageData } from "@excel/types";
import { excelToPdf } from "@pdf/excel-bridge";
import { Pdf } from "@pdf/index";
import { emf, emr } from "@pdf/render/metafile/__tests__/builders";
import { describe, expect, it } from "vitest";

import { decompressPdfContent, TINY_PNG } from "./test-helpers";

describe("images in a PDF page", () => {
  it("embeds a GIF's first frame as a PNG, as a page takes no GIF", async () => {
    // A 1×1 GIF89a of one red pixel.
    const gif = Uint8Array.from([
      0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0xff, 0, 0, 0, 0, 0, 0x2c, 0, 0,
      0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 0x01, 0, 0x3b
    ]);
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Pictures");
    Cell.setValue(ws, "A1", "x");
    Image.place(ws, Image.add(wb, { buffer: gif, extension: "gif" }), {
      tl: { col: 1, row: 1 },
      br: { col: 2, row: 2 }
    });
    const warnings: string[] = [];
    const pdf = await excelToPdf(wb, { onWarning: message => warnings.push(message) });
    expect(warnings).toEqual([]);
    expect(new TextDecoder("latin1").decode(pdf)).toContain("/Subtype /Image");
  });
});

describe("TIFF and BMP pictures on a PDF page", () => {
  it("embeds them as PNGs, decoded to their pixels", async () => {
    // A 1×1 uncompressed little-endian RGB TIFF of one blue pixel, and a 1×1 24-bit BMP of one green one.
    const entries = [
      [256, 3, 1, 1],
      [257, 3, 1, 1],
      [258, 3, 1, 8],
      [259, 3, 1, 1],
      [262, 3, 1, 2],
      [273, 4, 1, 8 + 2 + 9 * 12 + 4],
      [277, 3, 1, 3],
      [278, 3, 1, 1],
      [279, 4, 1, 3]
    ];
    const tiff = new Uint8Array(8 + 2 + entries.length * 12 + 4 + 3);
    const view = new DataView(tiff.buffer);
    tiff.set([0x49, 0x49, 42, 0]);
    view.setUint32(4, 8, true);
    view.setUint16(8, entries.length, true);
    entries.forEach(([tag, type, count, value], index) => {
      const at = 10 + index * 12;
      view.setUint16(at, tag!, true);
      view.setUint16(at + 2, type!, true);
      view.setUint32(at + 4, count!, true);
      if (type === 3) {
        view.setUint16(at + 8, value!, true);
      } else {
        view.setUint32(at + 8, value!, true);
      }
    });
    tiff.set([0, 0, 255], tiff.length - 3);
    const bmp = Uint8Array.from([
      0x42, 0x4d, 58, 0, 0, 0, 0, 0, 0, 0, 54, 0, 0, 0, 40, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0,
      24, 0, 0, 0, 0, 0, 4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 0, 0
    ]);
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Pictures");
    Cell.setValue(ws, "A1", "x");
    for (const [index, [buffer, extension]] of (
      [
        [tiff, "tiff"],
        [bmp, "bmp"]
      ] as const
    ).entries()) {
      const id = registerWorkbookImage(wb, { buffer, extension } as unknown as ImageData);
      Image.place(ws, id, {
        tl: { col: 1 + index * 2, row: 1 },
        br: { col: 2 + index * 2, row: 2 }
      });
    }
    const warnings: string[] = [];
    const pdf = await excelToPdf(wb, { onWarning: message => warnings.push(message) });
    expect(warnings).toEqual([]);
    expect(new TextDecoder("latin1").decode(pdf).match(/\/Subtype \/Image/g)).toHaveLength(2);
  });
});

describe("metafile pictures on a PDF page", () => {
  /** An EMF of a red rectangle with a blue outline, filling its frame. */
  const picture = emf([
    emr(38, 1, 0, 2, 0, 0xff0000),
    emr(39, 2, 0, 0x0000ff, 0),
    emr(37, 1),
    emr(37, 2),
    emr(43, 0, 0, 100, 100)
  ]);
  const content = (pdf: Uint8Array): string =>
    new TextDecoder("latin1").decode(pdf) + decompressPdfContent(pdf);

  it("draws an EMF as vectors, stretched over its anchor, with nothing to warn of", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Pictures");
    Cell.setValue(ws, "A1", "x");
    const id = registerWorkbookImage(wb, {
      buffer: picture,
      extension: "emf"
    } as unknown as ImageData);
    Image.place(ws, id, { tl: { col: 1, row: 1 }, br: { col: 3, row: 4 } });
    const warnings: string[] = [];
    const pdf = await excelToPdf(wb, {
      onWarning: message => warnings.push(message),
      compress: false
    } as never);
    expect(warnings).toEqual([]);
    // No image XObject: the fill and the stroke are the page's own operators.
    expect(content(pdf)).not.toContain("/Subtype /Image");
    expect(content(pdf)).toContain("1 0 0 rg");
    expect(content(pdf)).toContain("0 0 1 RG");
  });

  it("draws one through the builder's drawImage too", async () => {
    const builder = new Pdf.Builder();
    builder
      .addPage({ width: 200, height: 200 })
      .drawImage({ data: picture, format: "emf", x: 0, y: 0, width: 200, height: 200 });
    const pdf = content(await builder.toBuffer());
    expect(pdf).toContain("1 0 0 rg");
    // The frame is the picture: its corners land on the box's.
    expect(pdf).toMatch(/0 200 m\s+200 200 l\s+200 0 l\s+0 0 l/);
  });
});

describe("an image a PDF page cannot draw", () => {
  it("is left out and said to be, not dropped quietly", async () => {
    // Four bytes labelled a metafile, which no metafile reader reads, beside a PNG that is drawn.
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Pictures");
    Cell.setValue(ws, "A1", "x");
    const emf = registerWorkbookImage(wb, {
      buffer: Uint8Array.of(1, 0, 0, 0),
      extension: "emf"
    } as unknown as ImageData);
    Image.place(ws, emf, { tl: { col: 1, row: 1 }, br: { col: 3, row: 4 } });
    const png = Image.add(wb, { buffer: TINY_PNG, extension: "png" });
    Image.place(ws, png, { tl: { col: 4, row: 1 }, br: { col: 5, row: 2 } });
    const warnings: string[] = [];
    await excelToPdf(wb, { onWarning: message => warnings.push(message) });
    expect(warnings).toEqual([
      "Pictures: image in emf format whose data does not decode, left out"
    ]);
  });

  it("says which: a format with no form on a page, or data that does not decode", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Pictures");
    Cell.setValue(ws, "A1", "x");
    for (const [extension, col] of [
      ["pict", 1],
      ["png", 4]
    ] as const) {
      const id = registerWorkbookImage(wb, {
        buffer: Uint8Array.of(1, 2, 3, 4),
        extension
      } as unknown as ImageData);
      Image.place(ws, id, { tl: { col, row: 1 }, br: { col: col + 2, row: 4 } });
    }
    const warnings: string[] = [];
    await excelToPdf(wb, { onWarning: message => warnings.push(message) });
    expect(warnings).toEqual([
      "Pictures: image in pict format, which a PDF page cannot draw, left out",
      "Pictures: image in png format whose data does not decode, left out"
    ]);
  });
});
