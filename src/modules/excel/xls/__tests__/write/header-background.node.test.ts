import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { readCfb, writeCfb } from "@archive/cfb/cfb";
import { encodePng } from "@archive/png";
import { decodePngPixels } from "@archive/png-decode";
import { getImage } from "@excel/core/workbook-core";
import { HeaderFooterImage, Image, Workbook, Worksheet } from "@excel/index";
import { largePng } from "@excel/xls/__tests__/read/excel-source";
import { iterateBiffRecords } from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";
import { concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

/** The 7×5 PNG with graded alpha that `excel-backgrounds.xls` has as its first sheet's background. */
function alphaPng(): Uint8Array {
  const [width, height] = [7, 5];
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const at = (y * width + x) * 4;
      rgba.set([x * 36, y * 60, 200, (x * 40 + y * 10) & 255], at);
    }
  }
  return encodePng(rgba, width, height);
}

/** Each sheet's `BkHim` payload, its `Continue`s joined. */
function backgroundRecords(xls: Uint8Array): Uint8Array[] {
  const book = readCfb(xls).find(entry => /^workbook$/i.test(entry.name))!;
  const found: Uint8Array[] = [];
  for (const record of iterateBiffRecords(book.data, "test")) {
    if (record.id === BiffId.BkHim) {
      found.push(concatUint8Arrays([...record.fragments]));
    }
  }
  return found;
}

function headerImages(workbook: ReturnType<typeof Workbook.create>) {
  const [sheet] = Workbook.getWorksheets(workbook);
  return (Worksheet.getModel(sheet!).media as { type: string }[])
    .filter(medium => medium.type === "headerImage")
    .map(medium => {
      const { position, applyTo, headerWidth, headerHeight } = medium as {
        position?: string;
        applyTo?: string;
        headerWidth?: number;
        headerHeight?: number;
      };
      return { position, applyTo: applyTo ?? "odd", headerWidth, headerHeight };
    });
}

describe("header and footer pictures in .xls", () => {
  it("reads Excel's, by section and pages, with their size and image", async () => {
    const workbook = await Workbook.read(data("excel-header-pictures.xls"));
    expect(headerImages(workbook)).toEqual([
      { position: "CH", applyTo: "odd", headerWidth: 30, headerHeight: 20 },
      { position: "LH", applyTo: "even", headerWidth: 31, headerHeight: 21 },
      // Excel keeps a whole number of points: the source's 32.5 became 33.
      { position: "RF", applyTo: "first", headerWidth: 33, headerHeight: 22 }
    ]);
    // By its pixels: the PNG's compressed bytes are the runtime's DEFLATE, and Bun's are not Node's.
    expect(decodePngPixels(getImage(workbook, 0)!.buffer!)).toEqual(decodePngPixels(largePng()));
  });

  it("writes them as Excel reads them back", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    const png = Image.add(workbook, { buffer: largePng(), extension: "png" });
    HeaderFooterImage.set(sheet, { imageId: png, position: "CH", width: 30, height: 20 });
    HeaderFooterImage.set(sheet, {
      imageId: png,
      position: "LH",
      width: 31,
      height: 21,
      applyTo: "even"
    });
    HeaderFooterImage.set(sheet, {
      imageId: png,
      position: "RF",
      width: 32,
      height: 22,
      applyTo: "first"
    });
    const back = await Workbook.read(await Workbook.toBuffer(workbook, { format: "xls" }));
    const excel = await Workbook.read(data("written-header-pictures.excel.xlsx"));
    // Giving the sheet different even and first pages copied the centre picture onto them, as their header text was.
    expect(headerImages(back)).toEqual(headerImages(excel));
    expect(headerImages(back).map(image => `${image.position}:${image.applyTo}`)).toEqual([
      "CH:odd",
      "CH:even",
      "LH:even",
      "CH:first",
      "RF:first"
    ]);
    expect(getImage(back, 0)?.buffer).toEqual(largePng());
  });

  it("cuts a long drawing into records each saying what it holds, and reads a continuation that does not say", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    const png = Image.add(workbook, { buffer: largePng(), extension: "png" });
    HeaderFooterImage.set(sheet, { imageId: png, position: "CH", width: 30, height: 20 });
    const entries = readCfb(await Workbook.toBuffer(workbook, { format: "xls" }));
    const book = entries.find(entry => /^workbook$/i.test(entry.name))!;
    const pictures = [...iterateBiffRecords(book.data, "test")].filter(
      record => record.id === BiffId.HFPicture
    );
    // The drawing group, past one record's 8,224 bytes, then the sheet's drawing.
    expect(pictures.map(record => record.fragments[0]![12])).toEqual([0x02, 0x06, 0x06, 0x01]);
    // A continuing record that says only `fContinue` holds more of what the one before it did: the whole picture
    // is read back, not the part in the first record.
    for (const record of pictures.filter(entry => entry.fragments[0]![12] === 0x06)) {
      book.data[record.offset + 4 + 12] = 0x04;
    }
    const back = await Workbook.read(writeCfb(entries));
    const [image] = HeaderFooterImage.list(Workbook.getWorksheets(back)[0]!);
    expect(getImage(back, image!.imageId)?.buffer).toEqual(largePng());
  });
});

describe("sheet backgrounds in .xls", () => {
  it("reads Excel's bitmaps as PNGs, transparency flattened onto black", async () => {
    const workbook = await Workbook.read(data("excel-backgrounds.xls"));
    const [first] = Workbook.getWorksheets(workbook);
    const background = (
      Worksheet.getModel(first!).media as { type: string; imageId: string }[]
    ).find(medium => medium.type === "background")!;
    const read = decodePngPixels(getImage(workbook, Number(background.imageId))!.buffer!);
    const source = decodePngPixels(alphaPng());
    expect([read.width, read.height]).toEqual([7, 5]);
    for (let at = 0; at < source.rgba.length; at += 4) {
      const alpha = source.rgba[at + 3]!;
      expect(Array.from(read.rgba.subarray(at, at + 4))).toEqual([
        ...Array.from(source.rgba.subarray(at, at + 3), value => Math.round((value * alpha) / 255)),
        255
      ]);
    }
  });

  it("writes PNG, JPEG and GIF backgrounds as the bitmaps Excel writes", async () => {
    const workbook = Workbook.create();
    const images: [string, Uint8Array, "png" | "jpeg" | "gif"][] = [
      ["alpha", alphaPng(), "png"],
      ["jpeg", data("background.jpg"), "jpeg"],
      ["gif", data("background.gif"), "gif"]
    ];
    for (const [name, buffer, extension] of images) {
      const sheet = Workbook.addWorksheet(workbook, name);
      Image.setBackground(sheet, Image.add(workbook, { buffer, extension }));
    }
    const written = backgroundRecords(await Workbook.toBuffer(workbook, { format: "xls" }));
    const excel = backgroundRecords(data("excel-backgrounds.xls"));
    expect(written).toHaveLength(3);
    expect(written[0]).toEqual(excel[0]);
    expect(written[2]).toEqual(excel[2]);
    // A JPEG decodes to slightly different pixels in each decoder (this one is libjpeg's; Excel's is the system's).
    expect(written[1]!.length).toBe(excel[1]!.length);
    expect(written[1]!.subarray(0, 20)).toEqual(excel[1]!.subarray(0, 20));
    const largest = Math.max(
      ...Array.from(written[1]!.subarray(20), (value, index) =>
        Math.abs(value - excel[1]![20 + index]!)
      )
    );
    expect(largest).toBeLessThanOrEqual(4);
  });

  it("carries a background longer than a record in Continue records, and reads it back whole", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Image.setBackground(sheet, Image.add(workbook, { buffer: largePng(), extension: "png" }));
    const xls = await Workbook.toBuffer(workbook, { format: "xls" });
    const book = readCfb(xls).find(entry => /^workbook$/i.test(entry.name))!;
    const record = [...iterateBiffRecords(book.data, "test")].find(r => r.id === BiffId.BkHim)!;
    // 96 × 96 pixels of 24 bits are 27,648 bytes, over the 8,224 one record holds.
    expect(record.fragments.length).toBeGreaterThan(1);
    const back = await Workbook.read(xls);
    const background = (
      Worksheet.getModel(Workbook.getWorksheets(back)[0]!).media as {
        type: string;
        imageId: string;
      }[]
    ).find(medium => medium.type === "background")!;
    expect(decodePngPixels(getImage(back, Number(background.imageId))!.buffer!)).toEqual(
      decodePngPixels(largePng())
    );
  });

  it("is what Excel reads back from the .xls this writes", async () => {
    const excel = await Workbook.read(data("written-backgrounds.excel.xlsx"));
    const ours = await Workbook.read(data("excel-backgrounds.xls"));
    const pixels = (workbook: ReturnType<typeof Workbook.create>, index: number) => {
      const sheet = Workbook.getWorksheets(workbook)[index]!;
      const background = (
        Worksheet.getModel(sheet).media as { type: string; imageId: string }[]
      ).find(medium => medium.type === "background")!;
      return decodePngPixels(getImage(workbook, Number(background.imageId))!.buffer!);
    };
    expect(pixels(excel, 0)).toEqual(pixels(ours, 0));
    expect(pixels(excel, 2)).toEqual(pixels(ours, 2));
  });
});
