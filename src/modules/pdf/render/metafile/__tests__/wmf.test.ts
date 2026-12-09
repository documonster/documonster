import type {
  MetafileImageMark,
  MetafilePathMark,
  MetafileTextMark
} from "@pdf/render/metafile/picture";
import { readWmf } from "@pdf/render/metafile/wmf";
import { describe, expect, it } from "vitest";

import { bytes, dib, metaRecord, wmf } from "./builders";

// Functions.
const CREATEBRUSHINDIRECT = 0x02fc;
const CREATEPENINDIRECT = 0x02fa;
const SELECTOBJECT = 0x012d;
const DELETEOBJECT = 0x01f0;
const RECTANGLE = 0x041b;
const POLYGON = 0x0324;
const SETWINDOWORG = 0x020b;
const SETWINDOWEXT = 0x020c;
const SETMAPMODE = 0x0103;
const CREATEFONTINDIRECT = 0x02fb;
const EXTTEXTOUT = 0x0a32;
const SETBKMODE = 0x0102;
const DIBSTRETCHBLT = 0x0b41;

const colour = (value: number): Uint8Array => bytes(value);

function points(mark: MetafilePathMark): number[][] {
  return mark.commands.flatMap(command => (command.op === "close" ? [] : [[command.x, command.y]]));
}

describe("readWmf", () => {
  it("is a picture of its placeable header's box", () => {
    expect(readWmf(wmf([], [100, 200, 600, 400]))!.bounds).toEqual({
      x: 100,
      y: 200,
      width: 500,
      height: 200
    });
    expect(readWmf(new Uint8Array(30))).toBeUndefined();
  });

  it("keeps its objects in the lowest free slot of the table", () => {
    // Brush 0 (red), brush 1 (green); delete 0, and the next brush (blue) takes slot 0.
    const picture = readWmf(
      wmf([
        metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0x0000ff), ["u16", 0]),
        metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0x00ff00), ["u16", 0]),
        metaRecord(DELETEOBJECT, 0),
        metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0xff0000), ["u16", 0]),
        metaRecord(SELECTOBJECT, 0),
        // The parameters are bottom, right, top, left.
        metaRecord(RECTANGLE, 50, 60, 10, 20)
      ])
    )!;
    const mark = picture.marks[0] as MetafilePathMark;
    expect(mark.fill?.color).toEqual({ r: 0, g: 0, b: 1 });
    expect(points(mark)).toEqual([
      [20, 10],
      [60, 10],
      [60, 50],
      [20, 50]
    ]);
  });

  it("maps the window it sets onto its box", () => {
    // A box of 0–100, a window of 0–1000: logical units shrink tenfold.
    const picture = readWmf(
      wmf(
        [
          metaRecord(SETMAPMODE, 8),
          metaRecord(SETWINDOWORG, 0, 0),
          metaRecord(SETWINDOWEXT, 1000, 1000),
          metaRecord(CREATEPENINDIRECT, ["u16", 0], ["i16", 0], ["i16", 0], colour(0)),
          metaRecord(SELECTOBJECT, 0),
          metaRecord(POLYGON, 3, 0, 0, 1000, 0, 0, 500)
        ],
        [0, 0, 100, 100]
      )
    )!;
    expect(points(picture.marks[0] as MetafilePathMark)).toEqual([
      [0, 0],
      [100, 0],
      [0, 50]
    ]);
  });

  it("decodes ANSI text in its font's character set, with its advances", () => {
    // CreateFontIndirect: height −40, Cyrillic (204), "Arial".
    const font = metaRecord(
      CREATEFONTINDIRECT,
      -40,
      0,
      0,
      0,
      400,
      bytes(
        ["u8", 0],
        ["u8", 0],
        ["u8", 0],
        ["u8", 204],
        ["u8", 0],
        ["u8", 0],
        ["u8", 0],
        ["u8", 0]
      ),
      new TextEncoder().encode("Arial\0")
    );
    // "Да" in windows-1251, at (10, 90), with advances 30 and 25.
    const text = metaRecord(
      EXTTEXTOUT,
      90,
      10,
      2,
      ["u16", 0],
      bytes(["u8", 0xc4], ["u8", 0xe0]),
      30,
      25
    );
    const picture = readWmf(
      wmf([font, metaRecord(SELECTOBJECT, 0), metaRecord(SETBKMODE, 1), text])
    )!;
    const mark = picture.marks[0] as MetafileTextMark;
    expect(mark).toMatchObject({
      kind: "text",
      text: "Да",
      size: 40,
      family: "Arial",
      advances: [0, 30]
    });
  });

  it("adds a double-byte character's two advances up, as one", () => {
    // Shift_JIS (128): "日" is two bytes (0x93 0xfa), "A" one; an advance for each byte.
    const font = metaRecord(
      CREATEFONTINDIRECT,
      -40,
      0,
      0,
      0,
      400,
      bytes(
        ["u8", 0],
        ["u8", 0],
        ["u8", 0],
        ["u8", 128],
        ["u8", 0],
        ["u8", 0],
        ["u8", 0],
        ["u8", 0]
      ),
      new TextEncoder().encode("Arial\0")
    );
    const text = metaRecord(
      EXTTEXTOUT,
      90,
      10,
      3,
      ["u16", 0],
      bytes(["u8", 0x93], ["u8", 0xfa], ["u8", 0x41], ["u8", 0]),
      20,
      20,
      15
    );
    const mark = readWmf(wmf([font, metaRecord(SELECTOBJECT, 0), metaRecord(SETBKMODE, 1), text]))!
      .marks[0] as MetafileTextMark;
    expect(mark).toMatchObject({ text: "日A", advances: [0, 40] });
  });

  it("stretches a DIB over its destination", () => {
    const bitmap = dib(1, 1, () => [10, 20, 30]);
    // DIBStretchBlt: rop, source height, width, y, x, destination height, width, y, x, the DIB.
    const picture = readWmf(
      wmf([metaRecord(DIBSTRETCHBLT, bytes(0x00cc0020), 1, 1, 0, 0, 40, 80, 5, 7, bitmap)])
    )!;
    const image = picture.marks[0] as MetafileImageMark;
    expect(Array.from(image.rgba)).toEqual([10, 20, 30, 255]);
    expect(image.transform).toEqual({ a: 80, b: 0, c: 0, d: 40, e: 7, f: 5 });
  });

  it("is as big as what it draws when it says nothing of its size", () => {
    // No placeable header and no window: the box round the rectangle it draws.
    const records = bytes(
      metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0), ["u16", 0]),
      metaRecord(SELECTOBJECT, 0),
      metaRecord(RECTANGLE, 50, 60, 10, 20),
      metaRecord(0)
    );
    const header = bytes(
      ["u16", 1],
      ["u16", 9],
      ["u16", 0x300],
      9 + records.length / 2,
      ["u16", 1],
      0,
      ["u16", 0]
    );
    expect(readWmf(bytes(header, records))!.bounds).toEqual({
      x: 20,
      y: 10,
      width: 40,
      height: 40
    });
  });

  it("reads a region's scans where [MS-WMF] puts them", () => {
    // nextInChain, objectType 6, objectCount, regionSize, scanCount 1, maxScan, bounds; one scan: two x values,
    // rows 10–30, columns 20–60, then the count again.
    const region = metaRecord(
      0x06ff,
      ["u16", 0],
      ["u16", 6],
      ["u16", 0],
      ["u16", 0],
      ["u16", 34],
      ["u16", 1],
      ["u16", 2],
      ["i16", 20],
      ["i16", 10],
      ["i16", 60],
      ["i16", 30],
      ["u16", 2],
      ["i16", 10],
      ["i16", 30],
      ["i16", 20],
      ["i16", 60],
      ["u16", 2]
    );
    const picture = readWmf(
      wmf([
        metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0x0000ff), ["u16", 0]),
        region,
        // FillRegion: the region (slot 1), the brush (slot 0).
        metaRecord(0x0228, 1, 0)
      ])
    )!;
    const mark = picture.marks[0] as MetafilePathMark;
    expect(mark.fill?.color).toEqual({ r: 1, g: 0, b: 0 });
    expect(points(mark)).toEqual([
      [20, 10],
      [60, 10],
      [60, 30],
      [20, 30]
    ]);
  });

  it("reads no more polygons, nor points, than a PolyPolygon record has room for", () => {
    // 65,535 polygons said, of 65,535 points each, in a record of one polygon of three points.
    const picture = readWmf(
      wmf([
        metaRecord(CREATEBRUSHINDIRECT, ["u16", 0], colour(0), ["u16", 0]),
        metaRecord(SELECTOBJECT, 0),
        metaRecord(0x0538, ["u16", 0xffff], ["u16", 0xffff], 0, 0, 10, 0, 0, 10)
      ])
    )!;
    const commands = picture.marks.flatMap(mark => (mark as MetafilePathMark).commands);
    expect(commands.length).toBeLessThan(10);
  });

  it("copies the bits SetDIBitsToDevice gives, whatever its first words hold", () => {
    // SetDIBitsToDevice: colour usage, scan count, start scan, ySrc, xSrc, height, width, yDest, xDest, the DIB.
    const picture = readWmf(
      wmf([
        metaRecord(
          0x0d33,
          ["u16", 0],
          ["u16", 1],
          0,
          0,
          0,
          1,
          1,
          5,
          5,
          dib(1, 1, () => [255, 0, 0])
        )
      ])
    )!;
    expect(picture.skipped).toEqual([]);
    expect(picture.marks.map(mark => mark.kind)).toEqual(["image"]);
  });
});
