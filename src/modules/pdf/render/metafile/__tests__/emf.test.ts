import { readEmf } from "@pdf/render/metafile/emf";
import type {
  MetafileImageMark,
  MetafilePathMark,
  MetafileTextMark
} from "@pdf/render/metafile/picture";
import { describe, expect, it } from "vitest";

import { bytes, dib, emf, emfPlus, emr, plus, plusEof, plusHeader, utf16 } from "./builders";

// Record types.
const SETMAPMODE = 17;
const SETWINDOWEXTEX = 9;
const SETVIEWPORTEXTEX = 11;
const SETWINDOWORGEX = 10;
const CREATEPEN = 38;
const CREATEBRUSHINDIRECT = 39;
const SELECTOBJECT = 37;
const RECTANGLE = 43;
const SAVEDC = 33;
const RESTOREDC = 34;
const INTERSECTCLIPRECT = 30;
const EXCLUDECLIPRECT = 29;
const MODIFYWORLDTRANSFORM = 36;
const SETTEXTALIGN = 22;
const EXTCREATEFONTINDIRECTW = 82;
const EXTTEXTOUTW = 84;
const STRETCHDIBITS = 81;
const BITBLT = 76;
const ARC = 45;
const SETARCDIRECTION = 57;
const ANGLEARC = 41;
const POLYGON16 = 86;
const SETPOLYFILLMODE = 19;

const rect = (left: number, top: number, right: number, bottom: number): number[] => [
  left,
  top,
  right,
  bottom
];

function paths(data: Uint8Array): MetafilePathMark[] {
  return readEmf(data)!.marks.filter((mark): mark is MetafilePathMark => mark.kind === "path");
}

/** The points a path passes through, rounded to a hundredth. */
function points(mark: MetafilePathMark): number[][] {
  return mark.commands.flatMap(command =>
    command.op === "close"
      ? []
      : [[Math.round(command.x * 100) / 100, Math.round(command.y * 100) / 100]]
  );
}

describe("readEmf", () => {
  it("is a picture of its frame, in the reference device's pixels", () => {
    // A frame of 0.01 mm on a device of ten pixels a millimetre: 2000 × 1000 is 200 × 100 pixels from (100, 50).
    const picture = readEmf(emf([], { frame: [1000, 500, 3000, 1500] }))!;
    expect(picture.bounds).toEqual({ x: 100, y: 50, width: 200, height: 100 });
    expect(readEmf(new Uint8Array(100))).toBeUndefined();
  });

  it("fills with the brush and strokes with the pen", () => {
    const picture = emf([
      emr(CREATEPEN, 1, 0, 4, 0, 0x0000ff),
      emr(CREATEBRUSHINDIRECT, 2, 0, 0x00ff00, 0),
      emr(SELECTOBJECT, 1),
      emr(SELECTOBJECT, 2),
      emr(RECTANGLE, ...rect(10, 20, 110, 70))
    ]);
    const [mark] = paths(picture);
    expect(points(mark!)).toEqual([
      [10, 20],
      [110, 20],
      [110, 70],
      [10, 70]
    ]);
    expect(mark!.fill).toEqual({ color: { r: 0, g: 1, b: 0 }, rule: "evenodd" });
    expect(mark!.stroke).toMatchObject({
      color: { r: 1, g: 0, b: 0 },
      width: 4,
      cap: "round",
      join: "round"
    });
  });

  it("maps logical units through the window and viewport, and draws no null pen or brush", () => {
    const picture = emf([
      emr(SETMAPMODE, 8),
      emr(SETWINDOWORGEX, 100, 100),
      emr(SETWINDOWEXTEX, 1000, 1000),
      emr(SETVIEWPORTEXTEX, 500, -250),
      // The stock null pen, the stock black brush.
      emr(SELECTOBJECT, 0x80000008),
      emr(SELECTOBJECT, 0x80000004),
      emr(RECTANGLE, ...rect(100, 100, 300, 500))
    ]);
    const [mark] = paths(picture);
    // x: (x − 100) · 0.5; y: (y − 100) · −0.25.
    expect(points(mark!)).toEqual([
      [0, 0],
      [100, 0],
      [100, -100],
      [0, -100]
    ]);
    expect(mark!.stroke).toBeUndefined();
    expect(mark!.fill?.color).toEqual({ r: 0, g: 0, b: 0 });
  });

  it("intersects and excludes clip rectangles, and RestoreDC puts the state back", () => {
    const picture = emf([
      emr(SAVEDC),
      emr(INTERSECTCLIPRECT, ...rect(0, 0, 50, 50)),
      emr(EXCLUDECLIPRECT, ...rect(10, 10, 20, 20)),
      emr(RECTANGLE, ...rect(0, 0, 100, 100)),
      emr(RESTOREDC, -1),
      emr(RECTANGLE, ...rect(0, 0, 100, 100))
    ]);
    const [clipped, free] = paths(picture);
    expect(clipped!.clip).toHaveLength(2);
    expect(clipped!.clip[0]!.rule).toBe("nonzero");
    // The exclusion is the rectangle cut out of everywhere, filled even-odd.
    expect(clipped!.clip[1]!.rule).toBe("evenodd");
    expect(free!.clip).toEqual([]);
  });

  it("turns a world transform's rotation into the marks", () => {
    const picture = emf([
      emr(
        MODIFYWORLDTRANSFORM,
        ["f32", 0],
        ["f32", 1],
        ["f32", -1],
        ["f32", 0],
        ["f32", 100],
        ["f32", 0],
        4
      ),
      emr(RECTANGLE, ...rect(0, 0, 10, 20))
    ]);
    // (x, y) ↦ (100 − y, x): a quarter turn about the origin, then right by 100.
    expect(points(paths(picture)[0]!)).toEqual([
      [100, 0],
      [100, 10],
      [80, 10],
      [80, 0]
    ]);
  });

  it("fills a polygon with the fill mode's rule", () => {
    const polygon = emr(
      POLYGON16,
      ...rect(0, 0, 10, 10),
      3,
      ["i16", 0],
      ["i16", 0],
      ["i16", 10],
      ["i16", 0],
      ["i16", 0],
      ["i16", 10]
    );
    expect(paths(emf([emr(SETPOLYFILLMODE, 2), polygon]))[0]!.fill?.rule).toBe("nonzero");
    expect(paths(emf([polygon]))[0]!.fill?.rule).toBe("evenodd");
  });

  it("draws an arc counter-clockwise as the device shows it, and clockwise when asked", () => {
    // The circle in (0,0)–(100,100), from its right (100, 50) to its top (50, 0).
    const arc = emr(ARC, ...rect(0, 0, 100, 100), 100, 50, 50, 0);
    const ccw = points(paths(emf([arc]))[0]!);
    // Counter-clockwise on a Y-down device is up from the right: a quarter turn, ending at the top.
    expect(ccw[0]).toEqual([100, 50]);
    expect(ccw[ccw.length - 1]).toEqual([50, 0]);
    expect(Math.max(...ccw.map(([, y]) => y!))).toBeLessThanOrEqual(50);
    const cw = points(paths(emf([emr(SETARCDIRECTION, 2), arc]))[0]!);
    // Clockwise goes down and round: three quarters, through the bottom.
    expect(Math.max(...cw.map(([, y]) => y!))).toBe(100);
  });

  it("draws AngleArc's line and its arc, mirrored by a clockwise arc direction", () => {
    const angleArc = emr(ANGLEARC, 50, 50, 10, ["f32", 0], ["f32", 90]);
    const ccw = points(paths(emf([angleArc]))[0]!);
    // From the current position (0, 0) to the start (60, 50), then a quarter turn counter-clockwise to (50, 40).
    expect(ccw.slice(0, 2)).toEqual([
      [0, 0],
      [60, 50]
    ]);
    expect(ccw[ccw.length - 1]).toEqual([50, 40]);
    const cw = points(paths(emf([emr(SETARCDIRECTION, 2), angleArc]))[0]!);
    expect(cw[cw.length - 1]).toEqual([50, 60]);
  });

  it("places text by its alignment, spaces it by its advances, and drops its terminating null", () => {
    const font = emr(
      EXTCREATEFONTINDIRECTW,
      1,
      -20,
      0,
      0,
      0,
      700,
      bytes(["u8", 1], ["u8", 0], ["u8", 0], ["u8", 0], 0),
      utf16("Courier New".padEnd(32, "\0"))
    );
    const text = (x: number, y: number, string: string, dx: readonly number[]): Uint8Array => {
      const offString = 8 + 68;
      const offDx = offString + Math.ceil((string.length * 2) / 4) * 4;
      const body = bytes(
        ...rect(0, 0, 0, 0),
        1,
        ["f32", 1],
        ["f32", 1],
        x,
        y,
        string.length,
        offString,
        0,
        ...rect(0, 0, 0, 0),
        offDx,
        utf16(string),
        new Uint8Array(offDx - offString - string.length * 2),
        ...dx
      );
      return emr(EXTTEXTOUTW, body);
    };
    const picture = readEmf(
      emf([font, emr(SELECTOBJECT, 1), emr(SETTEXTALIGN, 24), text(10, 100, "Ab\0", [12, 14, 0])])
    )!;
    // The device context starts in opaque background mode: a box in the background colour behind the text.
    expect(picture.marks[0]).toMatchObject({ kind: "path", fill: { color: { r: 1, g: 1, b: 1 } } });
    const mark = picture.marks[1] as MetafileTextMark;
    expect(mark).toMatchObject({
      kind: "text",
      text: "Ab",
      x: 10,
      y: 100,
      size: 20,
      family: "Courier New",
      bold: true,
      italic: true
    });
    expect(mark.advances).toEqual([0, 12]);
    // TA_TOP (0): the reference point is the top of the cell, so the baseline is an ascent below it.
    const top = readEmf(emf([font, emr(SELECTOBJECT, 1), text(10, 100, "A", [12])]))!
      .marks[1] as MetafileTextMark;
    expect(top.y).toBeCloseTo(100 + 20 * 0.905);
  });

  it("stretches a bitmap over its box, counting StretchDIBits' source rows from the bottom", () => {
    // A 2 × 2 bitmap: red, green on top; blue, white below. The source is its bottom row.
    const bitmap = dib(2, 2, (x, y) =>
      y === 0 ? (x === 0 ? [255, 0, 0] : [0, 255, 0]) : x === 0 ? [0, 0, 255] : [255, 255, 255]
    );
    const offBmi = 8 + 72;
    const record = emr(
      STRETCHDIBITS,
      ...rect(0, 0, 0, 0),
      10,
      20,
      0,
      0,
      2,
      1,
      offBmi,
      40,
      offBmi + 40,
      bitmap.length - 40,
      0,
      0x00cc0020,
      100,
      50,
      bitmap
    );
    const image = readEmf(emf([record]))!.marks[0] as MetafileImageMark;
    expect(image.kind).toBe("image");
    expect([image.width, image.height]).toEqual([2, 1]);
    expect(Array.from(image.rgba)).toEqual([0, 0, 255, 255, 255, 255, 255, 255]);
    expect(image.transform).toEqual({ a: 100, b: 0, c: 0, d: 50, e: 10, f: 20 });
  });

  it("makes one masked image of a transparent blit's mask and image", () => {
    // The mask: black (shows) on the left, white (transparent) on the right; the image: red, then black.
    const mask = dib(2, 1, x => (x === 0 ? [0, 0, 0] : [255, 255, 255]));
    const image = dib(2, 1, x => (x === 0 ? [255, 0, 0] : [0, 0, 0]));
    const blit = (rop: number, bitmap: Uint8Array): Uint8Array => {
      const offBmi = 8 + 92;
      return emr(
        BITBLT,
        ...rect(0, 0, 0, 0),
        0,
        0,
        2,
        1,
        rop,
        0,
        0,
        ["f32", 1],
        0,
        0,
        ["f32", 1],
        0,
        0,
        0,
        0,
        offBmi,
        40,
        offBmi + 40,
        bitmap.length - 40,
        bitmap
      );
    };
    const marks = readEmf(emf([blit(0x008800c6, mask), blit(0x00ee0086, image)]))!.marks;
    expect(marks).toHaveLength(1);
    expect(Array.from((marks[0] as MetafileImageMark).rgba)).toEqual([255, 0, 0, 255, 0, 0, 0, 0]);
  });

  it("fills a blit without a source as its raster operation says", () => {
    const patBlt = (rop: number): Uint8Array =>
      emr(
        BITBLT,
        ...rect(0, 0, 0, 0),
        0,
        0,
        10,
        10,
        rop,
        0,
        0,
        ["f32", 1],
        0,
        0,
        ["f32", 1],
        0,
        0,
        0,
        0,
        0,
        0,
        0,
        0
      );
    const brush = [emr(CREATEBRUSHINDIRECT, 1, 0, 0x0000ff, 0), emr(SELECTOBJECT, 1)];
    expect(paths(emf([...brush, patBlt(0x00f00021)]))[0]!.fill?.color).toEqual({
      r: 1,
      g: 0,
      b: 0
    });
    expect(paths(emf([...brush, patBlt(0x00ff0062)]))[0]!.fill?.color).toEqual({
      r: 1,
      g: 1,
      b: 1
    });
    // DSTCOPY leaves the destination as it is: nothing drawn.
    expect(paths(emf([...brush, patBlt(0x00aa0029)]))).toEqual([]);
  });

  it("reports GradientFill as not drawn", () => {
    const picture = readEmf(emf([emr(118, ...rect(0, 0, 10, 10), 0, 0, 0)]))!;
    expect(picture.skipped).toEqual(["a GradientFill record"]);
  });

  it("moves the clip by OffsetClipRgn's offset", () => {
    const [mark] = paths(
      emf([
        emr(INTERSECTCLIPRECT, ...rect(0, 0, 50, 50)),
        emr(26, 10, 20),
        emr(RECTANGLE, ...rect(0, 0, 100, 100))
      ])
    );
    expect(
      mark!.clip[0]!.commands.flatMap(command =>
        command.op === "close" ? [] : [[command.x, command.y]]
      )
    ).toEqual([
      [10, 20],
      [60, 20],
      [60, 70],
      [10, 70]
    ]);
  });

  it("gives marks drawn under one clip the same clip list", () => {
    const [first, second] = paths(
      emf([
        emr(INTERSECTCLIPRECT, ...rect(0, 0, 50, 50)),
        emr(SAVEDC),
        emr(RECTANGLE, ...rect(0, 0, 10, 10)),
        emr(RESTOREDC, -1),
        emr(RECTANGLE, ...rect(20, 20, 30, 30))
      ])
    );
    expect(second!.clip).toBe(first!.clip);
  });

  it("draws nothing with a pen of the null brush", () => {
    // ExtCreatePen: index, the bitmap's offsets and sizes, then a geometric solid pen of BS_NULL, five wide.
    const [mark] = paths(
      emf([
        emr(95, 1, 0, 0, 0, 0, 0x00010000, 5, 1, 0x0000ff, 0, 0),
        emr(SELECTOBJECT, 1),
        emr(RECTANGLE, ...rect(0, 0, 10, 10))
      ])
    );
    expect(mark!.stroke).toBeUndefined();
  });

  it("reports record 73, InvertRgn, as not drawn", () => {
    // Bounds, cbRgnData 0.
    const picture = readEmf(emf([emr(73, ...rect(0, 0, 10, 10), 0)]))!;
    expect(picture.skipped).toEqual(["an inverted region"]);
  });

  it("fills nothing for FillRgn with the null brush, whatever brush is selected", () => {
    // FillRgn: bounds, cbRgnData, ihBrush (the stock null brush), RgnData — its header, one rectangle.
    const region = [32, 1, 1, 16, ...rect(0, 0, 10, 10), ...rect(0, 0, 10, 10)];
    const drawn = paths(
      emf([
        emr(CREATEBRUSHINDIRECT, 1, 0, 0x00ff00, 0),
        emr(SELECTOBJECT, 1),
        emr(71, ...rect(0, 0, 10, 10), 48, 0x80000005, ...region)
      ])
    );
    expect(drawn).toEqual([]);
  });

  it("builds no clip path from the GDI records an EMF+ file does not draw", () => {
    // BeginPath, a rectangle, EndPath, SelectClipPath in a dual file's GDI records, then a GetDC span's rectangle.
    const file = emf([
      emfPlus(plusHeader(), plusEof()),
      emr(59),
      emr(RECTANGLE, ...rect(0, 0, 5, 5)),
      emr(60),
      emr(67, 1),
      emfPlus(plus(0x4004, 0)),
      emr(RECTANGLE, ...rect(0, 0, 20, 20))
    ]);
    expect(paths(file).map(mark => mark.clip)).toEqual([[]]);
  });
});
