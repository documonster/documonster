import { readEmf } from "@pdf/render/metafile/emf";
import type {
  MetafileImageMark,
  MetafilePathMark,
  MetafileTextMark
} from "@pdf/render/metafile/picture";
import { describe, expect, it } from "vitest";

import {
  bytes,
  emf,
  emfPlus,
  emr,
  pen,
  plus,
  plusEof,
  plusHeader,
  solidBrush,
  utf16
} from "./builders";

const OBJECT = 0x4008;
const FILLRECTS = 0x400a;
const DRAWLINES = 0x400d;
const FILLELLIPSE = 0x400e;
const DRAWSTRING = 0x401c;
const DRAWIMAGE = 0x401a;
const SETPAGETRANSFORM = 0x4030;
const MULTIPLYWORLDTRANSFORM = 0x402c;
const SETCLIPRECT = 0x4032;
const GETDC = 0x4004;
const SAVE = 0x4025;
const RESTORE = 0x4026;
const VERSION = 0xdbc01002;

/** A dual EMF+ file: the EMF+ records, then a GDI rectangle the EMF+ ones stand in for. */
function dual(...records: Uint8Array[]): Uint8Array {
  return emf([emfPlus(plusHeader(), ...records, plusEof()), emr(43, 0, 0, 500, 500)]);
}

function marks(data: Uint8Array) {
  return readEmf(data)!.marks;
}

const rect = (x: number, y: number, width: number, height: number) =>
  [
    ["f32", x],
    ["f32", y],
    ["f32", width],
    ["f32", height]
  ] as const;

describe("EMF+", () => {
  it("is drawn instead of the GDI records beside it, with the alpha in its colours", () => {
    // FillRects with the colour in the record (S, 0x8000): half-transparent red.
    const drawn = marks(dual(plus(FILLRECTS, 0x8000, 0x80ff0000, 1, ...rect(10, 20, 30, 40))));
    expect(drawn).toHaveLength(1);
    expect(drawn[0]).toMatchObject({
      kind: "path",
      fill: { color: { r: 1, g: 0, b: 0 }, rule: "nonzero", alpha: 128 / 255 }
    });
  });

  it("plays GDI records between GetDC and the next EMF+ record", () => {
    const file = emf([
      emfPlus(plusHeader(), plus(GETDC, 0)),
      emr(43, 0, 0, 10, 10),
      emfPlus(plusEof()),
      emr(43, 0, 0, 20, 20)
    ]);
    const drawn = marks(file) as MetafilePathMark[];
    expect(drawn).toHaveLength(1);
    expect(drawn[0]!.commands[2]).toMatchObject({ x: 10, y: 10 });
  });

  it("strokes with a pen object, its width in world units under the world and page transforms", () => {
    const drawn = marks(
      dual(
        plus(OBJECT, 0x0200 | 3, ...pen(2, 0xff0000ff)),
        // Page: millimetres at 96 DPI; world: doubled.
        plus(SETPAGETRANSFORM, 6, ["f32", 1]),
        plus(
          MULTIPLYWORLDTRANSFORM,
          0,
          ["f32", 2],
          ["f32", 0],
          ["f32", 0],
          ["f32", 2],
          ["f32", 0],
          ["f32", 0]
        ),
        plus(DRAWLINES, 3, 2, ["f32", 0], ["f32", 0], ["f32", 10], ["f32", 0])
      )
    );
    const line = drawn[0] as MetafilePathMark;
    const mm = 96 / 25.4;
    expect(line.stroke?.color).toEqual({ r: 0, g: 0, b: 1 });
    expect(line.stroke?.width).toBeCloseTo(2 * 2 * mm);
    expect(line.commands[1]).toMatchObject({ op: "line" });
    expect((line.commands[1] as { x: number }).x).toBeCloseTo(10 * 2 * mm);
  });

  it("clips to a clip rectangle until Restore puts the state back", () => {
    const drawn = marks(
      dual(
        plus(SAVE, 0, 7),
        plus(SETCLIPRECT, 0, ...rect(0, 0, 5, 5)),
        plus(FILLELLIPSE, 0x8000, 0xff000000, ...rect(0, 0, 10, 10)),
        plus(RESTORE, 0, 7),
        plus(FILLELLIPSE, 0x8000, 0xff000000, ...rect(0, 0, 10, 10))
      )
    );
    expect(drawn.map(mark => mark.clip.length)).toEqual([1, 0]);
  });

  it("draws a string in its layout rectangle, aligned by its string format", () => {
    const font = plus(OBJECT, 0x0600 | 1, VERSION, ["f32", 20], 2, 1, 0, 5, utf16("Arial"));
    // A string format centred both ways: flags, language, alignment 1, line alignment 1.
    const format = plus(
      OBJECT,
      0x0700 | 2,
      VERSION,
      0,
      0,
      1,
      1,
      0,
      0,
      ["f32", 0],
      0,
      ["f32", 0],
      ["f32", 0],
      ["f32", 1],
      0,
      0,
      0
    );
    const string = plus(
      DRAWSTRING,
      0x8000 | 1,
      0xff00ff00,
      2,
      2,
      ...rect(0, 0, 200, 100),
      utf16("Hi")
    );
    const [text] = marks(dual(font, format, string)) as MetafileTextMark[];
    expect(text).toMatchObject({
      kind: "text",
      text: "Hi",
      anchor: "middle",
      x: 100,
      size: 20,
      bold: true,
      color: { r: 0, g: 1, b: 0 }
    });
    // One line, centred: its top at (100 − 23) / 2, its baseline an ascent below.
    expect(text!.y).toBeCloseTo((100 - 20 * 1.15) / 2 + 20 * 0.905);
  });

  it("draws an image object over its destination, cropped to its source", () => {
    // A 2 × 1 bitmap in 32-bit ARGB, pixel data (not a file): blue, then red.
    const image = plus(
      OBJECT,
      0x0500 | 4,
      VERSION,
      1,
      2,
      1,
      8,
      0x0026200a,
      0,
      bytes(0xffff0000 | 0, 0xff0000ff | 0).map((value, index) => value)
    );
    // DrawImage: image attributes, source unit (pixel), source rectangle (the right pixel), destination.
    const draw = plus(DRAWIMAGE, 4, 0, 2, ...rect(1, 0, 1, 1), ...rect(10, 20, 30, 40));
    const [mark] = marks(dual(image, draw)) as MetafileImageMark[];
    expect(mark!.kind).toBe("image");
    expect([mark!.width, mark!.height]).toEqual([1, 1]);
    expect(Array.from(mark!.rgba)).toEqual([0, 0, 255, 255]);
    expect(mark!.transform).toEqual({ a: 30, b: 0, c: 0, d: 40, e: 10, f: 20 });
  });

  it("tiles a texture brush, and runs a linear gradient along its rectangle", () => {
    const texture = plus(
      OBJECT,
      0x0100 | 5,
      VERSION,
      2,
      0,
      0,
      VERSION,
      1,
      1,
      1,
      4,
      0x0026200a,
      0,
      bytes(0xff102030 | 0)
    );
    const filled = marks(
      dual(texture, plus(FILLRECTS, 0, 5, 1, ...rect(0, 0, 10, 10)))
    )[0] as MetafilePathMark;
    expect(filled.pattern).toMatchObject({
      width: 1,
      height: 1,
      transform: { a: 1, d: 1, e: 0, f: 0 }
    });
    const gradient = plus(
      OBJECT,
      0x0100 | 6,
      VERSION,
      4,
      0,
      0,
      ...rect(0, 0, 100, 10),
      0xffff0000 | 0,
      0xff0000ff | 0,
      0,
      0
    );
    const shaded = marks(
      dual(gradient, plus(FILLRECTS, 0, 6, 1, ...rect(0, 0, 300, 10)))
    )[0] as MetafilePathMark;
    expect(shaded.gradient).toMatchObject({
      kind: "linear",
      from: { x: 0, y: 5 },
      to: { x: 100, y: 5 },
      wrap: "tile"
    });
    expect(shaded.gradient?.stops.map(stop => stop.color)).toEqual([
      { r: 1, g: 0, b: 0 },
      { r: 0, g: 0, b: 1 }
    ]);
  });

  it("fills with a solid brush object a record names by its id", () => {
    const brush = plus(OBJECT, 0x0100 | 9, ...solidBrush(0xff000000));
    const [mark] = marks(
      dual(brush, plus(FILLRECTS, 0, 9, 1, ...rect(0, 0, 1, 1)))
    ) as MetafilePathMark[];
    expect(mark!.fill).toMatchObject({ color: { r: 0, g: 0, b: 0 }, alpha: 1 });
  });

  it("excludes a union part by part, so where its parts overlap is excluded too", () => {
    // A region object (type 4): the union (2) of two overlapping rectangles; SetClipRegion excluding (4) it.
    const region = plus(
      OBJECT,
      0x0400 | 1,
      VERSION,
      2,
      2,
      0x10000000,
      ...rect(0, 0, 10, 10),
      0x10000000,
      ...rect(5, 0, 10, 10)
    );
    const drawn = marks(
      dual(
        region,
        plus(0x4034, (4 << 8) | 1),
        plus(FILLELLIPSE, 0x8000, 0xff000000, ...rect(0, 0, 20, 20))
      )
    ) as MetafilePathMark[];
    // Everywhere but each rectangle: two clips, each even-odd around one of them.
    expect(drawn[0]!.clip.map(clip => [clip.rule, clip.commands.length])).toEqual([
      ["evenodd", 10],
      ["evenodd", 10]
    ]);
  });
});
