/**
 * What the image decoders refuse, or bound, in a file that is malformed or hostile: none of them may hang, allocate
 * far more than the file could hold, or change the bytes they are given.
 */
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync } from "node:zlib";

import { decodePngPixels, pngHeaderProblem } from "@archive/png-decode";
import { decodeTiff } from "@archive/tiff-decode";
import { embeddableImage } from "@pdf/render/embeddable-image";
import { decodeDib } from "@utils/dib";
import { decodeGif } from "@utils/gif";
import { decodeJpeg } from "@utils/jpeg";
import { describe, expect, it } from "vitest";

const fixture = (name: string): Uint8Array =>
  new Uint8Array(
    readFileSync(fileURLToPath(new URL(`../fixtures/images/${name}`, import.meta.url)))
  );

/** An 8-bit greyscale PNG of `rows`, each given with its filter byte, its zlib data followed by `trailing` bytes. */
function png(
  width: number,
  rows: readonly (readonly number[])[],
  trailing: readonly number[] = []
): Uint8Array {
  const chunk = (type: string, body: Uint8Array): Uint8Array => {
    const out = new Uint8Array(12 + body.length);
    const view = new DataView(out.buffer);
    view.setUint32(0, body.length);
    out.set(new TextEncoder().encode(type), 4);
    out.set(body, 8);
    view.setUint32(8 + body.length, crc32(out.subarray(4, 8 + body.length)));
    return out;
  };
  const header = new Uint8Array(13);
  new DataView(header.buffer).setUint32(0, width);
  new DataView(header.buffer).setUint32(4, rows.length);
  header[8] = 8;
  const idat = deflateSync(Uint8Array.from([...rows.flat(), ...trailing]));
  return Uint8Array.from([
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    ...chunk("IHDR", header),
    ...chunk("IDAT", idat),
    ...chunk("IEND", new Uint8Array(0))
  ]);
}

/** A GIF89a of a `width × height` screen and one frame as large, two colours (black, white), its LZW data as given. */
function gif(width: number, height: number, lzw: readonly number[]): Uint8Array {
  const u16 = (value: number): number[] => [value & 255, value >> 8];
  return Uint8Array.from([
    ...new TextEncoder().encode("GIF89a"),
    ...u16(width),
    ...u16(height),
    0x80,
    0,
    0,
    ...[0, 0, 0, 255, 255, 255],
    0x2c,
    ...u16(0),
    ...u16(0),
    ...u16(width),
    ...u16(height),
    0,
    2,
    lzw.length,
    ...lzw,
    0,
    0x3b
  ]);
}

/** A `BITMAPINFOHEADER` DIB: `extra` after the 40-byte header (masks, a palette), then the pixels. */
function dib(options: {
  width: number;
  height: number;
  bitCount: number;
  compression?: number;
  used?: number;
  extra?: readonly number[];
  pixels: readonly number[];
}): Uint8Array {
  const header = new Uint8Array(40);
  const view = new DataView(header.buffer);
  view.setUint32(0, 40, true);
  view.setInt32(4, options.width, true);
  view.setInt32(8, options.height, true);
  view.setUint16(12, 1, true);
  view.setUint16(14, options.bitCount, true);
  view.setUint32(16, options.compression ?? 0, true);
  view.setUint32(32, options.used ?? 0, true);
  return new Uint8Array([...header, ...(options.extra ?? []), ...options.pixels]);
}

const u32 = (value: number): number[] => [
  value & 255,
  (value >>> 8) & 255,
  (value >>> 16) & 255,
  value >>> 24
];

describe("DIB", () => {
  it("reads a channel mask of all 32 bits rather than looping on it", () => {
    const pixels = decodeDib(
      dib({
        width: 1,
        height: 1,
        bitCount: 32,
        compression: 3,
        extra: [...u32(0xffffffff), ...u32(0xffffffff), ...u32(0xffffffff)],
        pixels: [0x00, 0x00, 0x00, 0xff]
      })
    );
    expect(pixels?.rgba).toEqual(new Uint8Array([255, 255, 255, 255]));
  });

  it("steps over a colour table a 24-bit bitmap carries before its pixels", () => {
    const pixels = decodeDib(
      dib({
        width: 1,
        height: 1,
        bitCount: 24,
        used: 2,
        extra: [1, 2, 3, 0, 4, 5, 6, 0],
        pixels: [0x10, 0x20, 0x30, 0]
      })
    );
    expect(pixels?.rgba).toEqual(new Uint8Array([0x30, 0x20, 0x10, 255]));
  });

  it("refuses pixels said to start inside the header or past the end", () => {
    const bitmap = dib({ width: 1, height: 1, bitCount: 24, pixels: [1, 2, 3, 0] });
    expect(decodeDib(bitmap, -8)).toBeUndefined();
    expect(decodeDib(bitmap, 12)).toBeUndefined();
    expect(decodeDib(bitmap, bitmap.length + 1)).toBeUndefined();
    expect(decodeDib(bitmap, 40)).toBeDefined();
  });
});

/** A tag, its field type (3 short, 4 long) and its one value. */
type TiffEntry = [tag: number, type: number, value: number];

/** A little-endian TIFF of one uncompressed strip or tile: 8-bit grey, `width` × 1, with the given predictor. */
function tiff(options: {
  width: number;
  compression?: number;
  predictor?: number;
  tile?: { width: number; height: number };
  data: readonly number[];
}): Uint8Array {
  const strip: TiffEntry[] = [
    [273, 4, 0],
    [278, 4, 1],
    [279, 4, options.data.length]
  ];
  const tile: TiffEntry[] =
    options.tile === undefined
      ? strip
      : [
          [322, 4, options.tile.width],
          [323, 4, options.tile.height],
          [324, 4, 0],
          [325, 4, options.data.length]
        ];
  const predictor: TiffEntry[] =
    options.predictor === undefined ? [] : [[317, 3, options.predictor]];
  const entries: TiffEntry[] = [
    [256, 4, options.width],
    [257, 4, 1],
    [258, 3, 8],
    [259, 3, options.compression ?? 1],
    [262, 3, 1],
    [277, 3, 1],
    ...predictor,
    ...tile
  ];
  entries.sort((a, b) => a[0] - b[0]);
  const ifd = 8;
  const dataAt = ifd + 2 + entries.length * 12 + 4;
  const bytes = new Uint8Array(dataAt + options.data.length);
  const view = new DataView(bytes.buffer);
  bytes.set([0x49, 0x49, 42, 0]);
  view.setUint32(4, ifd, true);
  view.setUint16(ifd, entries.length, true);
  entries.forEach(([tag, type, value], index) => {
    const at = ifd + 2 + index * 12;
    view.setUint16(at, tag, true);
    view.setUint16(at + 2, type, true);
    view.setUint32(at + 4, 1, true);
    const offset = tag === 273 || tag === 324 ? dataAt : value;
    if (type === 3) {
      view.setUint16(at + 8, offset, true);
    } else {
      view.setUint32(at + 8, offset, true);
    }
  });
  bytes.set(options.data, dataAt);
  return bytes;
}

describe("TIFF", () => {
  it("undoes a predictor on a copy, leaving the caller's bytes as they were", () => {
    const bytes = tiff({ width: 4, predictor: 2, data: [1, 1, 1, 1] });
    const before = bytes.slice();
    const first = decodeTiff(bytes);
    const second = decodeTiff(bytes);
    expect(bytes).toEqual(before);
    expect(second).toEqual(first);
    expect(Array.from(first!.rgba.filter((_, index) => index % 4 === 0))).toEqual([1, 2, 3, 4]);
  });

  it("refuses a tile larger than an image may be before allocating it", () => {
    expect(
      decodeTiff(tiff({ width: 1, tile: { width: 40_000, height: 40_000 }, data: [0] }))
    ).toBeUndefined();
  });

  it("refuses a strip that runs past the end of the file", () => {
    const bytes = tiff({ width: 4, data: [1, 2, 3, 4] });
    expect(decodeTiff(bytes.subarray(0, bytes.length - 2))).toBeUndefined();
  });
});

describe("JPEG", () => {
  it("allocates nothing for a frame header no scan follows", () => {
    // SOI, SOF0 for 10,000 × 10,000 with three components, EOI: 23 bytes that once asked for 600 MB.
    const bytes = new Uint8Array([
      0xff, 0xd8, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x27, 0x10, 0x27, 0x10, 0x03, 0x01, 0x22, 0x00,
      0x02, 0x11, 0x00, 0x03, 0x11, 0x00, 0xff, 0xd9
    ]);
    const before = process.memoryUsage().arrayBuffers;
    expect(decodeJpeg(bytes)).toBeUndefined();
    expect(process.memoryUsage().arrayBuffers - before).toBeLessThan(10_000_000);
  });
});

describe("PNG header", () => {
  it("refuses a compression, filter or interlace method PNG does not have", () => {
    expect(pngHeaderProblem(8, 6, 0, 0, 0)).toBeUndefined();
    expect(pngHeaderProblem(8, 6, 1, 0, 0)).toMatch(/compression method 1/);
    expect(pngHeaderProblem(8, 6, 0, 1, 0)).toMatch(/filter method 1/);
    expect(pngHeaderProblem(8, 6, 0, 0, 2)).toMatch(/interlace method 2/);
    expect(pngHeaderProblem(4, 2, 0, 0, 0)).toMatch(/bit depth 4/);
  });
});

describe("GIF", () => {
  it("refuses a screen larger than an image may be before allocating it", () => {
    expect(decodeGif(gif(30_000, 30_000, [0x0c]))).toBeUndefined();
  });

  it("leaves the pixels its data runs out before transparent", () => {
    // A clear code (4) and index 1, three bits each, least significant first: one white pixel, then nothing.
    const pixels = decodeGif(gif(2, 2, [0x0c]))!;
    expect(Array.from(pixels.rgba)).toEqual([255, 255, 255, 255, ...new Array<number>(12).fill(0)]);
  });
});

describe("TIFF data", () => {
  it("allocates a strip's buffer as its data fills it, not at the size its tile claims", () => {
    // A 1 × 1 image in a tile of 10,000 × 10,000, of two bytes of PackBits: one byte, repeated twice.
    const bytes = tiff({
      width: 1,
      compression: 32773,
      tile: { width: 10_000, height: 10_000 },
      data: [0xff, 7]
    });
    const before = process.memoryUsage().arrayBuffers;
    expect(decodeTiff(bytes)?.rgba.subarray(0, 4)).toEqual(Uint8Array.of(7, 7, 7, 255));
    expect(process.memoryUsage().arrayBuffers - before).toBeLessThan(10_000_000);
  });

  it("ignores what a DEFLATE strip inflates to past the strip", () => {
    const bytes = tiff({
      width: 4,
      compression: 8,
      data: [...deflateSync(Uint8Array.of(1, 2, 3, 4, 9, 9, 9, 9))]
    });
    expect(Array.from(decodeTiff(bytes)!.rgba.filter((_, index) => index % 4 === 0))).toEqual([
      1, 2, 3, 4
    ]);
  });
});

describe("PNG data", () => {
  it("refuses a scanline filter type PNG does not have", () => {
    expect(() => decodePngPixels(png(2, [[7, 1, 2]]))).toThrow(/filter type 7/);
  });

  it("ignores data past the image, as libpng does", () => {
    expect(Array.from(decodePngPixels(png(2, [[0, 1, 2]], [0, 0, 0, 0])).rgba)).toEqual([
      1, 1, 1, 255, 2, 2, 2, 255
    ]);
  });

  it("is left out of a page, rather than failing it, when it does not decode", () => {
    expect(embeddableImage(png(2, [[7, 1, 2]]), "png")).toBeUndefined();
    expect(embeddableImage(png(2, [[0, 1, 2]]), "png")?.format).toBe("png");
  });
});

describe("truncated JPEG", () => {
  // The first 16 hex digits of the SHA-256 of the RGB samples libjpeg-turbo's `djpeg` writes for the first two
  // thirds of each file.
  const djpeg: Record<string, string> = {
    "jpeg-422.jpg": "99d3943ff329bb41",
    "jpeg-restart.jpg": "c4b4e148e729fd67"
  };
  for (const [name, sha] of Object.entries(djpeg)) {
    it(`leaves the blocks after its data runs out grey, as libjpeg does (${name})`, () => {
      const bytes = fixture(name);
      const cut = decodeJpeg(bytes.subarray(0, Math.floor((bytes.length * 2) / 3)))!;
      const rgb = cut.rgba.filter((_, index) => index % 4 !== 3);
      expect(createHash("sha256").update(rgb).digest("hex").slice(0, 16)).toBe(sha);
      expect(Array.from(cut.rgba.subarray(-4))).toEqual([128, 128, 128, 255]);
    });
  }
});
