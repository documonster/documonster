import { unzlibSync } from "@archive/compression/compress";
import { readBiff5Picture } from "@excel/xls/read/biff5-picture";
import { describe, expect, it } from "vitest";

/** An `ImData` payload: `cf`, `env`, `lcb`, then the bitmap. */
function imData(cf: number, dib: readonly number[]): Uint8Array {
  const out = new Uint8Array(8 + dib.length);
  const view = new DataView(out.buffer);
  view.setUint16(0, cf, true);
  view.setUint16(2, 1, true);
  view.setUint32(4, dib.length, true);
  out.set(dib, 8);
  return out;
}

const u16 = (value: number): number[] => [value & 0xff, value >> 8];
const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16((value >>> 16) & 0xffff)];

/** A PNG's pixels as RGB rows: `encodePng` writes 8-bit RGBA, filter byte first. */
function pixels(png: Uint8Array): number[][][] {
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const width = view.getUint32(16);
  const height = view.getUint32(20);
  const chunks: Uint8Array[] = [];
  for (let at = 8; at < png.length;) {
    const length = view.getUint32(at);
    if (String.fromCharCode(...png.subarray(at + 4, at + 8)) === "IDAT") {
      chunks.push(png.subarray(at + 8, at + 8 + length));
    }
    at += 12 + length;
  }
  const raw = unzlibSync(Uint8Array.from(chunks.flatMap(chunk => [...chunk])));
  const stride = 1 + width * 4;
  return Array.from({ length: height }, (_, y) => {
    expect(raw[y * stride]).toBe(0);
    return Array.from({ length: width }, (_, x) =>
      Array.from(raw.subarray(y * stride + 1 + x * 4, y * stride + 1 + x * 4 + 3))
    );
  });
}

function decode(payload: Uint8Array): number[][][] {
  const result = readBiff5Picture(payload);
  if (!("data" in result)) {
    throw new Error(result.reason);
  }
  expect(result.extension).toBe("png");
  return pixels(result.data);
}

describe("readBiff5Picture", () => {
  it("reads Excel's form: a BITMAPCOREHEADER, 24 bits, bottom-up rows padded to four bytes", () => {
    const header = [...u32(12), ...u16(2), ...u16(2), ...u16(1), ...u16(24)];
    // Bottom row first: blue, green; then the top row: red, white. Each row is 6 bytes, padded to 8.
    const rows = [255, 0, 0, 0, 255, 0, 0, 0, 0, 0, 255, 255, 255, 255, 0, 0];
    expect(decode(imData(9, [...header, ...rows]))).toEqual([
      [
        [255, 0, 0],
        [255, 255, 255]
      ],
      [
        [0, 0, 255],
        [0, 255, 0]
      ]
    ]);
  });

  it("reads a BITMAPINFOHEADER with a palette, top-down", () => {
    const header = [
      ...u32(40),
      ...u32(3),
      ...u32(-1 >>> 0),
      ...u16(1),
      ...u16(4),
      ...u32(0),
      ...u32(0),
      ...u32(0),
      ...u32(0),
      ...u32(2),
      ...u32(0)
    ];
    // Two RGBQUADs: black, then a blue-green-red of 10, 20, 30.
    const palette = [0, 0, 0, 0, 10, 20, 30, 0];
    // Indexes 1, 0, 1 as nibbles, the row padded to four bytes.
    const row = [0x10, 0x10, 0, 0];
    expect(decode(imData(9, [...header, ...palette, ...row]))).toEqual([
      [
        [30, 20, 10],
        [0, 0, 0],
        [30, 20, 10]
      ]
    ]);
  });

  it("reads a Windows metafile as the WMF after its METAFILEPICT, as Excel 16 reads it", () => {
    // `METAFILEPICT` (mapping mode 8, 2646 × 1323 hundredths of a millimetre, no handle), then the records.
    const records = [0x01, 0x00, 0x09, 0x00, 0x00, 0x03, 0x0c, 0x00, 0x00, 0x00, 0x00, 0x00];
    const picture = imData(2, [...u16(8), ...u16(2646), ...u16(1323), ...u16(0), ...records]);
    expect(readBiff5Picture(picture)).toEqual({ data: Uint8Array.from(records), extension: "wmf" });
  });

  it("reports a Macintosh metafile, native data and a bitmap it does not decode", () => {
    const mac = imData(2, [...new Array(12).fill(1)]);
    new DataView(mac.buffer).setUint16(2, 2, true);
    expect(readBiff5Picture(mac)).toEqual({ reason: "a picture stored as a Macintosh metafile" });
    expect(readBiff5Picture(imData(0x0e, [1, 2, 3]))).toEqual({
      reason: "a picture stored as native data"
    });
    // A bitmap holding a JPEG (`BI_JPEG`), which only printers are sent.
    const compressed = [...u32(40), ...u32(1), ...u32(1), ...u16(1), ...u16(0), ...u32(4)];
    expect(readBiff5Picture(imData(9, [...compressed, ...new Array(24).fill(0)]))).toEqual({
      reason: "a bitmap in a form this reader does not decode"
    });
    expect(readBiff5Picture(new Uint8Array(4))).toEqual({
      reason: "a picture whose data is cut short"
    });
  });
});
