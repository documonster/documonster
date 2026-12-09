/**
 * Device-independent bitmaps ([MS-WMF] 2.2.2.9 `DeviceIndependentBitmap`) and the `.bmp` files that wrap them, as
 * RGBA: what a BIFF5 picture and an `OfficeArtBlipDIB` are, and what a picture in BMP form becomes on a PDF page or
 * an `.xls` background.
 *
 * Read: the OS/2 `BITMAPCOREHEADER`, which Excel 16 writes, and the Windows `BITMAPINFOHEADER` and its V2 to V5
 * extensions (an OS/2 2.x header, whose compression codes mean other things, is not); 1, 4 and 8 bits a pixel with a palette, 16, 24 and 32 without; uncompressed, run-length encoded (RLE8,
 * RLE4) and with explicit channel masks (`BI_BITFIELDS`, `BI_ALPHABITFIELDS`). A 32-bit bitmap has alpha only when its
 * masks give it one: plain `BI_RGB` keeps its fourth byte unused, as Windows draws it. Not read: a bitmap that holds a
 * JPEG or a PNG (`BI_JPEG`, `BI_PNG`), which only printers are sent.
 */

import { MAX_IMAGE_PIXELS } from "./image-pixels";

/** Decoded pixels: `width × height × 4` bytes, rows top first. */
export interface DibPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

const BI_RGB = 0;
const BI_RLE8 = 1;
const BI_RLE4 = 2;
const BI_BITFIELDS = 3;
const BI_ALPHABITFIELDS = 6;

/** The pixels of a `.bmp` file — a 14-byte `BITMAPFILEHEADER`, then a DIB — or `undefined` for a form not read. */
export function decodeBmp(bytes: Uint8Array): DibPixels | undefined {
  if (bytes.length <= 14 || bytes[0] !== 0x42 || bytes[1] !== 0x4d) {
    return undefined;
  }
  // `bfOffBits` says where the pixels start; a DIB expects them after its palette, which is where they almost always
  // are. A file that leaves a gap is read from its own offset.
  const offset = bytes[10]! | (bytes[11]! << 8) | (bytes[12]! << 16) | (bytes[13]! << 24);
  return decodeDib(bytes.subarray(14), offset >= 14 ? offset - 14 : undefined);
}

/**
 * The pixels of a DIB (its header, palette and pixels, without a file header), or `undefined` for a form not read.
 * `pixelOffset` is where its pixels start, when something other than the header says so.
 */
export function decodeDib(dib: Uint8Array, pixelOffset?: number): DibPixels | undefined {
  if (dib.length < 12) {
    return undefined;
  }
  const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
  const headerSize = view.getUint32(0, true);
  let width: number;
  let height: number;
  let bitCount: number;
  let compression = BI_RGB;
  let paletteEntry: number;
  let paletteCount: number;
  let masks: readonly number[] | undefined;
  let masksSize = 0;
  if (headerSize === 12) {
    // `BITMAPCOREHEADER`: 16-bit width and height, planes, bit count; an `RGBTRIPLE` palette.
    width = view.getUint16(4, true);
    height = view.getUint16(6, true);
    bitCount = view.getUint16(10, true);
    paletteEntry = 3;
    paletteCount = bitCount <= 8 ? 1 << bitCount : 0;
  } else if ([40, 52, 56, 108, 124].includes(headerSize) && dib.length >= 40) {
    // `BITMAPINFOHEADER`: 32-bit width and a signed height (negative is top-down), then compression and the palette's
    // size; an `RGBQUAD` palette. V4 and V5 carry the channel masks inside the header; the plain header puts three
    // (or, for `BI_ALPHABITFIELDS`, four) after it.
    width = view.getInt32(4, true);
    height = view.getInt32(8, true);
    bitCount = view.getUint16(14, true);
    compression = view.getUint32(16, true);
    paletteEntry = 4;
    const used = view.getUint32(32, true);
    // Above 8 bits a pixel a colour table is only an optimisation hint, but it still sits before the pixels.
    paletteCount = bitCount <= 8 ? used || 1 << bitCount : used;
    if (compression === BI_BITFIELDS || compression === BI_ALPHABITFIELDS) {
      const inHeader = headerSize >= 52;
      const count = headerSize >= 56 || compression === BI_ALPHABITFIELDS ? 4 : 3;
      const at = inHeader ? 40 : headerSize;
      if (at + count * 4 > dib.length) {
        return undefined;
      }
      masks = Array.from({ length: count }, (_, index) => view.getUint32(at + index * 4, true));
      masksSize = inHeader ? 0 : count * 4;
    }
  } else {
    return undefined;
  }
  const topDown = height < 0;
  height = Math.abs(height);
  if (width <= 0 || height === 0 || width * height > MAX_IMAGE_PIXELS) {
    return undefined;
  }
  const valid =
    (compression === BI_RGB && [1, 4, 8, 16, 24, 32].includes(bitCount)) ||
    (compression === BI_RLE8 && bitCount === 8) ||
    (compression === BI_RLE4 && bitCount === 4) ||
    ((compression === BI_BITFIELDS || compression === BI_ALPHABITFIELDS) &&
      (bitCount === 16 || bitCount === 32));
  if (!valid) {
    return undefined;
  }
  const paletteStart = headerSize + masksSize;
  const pixelStart = pixelOffset ?? paletteStart + paletteCount * paletteEntry;
  // Pixels said to start inside the header, or before the file, are not pixels.
  if (!Number.isInteger(pixelStart) || pixelStart < headerSize || pixelStart > dib.length) {
    return undefined;
  }
  const palette = (index: number): readonly [number, number, number] => {
    const at = paletteStart + index * paletteEntry;
    return [dib[at + 2] ?? 0, dib[at + 1] ?? 0, dib[at] ?? 0];
  };
  const rgba = new Uint8Array(width * height * 4);
  const put = (x: number, row: number, r: number, g: number, b: number, a: number): void => {
    const y = topDown ? row : height - 1 - row;
    const out = (y * width + x) * 4;
    rgba[out] = r;
    rgba[out + 1] = g;
    rgba[out + 2] = b;
    rgba[out + 3] = a;
  };

  if (compression === BI_RLE8 || compression === BI_RLE4) {
    // Pixels a run leaves out are the palette's first colour, as GDI leaves them.
    const [r0, g0, b0] = palette(0);
    for (let row = 0; row < height; row++) {
      for (let x = 0; x < width; x++) {
        put(x, row, r0, g0, b0, 255);
      }
    }
    decodeRle(dib, pixelStart, compression === BI_RLE4, width, height, (x, row, index) => {
      const [r, g, b] = palette(index);
      put(x, row, r, g, b, 255);
    });
    return { width, height, rgba };
  }

  const stride = Math.ceil((width * bitCount) / 32) * 4;
  if (pixelStart + stride * height > dib.length) {
    return undefined;
  }
  // 16 bits without masks is 5-5-5; 32 without is 8-8-8 and an unused byte.
  const channelMasks =
    masks ??
    (bitCount === 16
      ? [0x7c00, 0x03e0, 0x001f]
      : bitCount === 32
        ? [0xff0000, 0xff00, 0xff]
        : undefined);
  const channels = channelMasks?.map(maskReader);
  for (let row = 0; row < height; row++) {
    const line = pixelStart + row * stride;
    for (let x = 0; x < width; x++) {
      if (bitCount === 24) {
        const at = line + x * 3;
        put(x, row, dib[at + 2]!, dib[at + 1]!, dib[at]!, 255);
      } else if (channels !== undefined) {
        const at = line + x * (bitCount / 8);
        const value = bitCount === 16 ? view.getUint16(at, true) : view.getUint32(at, true);
        const alpha = channels[3];
        put(
          x,
          row,
          channels[0]!(value),
          channels[1]!(value),
          channels[2]!(value),
          alpha === undefined || channelMasks![3] === 0 ? 255 : alpha(value)
        );
      } else {
        const bit = x * bitCount;
        const index =
          (dib[line + (bit >> 3)]! >> (8 - bitCount - (bit & 7))) & ((1 << bitCount) - 1);
        const [r, g, b] = palette(index);
        put(x, row, r, g, b, 255);
      }
    }
  }
  return { width, height, rgba };
}

/**
 * A channel's value from a pixel, by its mask, scaled to 8 bits: a narrower channel by repeating its bits (five bits
 * `abcde` read as `abcdeabc`), as GDI scales one; a wider one keeps its top eight.
 */
function maskReader(mask: number): (value: number) => number {
  if (mask === 0) {
    return () => 0;
  }
  let shift = 0;
  while (shift < 32 && ((mask >>> shift) & 1) === 0) {
    shift++;
  }
  let bits = 0;
  while (shift + bits < 32 && ((mask >>> (shift + bits)) & 1) === 1) {
    bits++;
  }
  return value => {
    const channel = (value & mask) >>> shift;
    if (bits >= 8) {
      return channel >>> (bits - 8);
    }
    let out = 0;
    let filled = 0;
    while (filled < 8) {
      out = (out << bits) | channel;
      filled += bits;
    }
    return out >>> (filled - 8);
  };
}

/**
 * RLE8 and RLE4 ([MS-WMF] 3.1.6): a count and a colour (two alternating ones for RLE4) for a run; an escape — 0 then 0
 * for the end of a line, 1 for the end of the bitmap, 2 and two bytes to move the pen, or a count of literal pixels,
 * padded to a 16-bit boundary. Rows are counted from the bottom, as the bitmap stores them.
 */
function decodeRle(
  dib: Uint8Array,
  start: number,
  four: boolean,
  width: number,
  height: number,
  put: (x: number, row: number, index: number) => void
): void {
  let at = start;
  let x = 0;
  let row = 0;
  const plot = (index: number): void => {
    if (x < width && row < height) {
      put(x, row, index);
    }
    x++;
  };
  while (at + 1 < dib.length && row < height) {
    const count = dib[at]!;
    const value = dib[at + 1]!;
    at += 2;
    if (count > 0) {
      for (let n = 0; n < count; n++) {
        plot(four ? (n % 2 === 0 ? value >> 4 : value & 15) : value);
      }
      continue;
    }
    if (value === 0) {
      x = 0;
      row++;
    } else if (value === 1) {
      return;
    } else if (value === 2) {
      x += dib[at] ?? 0;
      row += dib[at + 1] ?? 0;
      at += 2;
    } else {
      const bytes = four ? Math.ceil(value / 2) : value;
      for (let n = 0; n < value; n++) {
        const byte = dib[at + (four ? n >> 1 : n)] ?? 0;
        plot(four ? (n % 2 === 0 ? byte >> 4 : byte & 15) : byte);
      }
      at += bytes + (bytes % 2);
    }
  }
}
