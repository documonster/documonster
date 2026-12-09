/**
 * TIFF decoder: the first image of a TIFF as 8-bit RGBA, for what a format with no TIFF form needs of one — a PDF
 * page embeds only PNG and JPEG data, and an `.xls` sheet background is a bitmap.
 *
 * It reads baseline TIFF and the extensions files in the wild carry: either byte order; strips or tiles; chunky or
 * planar samples; uncompressed, PackBits, LZW, DEFLATE (both codes) and JPEG ("new-style", with `JPEGTables`)
 * compression, with the horizontal-differencing predictor; bilevel, greyscale (either polarity), palette, RGB, CMYK
 * and JPEG-coded greyscale, RGB and YCbCr, at 1, 2, 4, 8 or 16 bits a sample (a palette at 8 bits at most); and an
 * alpha sample, associated (premultiplied) or not. Sixteen-bit samples keep their high byte.
 *
 * Not read: CCITT fax compression, old-style JPEG (compression 6), signed, floating-point and 32-bit samples,
 * uncompressed subsampled YCbCr and CIE L*a*b*. Such a file is answered with `undefined`, so its caller can say what
 * was not drawn.
 *
 * Here beside the PNG decoder for the same reason: its DEFLATE is this module's.
 */

import { inflateImageData } from "@archive/inflate-image-data";
import { concatUint8Arrays } from "@utils/binary";
import { MAX_IMAGE_PIXELS } from "@utils/image-pixels";
import { decodeJpeg } from "@utils/jpeg";

/** Decoded pixels: `width × height × 4` bytes, rows top first. */
export interface TiffPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

/** The tags read, by number. */
const Tag = {
  ImageWidth: 256,
  ImageLength: 257,
  BitsPerSample: 258,
  Compression: 259,
  Photometric: 262,
  StripOffsets: 273,
  SamplesPerPixel: 277,
  RowsPerStrip: 278,
  StripByteCounts: 279,
  PlanarConfiguration: 284,
  Predictor: 317,
  ColorMap: 320,
  TileWidth: 322,
  TileLength: 323,
  TileOffsets: 324,
  TileByteCounts: 325,
  ExtraSamples: 338,
  SampleFormat: 339,
  JpegTables: 347
} as const;

/** The size of a value of each TIFF field type. */
const TYPE_SIZES: Readonly<Record<number, number>> = {
  1: 1,
  2: 1,
  3: 2,
  4: 4,
  5: 8,
  6: 1,
  7: 1,
  8: 2,
  9: 4,
  10: 8,
  11: 4,
  12: 8,
  16: 8
};

class Unreadable extends Error {}

/** Whether `bytes` starts as a TIFF does (`II*\0` or `MM\0*`). */
export function isTiff(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 8 &&
    ((bytes[0] === 0x49 && bytes[1] === 0x49 && bytes[2] === 42 && bytes[3] === 0) ||
      (bytes[0] === 0x4d && bytes[1] === 0x4d && bytes[2] === 0 && bytes[3] === 42))
  );
}

/** The first image of the TIFF in `bytes`, or `undefined` when it is not one this reads. */
export function decodeTiff(bytes: Uint8Array): TiffPixels | undefined {
  if (!isTiff(bytes)) {
    return undefined;
  }
  try {
    return decode(bytes);
  } catch (error) {
    if (error instanceof Unreadable || error instanceof RangeError) {
      return undefined;
    }
    throw error;
  }
}

function decode(bytes: Uint8Array): TiffPixels | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const little = bytes[0] === 0x49;
  const u16 = (at: number): number => view.getUint16(at, little);
  const u32 = (at: number): number => view.getUint32(at, little);
  const ifd = u32(4);
  const count = u16(ifd);
  const tags = new Map<number, number[]>();
  const raw = new Map<number, Uint8Array>();
  for (let index = 0; index < count; index++) {
    const entry = ifd + 2 + index * 12;
    const tag = u16(entry);
    const type = u16(entry + 2);
    const length = u32(entry + 4);
    const size = TYPE_SIZES[type];
    if (size === undefined) {
      continue;
    }
    const at = size * length <= 4 ? entry + 8 : u32(entry + 8);
    if (at + size * length > bytes.length) {
      throw new Unreadable("a tag's values run past the end");
    }
    raw.set(tag, bytes.subarray(at, at + size * length));
    const values: number[] = [];
    for (
      let n = 0;
      n < length &&
      (type === 3 || type === 4 || type === 1 || type === 8 || type === 9 || type === 6);
      n++
    ) {
      values.push(
        type === 3 || type === 8
          ? u16(at + n * 2)
          : type === 4 || type === 9
            ? u32(at + n * 4)
            : bytes[at + n]!
      );
    }
    tags.set(tag, values);
  }
  const one = (tag: number, fallback?: number): number => {
    const value = tags.get(tag)?.[0] ?? fallback;
    if (value === undefined) {
      throw new Unreadable(`tag ${tag} is missing`);
    }
    return value;
  };

  const width = one(Tag.ImageWidth);
  const height = one(Tag.ImageLength);
  if (width === 0 || height === 0 || width * height > MAX_IMAGE_PIXELS) {
    return undefined;
  }
  const compression = one(Tag.Compression, 1);
  const photometric = one(Tag.Photometric, compression === 7 ? 6 : 1);
  const samples = one(Tag.SamplesPerPixel, 1);
  const bits = tags.get(Tag.BitsPerSample)?.[0] ?? 1;
  const planar = one(Tag.PlanarConfiguration, 1) === 2;
  const predictor = one(Tag.Predictor, 1);
  const extra = tags.get(Tag.ExtraSamples) ?? [];
  if (
    ![1, 5, 7, 8, 32946, 32773].includes(compression) ||
    ![1, 2, 4, 8, 16].includes(bits) ||
    (tags.get(Tag.SampleFormat)?.[0] ?? 1) !== 1 ||
    ![0, 1, 2, 3, 5, 6].includes(photometric) ||
    (photometric === 6 && compression !== 7) ||
    // JPEG strips decode to grey or RGB: four-sample JPEG (CMYK, or RGB with alpha) is not read, nor planar YCbCr,
    // whose planes are not three images to put side by side.
    (compression === 7 && samples !== 1 && samples !== 3) ||
    (compression === 7 && planar && photometric === 6) ||
    // A palette is indexed by the sample as stored, which 16 bits would not keep.
    (photometric === 3 && bits === 16) ||
    // Colour, an alpha and a spare: anything wider is not an image this draws.
    samples < 1 ||
    samples > 8 ||
    ![1, 2].includes(predictor)
  ) {
    return undefined;
  }

  const tiled = tags.has(Tag.TileWidth);
  const blockWidth = tiled ? one(Tag.TileWidth) : width;
  const blockHeight = tiled ? one(Tag.TileLength) : Math.min(one(Tag.RowsPerStrip, height), height);
  const offsets = tags.get(tiled ? Tag.TileOffsets : Tag.StripOffsets);
  const byteCounts = tags.get(tiled ? Tag.TileByteCounts : Tag.StripByteCounts);
  // A strip or tile no larger than an image may be: its buffer is allocated before its data is read.
  if (
    offsets === undefined ||
    byteCounts === undefined ||
    blockHeight === 0 ||
    blockWidth === 0 ||
    blockWidth * blockHeight > MAX_IMAGE_PIXELS
  ) {
    return undefined;
  }
  const across = Math.ceil(width / blockWidth);
  const down = Math.ceil(height / blockHeight);
  const planes = planar ? samples : 1;
  const perPixel = planar ? 1 : samples;
  // JPEG decodes to RGB(A) samples at 8 bits: what it was coded as is its own business.
  const jpeg = compression === 7;
  const rowBytes = jpeg ? blockWidth * perPixel : Math.ceil((blockWidth * perPixel * bits) / 8);

  // Every sample of the image, 8-bit, chunky: `samples` a pixel — no more bytes than the RGBA of the largest image.
  if (width * height * samples > MAX_IMAGE_PIXELS * 4) {
    return undefined;
  }
  const image = new Uint8Array(width * height * samples);
  const tables = raw.get(Tag.JpegTables);
  for (let plane = 0; plane < planes; plane++) {
    for (let blockRow = 0; blockRow < down; blockRow++) {
      for (let blockColumn = 0; blockColumn < across; blockColumn++) {
        const index = plane * across * down + blockRow * across + blockColumn;
        const offset = offsets[index];
        const length = byteCounts[index];
        if (offset === undefined || length === undefined || offset + length > bytes.length) {
          throw new Unreadable("a strip or tile is missing, or runs past the end of the file");
        }
        const rows = tiled ? blockHeight : Math.min(blockHeight, height - blockRow * blockHeight);
        const data = bytes.subarray(offset, Math.min(bytes.length, offset + length));
        let block: Uint8Array;
        if (jpeg) {
          block = jpegBlock(data, tables, photometric, perPixel, blockWidth, rows);
        } else {
          // A whole strip's size: some writers pad the last strip to it.
          // A whole strip's size at most: some writers pad the last strip to it. Data that runs out first gives a
          // shorter block, whose missing samples read as zero.
          block = decompress(compression, data, rowBytes * blockHeight);
          if (predictor === 2) {
            undoPredictor(
              block,
              rowBytes,
              Math.min(rows, Math.floor(block.length / rowBytes)),
              perPixel,
              bits,
              little
            );
          }
        }
        const sample = sampleReader(jpeg ? 8 : bits, little);
        for (let y = 0; y < rows; y++) {
          const imageY = blockRow * blockHeight + y;
          if (imageY >= height) {
            break;
          }
          for (let x = 0; x < blockWidth; x++) {
            const imageX = blockColumn * blockWidth + x;
            if (imageX >= width) {
              break;
            }
            for (let s = 0; s < perPixel; s++) {
              image[(imageY * width + imageX) * samples + plane + s] = sample(
                block,
                y * rowBytes,
                x * perPixel + s
              );
            }
          }
        }
      }
    }
  }
  return toRgba(image, width, height, {
    photometric: jpeg && photometric === 6 ? 2 : photometric,
    samples,
    bits: jpeg ? 8 : bits,
    alpha: extra[0],
    colorMap: tags.get(Tag.ColorMap)
  });
}

/** A strip or tile of JPEG data: a JPEG stream of its own, its tables taken from `JPEGTables` when it has none. */
function jpegBlock(
  data: Uint8Array,
  tables: Uint8Array | undefined,
  photometric: number,
  perPixel: number,
  width: number,
  rows: number
): Uint8Array {
  // The tables' stream is `SOI`, tables, `EOI`: without its `EOI`, it runs on into the strip after the strip's `SOI`.
  const stream =
    tables === undefined || tables.length < 4
      ? data
      : concatUint8Arrays([tables.subarray(0, tables.length - 2), data.subarray(2)]);
  // Photometric 6 is YCbCr, which the JPEG decoder converts; any other is coded as it is, so no conversion applies.
  const pixels = decodeJpeg(stream, { transform: photometric === 6 });
  if (pixels === undefined) {
    throw new Unreadable("a JPEG strip does not decode");
  }
  const out = new Uint8Array(width * rows * perPixel);
  for (let y = 0; y < Math.min(rows, pixels.height); y++) {
    for (let x = 0; x < Math.min(width, pixels.width); x++) {
      const from = (y * pixels.width + x) * 4;
      const to = (y * width + x) * perPixel;
      for (let s = 0; s < Math.min(perPixel, 4); s++) {
        out[to + s] = pixels.rgba[from + s]!;
      }
    }
  }
  return out;
}

function decompress(compression: number, data: Uint8Array, expected: number): Uint8Array {
  switch (compression) {
    case 1:
      // A copy: the predictor is undone in place, and the bytes are the caller's.
      return data.slice();
    case 32773:
      return unpackBits(data, expected);
    case 5:
      return lzw(data, expected);
    default: {
      // DEFLATE (8 and the older 32946 alike).
      try {
        return inflateImageData(data, expected);
      } catch (error) {
        throw new Unreadable(
          `a strip does not inflate — ${error instanceof Error ? error.message : String(error)}`
        );
      }
    }
  }
}

/**
 * Room in `out` for `need` bytes, of the `expected` a block holds at most: the buffer grows with the data rather than
 * being allocated at the size a header claims, which a few bytes of file can make as large as an image.
 */
function room(out: Uint8Array, need: number, expected: number): Uint8Array {
  if (need <= out.length) {
    return out;
  }
  const grown = new Uint8Array(Math.min(expected, Math.max(need, out.length * 2, 4096)));
  grown.set(out);
  return grown;
}

/** PackBits: a count byte, then that many literal bytes (0 … 127) or one byte repeated (−127 … −1); −128 is a no-op. */
function unpackBits(data: Uint8Array, expected: number): Uint8Array {
  let out: Uint8Array = new Uint8Array(0);
  let at = 0;
  let written = 0;
  while (at < data.length && written < expected) {
    const header = (data[at++]! << 24) >> 24;
    if (header >= 0) {
      const run = Math.min(header + 1, expected - written, data.length - at);
      out = room(out, written + run, expected);
      out.set(data.subarray(at, at + run), written);
      at += header + 1;
      written += run;
    } else if (header !== -128) {
      const run = Math.min(1 - header, expected - written);
      out = room(out, written + run, expected);
      out.fill(data[at++] ?? 0, written, written + run);
      written += run;
    }
  }
  return out.subarray(0, written);
}

/**
 * TIFF's LZW (TIFF 6.0 section 13): codes most significant bit first, 9 to 12 bits long, the width growing one code
 * early; 256 clears the table, 257 ends the data.
 */
function lzw(data: Uint8Array, expected: number): Uint8Array {
  if (data[0] === 0x00 && (data[1]! & 0x01) === 0x01) {
    // The pre-6.0 variant, least significant bit first, which libtiff reads as "old-style" and nothing writes.
    throw new Unreadable("old-style LZW");
  }
  let out: Uint8Array = new Uint8Array(0);
  let written = 0;
  const prefixes = new Int32Array(4096);
  const suffixes = new Uint8Array(4096);
  const lengths = new Int32Array(4096);
  for (let code = 0; code < 256; code++) {
    suffixes[code] = code;
    lengths[code] = 1;
    prefixes[code] = -1;
  }
  let next = 258;
  let width = 9;
  let previous = -1;
  let bitBuffer = 0;
  let bitCount = 0;
  let at = 0;
  const firstByte = (code: number): number => {
    let current = code;
    while (prefixes[current]! >= 0) {
      current = prefixes[current]!;
    }
    return suffixes[current]!;
  };
  const emit = (code: number): void => {
    const length = lengths[code]!;
    out = room(out, Math.min(expected, written + length), expected);
    let current = code;
    for (let index = length - 1; index >= 0; index--) {
      if (written + index < expected) {
        out[written + index] = suffixes[current]!;
      }
      current = prefixes[current]!;
    }
    written += length;
  };
  while (written < expected) {
    while (bitCount < width) {
      if (at >= data.length) {
        return out.subarray(0, Math.min(written, expected));
      }
      bitBuffer = ((bitBuffer << 8) | data[at++]!) >>> 0;
      bitCount += 8;
    }
    const code = (bitBuffer >>> (bitCount - width)) & ((1 << width) - 1);
    bitCount -= width;
    if (code === 257) {
      break;
    }
    if (code === 256) {
      next = 258;
      width = 9;
      previous = -1;
      continue;
    }
    if (previous < 0) {
      if (code > 255) {
        throw new Unreadable("an LZW code before any string");
      }
      emit(code);
    } else {
      if (code < next) {
        emit(code);
        if (next < 4096) {
          prefixes[next] = previous;
          suffixes[next] = firstByte(code);
          lengths[next] = lengths[previous]! + 1;
          next++;
        }
      } else if (code === next && next < 4096) {
        prefixes[next] = previous;
        suffixes[next] = firstByte(previous);
        lengths[next] = lengths[previous]! + 1;
        next++;
        emit(code);
      } else {
        throw new Unreadable("an LZW code past the table");
      }
    }
    previous = code;
    if (next + 1 >= 1 << width && width < 12) {
      width++;
    }
  }
  return out.subarray(0, Math.min(written, expected));
}

/** Undo the horizontal-differencing predictor: each sample is the difference from the one to its left. */
function undoPredictor(
  block: Uint8Array,
  rowBytes: number,
  rows: number,
  perPixel: number,
  bits: number,
  little: boolean
): void {
  if (bits === 8) {
    for (let y = 0; y < rows; y++) {
      const row = y * rowBytes;
      for (let x = perPixel; x < rowBytes; x++) {
        block[row + x] = (block[row + x]! + block[row + x - perPixel]!) & 0xff;
      }
    }
  } else if (bits === 16) {
    const view = new DataView(block.buffer, block.byteOffset, block.byteLength);
    for (let y = 0; y < rows; y++) {
      const row = y * rowBytes;
      for (let x = perPixel; x < rowBytes / 2; x++) {
        const value =
          view.getUint16(row + x * 2, little) + view.getUint16(row + (x - perPixel) * 2, little);
        view.setUint16(row + x * 2, value & 0xffff, little);
      }
    }
  } else {
    throw new Unreadable(`the predictor at ${bits} bits a sample`);
  }
}

/** Reads the `index`-th sample of a row at `bits` bits, scaled to 8 bits (16-bit keeps its high byte). */
function sampleReader(
  bits: number,
  little: boolean
): (block: Uint8Array, row: number, index: number) => number {
  if (bits === 8) {
    return (block, row, index) => block[row + index] ?? 0;
  }
  if (bits === 16) {
    return (block, row, index) => block[row + index * 2 + (little ? 1 : 0)] ?? 0;
  }
  const max = (1 << bits) - 1;
  return (block, row, index) => {
    const bit = index * bits;
    const byte = block[row + (bit >> 3)] ?? 0;
    return Math.round((((byte >> (8 - bits - (bit & 7))) & max) * 255) / max);
  };
}

function toRgba(
  image: Uint8Array,
  width: number,
  height: number,
  format: {
    photometric: number;
    samples: number;
    bits: number;
    alpha: number | undefined;
    colorMap: readonly number[] | undefined;
  }
): TiffPixels | undefined {
  const { photometric, samples, bits, alpha, colorMap } = format;
  const colour = photometric === 2 ? 3 : photometric === 5 ? 4 : 1;
  if (samples < colour || (photometric === 3 && colorMap === undefined)) {
    return undefined;
  }
  const hasAlpha = samples > colour && (alpha === 1 || alpha === 2);
  const premultiplied = hasAlpha && alpha === 1;
  const rgba = new Uint8Array(width * height * 4);
  const entries = 1 << bits;
  const max = (1 << bits) - 1;
  for (let index = 0; index < width * height; index++) {
    const from = index * samples;
    const to = index * 4;
    let r: number;
    let g: number;
    let b: number;
    switch (photometric) {
      case 0:
        r = g = b = 255 - image[from]!;
        break;
      case 1:
        r = g = b = image[from]!;
        break;
      case 3: {
        // The palette is indexed by the sample as stored, which was scaled to 8 bits on the way in.
        const entry = Math.round((image[from]! * max) / 255);
        r = colorMap![entry]! >> 8;
        g = colorMap![entries + entry]! >> 8;
        b = colorMap![entries * 2 + entry]! >> 8;
        break;
      }
      case 5: {
        const k = 255 - image[from + 3]!;
        r = Math.round(((255 - image[from]!) * k) / 255);
        g = Math.round(((255 - image[from + 1]!) * k) / 255);
        b = Math.round(((255 - image[from + 2]!) * k) / 255);
        break;
      }
      default:
        r = image[from]!;
        g = image[from + 1]!;
        b = image[from + 2]!;
    }
    const a = hasAlpha ? image[from + colour]! : 255;
    if (premultiplied && a > 0 && a < 255) {
      r = Math.min(255, Math.round((r * 255) / a));
      g = Math.min(255, Math.round((g * 255) / a));
      b = Math.min(255, Math.round((b * 255) / a));
    }
    rgba[to] = r;
    rgba[to + 1] = g;
    rgba[to + 2] = b;
    rgba[to + 3] = a;
  }
  return { width, height, rgba };
}
