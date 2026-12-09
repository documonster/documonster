/**
 * PNG decoder: a PNG's pixels as 8-bit RGBA, for every image the format can hold — each colour type (greyscale,
 * truecolour, palette, each with or without alpha), each bit depth (1, 2, 4, 8, 16), `tRNS` transparency and Adam7
 * interlacing.
 *
 * It sits beside the encoder because a PNG is DEFLATE and filtered scanlines, both of which this module owns, and it
 * serves the modules above: a PDF embeds a PNG's samples (`pdf/render/png-decoder.ts` splits them into colour and a
 * soft mask), and an `.xls` sheet background is a bitmap, so a PNG has to become pixels before Excel can show it.
 *
 * Sixteen-bit samples keep their high byte, as every 8-bit consumer of a PNG reads them. Gamma, colour profiles and
 * the other ancillary chunks are not applied: the samples are taken as they are stored.
 */

import { ArchiveError } from "@archive/core/errors";
import { inflateImageData } from "@archive/inflate-image-data";
import { undoPngFilters } from "@archive/png-filters";
import { concatUint8Arrays } from "@utils/binary";
import { MAX_IMAGE_PIXELS } from "@utils/image-pixels";

/** A decoded PNG: `width × height × 4` bytes, rows top first. */
export interface PngPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

const SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

/** Samples per pixel, by colour type. */
const CHANNELS: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };

/** The bit depths each colour type allows (PNG spec 11.2.2). */
const BIT_DEPTHS: Readonly<Record<number, readonly number[]>> = {
  0: [1, 2, 4, 8, 16],
  2: [8, 16],
  3: [1, 2, 4, 8],
  4: [8, 16],
  6: [8, 16]
};

/** Adam7's seven passes: the first column and row of each, and the step between them. */
const ADAM7 = [
  { x: 0, y: 0, dx: 8, dy: 8 },
  { x: 4, y: 0, dx: 8, dy: 8 },
  { x: 0, y: 4, dx: 4, dy: 8 },
  { x: 2, y: 0, dx: 4, dy: 4 },
  { x: 0, y: 2, dx: 2, dy: 4 },
  { x: 1, y: 0, dx: 2, dy: 2 },
  { x: 0, y: 1, dx: 1, dy: 2 }
] as const;

/**
 * Why an `IHDR`'s bit depth, colour type, compression, filter and interlace methods are not a PNG this decodes, or
 * `undefined` when they are one (PNG spec 11.2.2).
 */
export function pngHeaderProblem(
  depth: number,
  type: number,
  compression: number,
  filter: number,
  interlace: number
): string | undefined {
  const allowed = BIT_DEPTHS[type];
  if (allowed === undefined) {
    return `colour type ${type} does not exist`;
  }
  if (!allowed.includes(depth)) {
    return `bit depth ${depth} is not one colour type ${type} allows`;
  }
  if (compression !== 0 || filter !== 0) {
    return `compression method ${compression} and filter method ${filter} are not PNG's (both 0)`;
  }
  if (interlace > 1) {
    return `interlace method ${interlace} does not exist`;
  }
  return undefined;
}

/** Whether `bytes` starts with the PNG signature. */
export function isPng(bytes: Uint8Array): boolean {
  return bytes.length >= 8 && SIGNATURE.every((byte, index) => bytes[index] === byte);
}

/**
 * The pixels of the PNG in `bytes`.
 *
 * @throws {ArchiveError} when it is not a PNG, is malformed, or declares more than 100 million pixels.
 */
export function decodePngPixels(bytes: Uint8Array): PngPixels {
  if (!isPng(bytes)) {
    throw new ArchiveError("not a PNG file: the signature is missing");
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let header:
    | { width: number; height: number; depth: number; type: number; interlaced: boolean }
    | undefined;
  let palette: Uint8Array | undefined;
  let transparency: Uint8Array | undefined;
  const data: Uint8Array[] = [];
  let at = 8;
  while (at + 8 <= bytes.length) {
    const length = view.getUint32(at);
    const type = String.fromCharCode(
      bytes[at + 4]!,
      bytes[at + 5]!,
      bytes[at + 6]!,
      bytes[at + 7]!
    );
    const body = bytes.subarray(at + 8, Math.min(bytes.length, at + 8 + length));
    at += 12 + length;
    if (type === "IHDR") {
      if (body.length < 13) {
        throw new ArchiveError("PNG: the IHDR chunk is truncated");
      }
      const problem = pngHeaderProblem(body[8]!, body[9]!, body[10]!, body[11]!, body[12]!);
      if (problem !== undefined) {
        throw new ArchiveError(`PNG: ${problem}`);
      }
      header = {
        width: view.getUint32(body.byteOffset - bytes.byteOffset),
        height: view.getUint32(body.byteOffset - bytes.byteOffset + 4),
        depth: body[8]!,
        type: body[9]!,
        interlaced: body[12] === 1
      };
    } else if (type === "PLTE") {
      palette = body;
    } else if (type === "tRNS") {
      transparency = body;
    } else if (type === "IDAT") {
      data.push(body);
    } else if (type === "IEND") {
      break;
    }
  }
  if (header === undefined) {
    throw new ArchiveError("PNG: no IHDR chunk");
  }
  const { width, height, depth, type, interlaced } = header;
  const channels = CHANNELS[type]!;
  if (width === 0 || height === 0) {
    throw new ArchiveError("PNG: the image has no pixels");
  }
  if (width * height > MAX_IMAGE_PIXELS) {
    throw new ArchiveError(
      `PNG: ${width} × ${height} pixels is more than the ${MAX_IMAGE_PIXELS.toLocaleString("en-US")} this decodes`
    );
  }
  if (type === 3 && palette === undefined) {
    throw new ArchiveError("PNG: a palette image with no PLTE chunk");
  }
  if (data.length === 0) {
    throw new ArchiveError("PNG: no IDAT chunk");
  }

  const bitsPerPixel = channels * depth;
  const bytesPerPixel = Math.max(1, bitsPerPixel >> 3);
  const passes = interlaced ? ADAM7 : [{ x: 0, y: 0, dx: 1, dy: 1 }];
  // The filtered scanlines' size, which bounds the inflate: a stream inflating past it is not this image.
  let expected = 0;
  for (const pass of passes) {
    const columns = Math.ceil((width - pass.x) / pass.dx);
    const rows = Math.ceil((height - pass.y) / pass.dy);
    if (columns > 0 && rows > 0) {
      expected += rows * (Math.ceil((columns * bitsPerPixel) / 8) + 1);
    }
  }
  const filtered = inflate(concatUint8Arrays(data), expected);
  const sample = sampleReader(depth);
  const toRgba = pixelWriter(type, depth, palette, transparency);
  const rgba = new Uint8Array(width * height * 4);
  let offset = 0;
  for (const pass of passes) {
    const columns = Math.ceil((width - pass.x) / pass.dx);
    const rows = Math.ceil((height - pass.y) / pass.dy);
    if (columns <= 0 || rows <= 0) {
      continue;
    }
    const rowBytes = Math.ceil((columns * bitsPerPixel) / 8);
    const size = rows * (rowBytes + 1);
    if (offset + size > filtered.length) {
      throw new ArchiveError("PNG: the image data is shorter than its size");
    }
    // Each scanline's filter type is one of the five PNG has (PNG spec 9.2), as libpng requires.
    for (let row = 0; row < rows; row++) {
      if (filtered[offset + row * (rowBytes + 1)]! > 4) {
        throw new ArchiveError(
          `PNG: filter type ${filtered[offset + row * (rowBytes + 1)]} does not exist`
        );
      }
    }
    const lines = undoPngFilters(
      filtered.subarray(offset, offset + size),
      rows,
      rowBytes,
      bytesPerPixel
    );
    offset += size;
    const samples = new Array<number>(channels);
    for (let row = 0; row < rows; row++) {
      const line = row * rowBytes;
      const y = pass.y + row * pass.dy;
      for (let column = 0; column < columns; column++) {
        for (let channel = 0; channel < channels; channel++) {
          samples[channel] = sample(lines, line, column * channels + channel);
        }
        toRgba(samples, rgba, (y * width + pass.x + column * pass.dx) * 4);
      }
    }
  }
  return { width, height, rgba };
}

/** The image data inflated (`inflateImageData`), a failure reported as this decoder's. */
function inflate(data: Uint8Array, expected: number): Uint8Array {
  try {
    return inflateImageData(data, expected);
  } catch (error) {
    throw new ArchiveError(
      `PNG: the image data does not inflate — ${error instanceof Error ? error.message : String(error)}`,
      { cause: error }
    );
  }
}

/** Reads the `index`-th sample of a scanline at `depth` bits, as stored (a 16-bit sample whole). */
function sampleReader(depth: number): (line: Uint8Array, start: number, index: number) => number {
  if (depth === 8) {
    return (line, start, index) => line[start + index]!;
  }
  if (depth === 16) {
    return (line, start, index) => (line[start + index * 2]! << 8) | line[start + index * 2 + 1]!;
  }
  const perByte = 8 / depth;
  const mask = (1 << depth) - 1;
  return (line, start, index) => {
    const byte = line[start + Math.floor(index / perByte)]!;
    return (byte >> (8 - depth * ((index % perByte) + 1))) & mask;
  };
}

/** Writes one pixel's samples as RGBA, applying the palette and `tRNS`. */
function pixelWriter(
  type: number,
  depth: number,
  palette: Uint8Array | undefined,
  transparency: Uint8Array | undefined
): (samples: readonly number[], out: Uint8Array, at: number) => void {
  // A sample scaled to 8 bits: 16-bit keeps its high byte; 1, 2 and 4 bits are spread over the byte's range.
  const max = (1 << depth) - 1;
  const scale =
    depth === 16
      ? (value: number) => value >> 8
      : (value: number) => Math.round((value * 255) / max);
  const key = (index: number): number | undefined =>
    transparency !== undefined && transparency.length >= index * 2 + 2
      ? (transparency[index * 2]! << 8) | transparency[index * 2 + 1]!
      : undefined;
  switch (type) {
    case 0: {
      const transparent = key(0);
      return (samples, out, at) => {
        const grey = scale(samples[0]!);
        out[at] = out[at + 1] = out[at + 2] = grey;
        out[at + 3] = samples[0] === transparent ? 0 : 255;
      };
    }
    case 2: {
      const keys = [key(0), key(1), key(2)];
      return (samples, out, at) => {
        out[at] = scale(samples[0]!);
        out[at + 1] = scale(samples[1]!);
        out[at + 2] = scale(samples[2]!);
        out[at + 3] =
          samples[0] === keys[0] && samples[1] === keys[1] && samples[2] === keys[2] ? 0 : 255;
      };
    }
    case 3:
      return (samples, out, at) => {
        const index = samples[0]!;
        out[at] = palette![index * 3] ?? 0;
        out[at + 1] = palette![index * 3 + 1] ?? 0;
        out[at + 2] = palette![index * 3 + 2] ?? 0;
        out[at + 3] =
          transparency !== undefined && index < transparency.length ? transparency[index]! : 255;
      };
    case 4:
      return (samples, out, at) => {
        const grey = scale(samples[0]!);
        out[at] = out[at + 1] = out[at + 2] = grey;
        out[at + 3] = scale(samples[1]!);
      };
    default:
      return (samples, out, at) => {
        out[at] = scale(samples[0]!);
        out[at + 1] = scale(samples[1]!);
        out[at + 2] = scale(samples[2]!);
        out[at + 3] = scale(samples[3]!);
      };
  }
}
