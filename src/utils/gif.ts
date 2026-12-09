/**
 * A GIF's first frame as RGBA pixels (GIF87a and GIF89a): what a format without a GIF form holds of one — a `.xls`
 * picture, which Excel saves as a PNG, and a PDF page, which embeds only PNG and JPEG data.
 *
 * The frame is drawn onto the logical screen at its position; pixels it does not cover, and those its Graphic Control
 * Extension marks transparent, are transparent. LZW codes grow to twelve bits; a clear code restarts the table and the
 * end code (or the data running out) ends the frame, as decoders written to the GIF89a specification read it.
 */

import { concatUint8Arrays } from "./binary";
import { MAX_IMAGE_PIXELS } from "./image-pixels";

/** Decoded pixels: `width × height × 4` bytes, rows top first. */
export interface GifPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

/** The first frame of `bytes`, or `undefined` when it is not a GIF this reads. */
export function decodeGif(bytes: Uint8Array): GifPixels | undefined {
  if (bytes.length < 13 || !isGif(bytes)) {
    return undefined;
  }
  const u16 = (at: number): number => bytes[at]! | (bytes[at + 1]! << 8);
  const width = u16(6);
  const height = u16(8);
  if (width === 0 || height === 0 || width * height > MAX_IMAGE_PIXELS) {
    return undefined;
  }
  const screenFlags = bytes[10]!;
  let at = 13;
  let globalTable: Uint8Array | undefined;
  if ((screenFlags & 0x80) !== 0) {
    const size = 3 << ((screenFlags & 0x07) + 1);
    globalTable = bytes.subarray(at, at + size);
    at += size;
  }
  let transparent = -1;
  while (at < bytes.length) {
    const block = bytes[at++]!;
    if (block === 0x3b) {
      return undefined;
    }
    if (block === 0x21) {
      const label = bytes[at++];
      if (label === 0xf9 && bytes[at] === 4) {
        // Graphic Control Extension: packed flags, delay, the transparent index.
        if ((bytes[at + 1]! & 0x01) !== 0) {
          transparent = bytes[at + 4]!;
        }
      }
      at = skipSubBlocks(bytes, at);
      continue;
    }
    if (block !== 0x2c) {
      return undefined;
    }
    const left = u16(at);
    const top = u16(at + 2);
    const frameWidth = u16(at + 4);
    const frameHeight = u16(at + 6);
    const flags = bytes[at + 8]!;
    at += 9;
    if (frameWidth * frameHeight > MAX_IMAGE_PIXELS) {
      return undefined;
    }
    let table = globalTable;
    if ((flags & 0x80) !== 0) {
      const size = 3 << ((flags & 0x07) + 1);
      table = bytes.subarray(at, at + size);
      at += size;
    }
    if (table === undefined) {
      return undefined;
    }
    const minimumCodeSize = bytes[at++];
    if (minimumCodeSize === undefined || minimumCodeSize < 1 || minimumCodeSize > 11) {
      return undefined;
    }
    const data = joinSubBlocks(bytes, at);
    // Pixels past what the data decodes to are not drawn: they stay transparent, as a browser leaves them.
    const { indexes, written } = decodeLzw(data, minimumCodeSize, frameWidth * frameHeight);
    const rgba = new Uint8Array(width * height * 4);
    const rows = (flags & 0x40) !== 0 ? interlacedRows(frameHeight) : undefined;
    for (let pass = 0; pass < frameHeight; pass++) {
      const y = top + (rows === undefined ? pass : rows[pass]!);
      if (y >= height) {
        continue;
      }
      for (let x = 0; x < frameWidth && pass * frameWidth + x < written; x++) {
        const index = indexes[pass * frameWidth + x]!;
        if (index === transparent || left + x >= width) {
          continue;
        }
        const out = (y * width + left + x) * 4;
        rgba[out] = table[index * 3] ?? 0;
        rgba[out + 1] = table[index * 3 + 1] ?? 0;
        rgba[out + 2] = table[index * 3 + 2] ?? 0;
        rgba[out + 3] = 255;
      }
    }
    return { width, height, rgba };
  }
  return undefined;
}

/** Whether `bytes` starts with a GIF signature. */
export function isGif(bytes: Uint8Array): boolean {
  return (
    bytes[0] === 0x47 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x38 &&
    (bytes[4] === 0x37 || bytes[4] === 0x39) &&
    bytes[5] === 0x61
  );
}

function skipSubBlocks(bytes: Uint8Array, at: number): number {
  while (at < bytes.length) {
    const size = bytes[at++]!;
    if (size === 0) {
      break;
    }
    at += size;
  }
  return at;
}

function joinSubBlocks(bytes: Uint8Array, at: number): Uint8Array {
  const parts: Uint8Array[] = [];
  while (at < bytes.length) {
    const size = bytes[at++]!;
    if (size === 0) {
      break;
    }
    parts.push(bytes.subarray(at, Math.min(bytes.length, at + size)));
    at += size;
  }
  return concatUint8Arrays(parts);
}

/** The order an interlaced frame stores its rows in: every 8th from 0, every 8th from 4, every 4th from 2, then odd. */
function interlacedRows(height: number): number[] {
  const rows: number[] = [];
  for (const [start, step] of [
    [0, 8],
    [4, 8],
    [2, 4],
    [1, 2]
  ] as const) {
    for (let y = start; y < height; y += step) {
      rows.push(y);
    }
  }
  return rows;
}

/**
 * GIF's LZW: least-significant-bit-first codes, a clear code at `1 << minimumCodeSize`, the end code after it. Returns
 * the indexes and how many of them the data held.
 */
function decodeLzw(
  data: Uint8Array,
  minimumCodeSize: number,
  pixels: number
): { indexes: Uint8Array; written: number } {
  const out = new Uint8Array(pixels);
  const clear = 1 << minimumCodeSize;
  const end = clear + 1;
  const prefix = new Int16Array(4096);
  const suffix = new Uint8Array(4096);
  const first = new Uint8Array(4096);
  const length = new Uint16Array(4096);
  for (let code = 0; code < clear; code++) {
    suffix[code] = code;
    first[code] = code;
    length[code] = 1;
    prefix[code] = -1;
  }
  let codeSize = minimumCodeSize + 1;
  let next = end + 1;
  let previous = -1;
  let written = 0;
  let buffer = 0;
  let bits = 0;
  let at = 0;
  while (written < pixels) {
    while (bits < codeSize && at < data.length) {
      buffer |= data[at++]! << bits;
      bits += 8;
    }
    if (bits < codeSize) {
      break;
    }
    const code = buffer & ((1 << codeSize) - 1);
    buffer >>>= codeSize;
    bits -= codeSize;
    if (code === clear) {
      codeSize = minimumCodeSize + 1;
      next = end + 1;
      previous = -1;
      continue;
    }
    if (code === end) {
      break;
    }
    let entry = code;
    if (previous === -1) {
      if (code >= clear) {
        break;
      }
      out[written++] = code;
      previous = code;
      continue;
    }
    if (code > next || (code >= clear && code < next && length[code] === 0)) {
      break;
    }
    const known = code < next;
    if (next < 4096) {
      // The new entry: the previous string plus the first character of this one (or of itself, for the KwKwK case).
      prefix[next] = previous;
      suffix[next] = known ? first[code]! : first[previous]!;
      first[next] = first[previous]!;
      length[next] = length[previous]! + 1;
      if (!known) {
        entry = next;
      }
      next++;
      if (next === 1 << codeSize && codeSize < 12) {
        codeSize++;
      }
    } else if (!known) {
      break;
    }
    // Write the string backwards from its last character.
    const size = length[entry]!;
    let position = Math.min(pixels, written + size) - 1;
    let walk = entry;
    for (let skip = written + size - 1 - position; skip > 0; skip--) {
      walk = prefix[walk]!;
    }
    while (walk !== -1 && position >= written) {
      out[position--] = suffix[walk]!;
      walk = prefix[walk]!;
    }
    written = Math.min(pixels, written + size);
    previous = code;
  }
  return { indexes: out, written };
}
