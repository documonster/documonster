/**
 * A PNG's samples as a PDF image embeds them: RGB, and the alpha apart for the soft mask (`/SMask`).
 *
 * The decoding is `@archive/png-decode`'s, which reads every PNG the format allows. This decoder used to carry its
 * own, which read only 8-bit, non-interlaced images, so an interlaced PNG, a 16-bit one or a 1-bit one could not be
 * placed on a page at all.
 */

import { decodePngPixels } from "@archive/png-decode";

export interface DecodedPng {
  width: number;
  height: number;
  /** Raw RGB pixel data (3 bytes per pixel, row-major) */
  pixels: Uint8Array;
  /** Alpha channel (1 byte per pixel) — null if image is fully opaque */
  alpha: Uint8Array | null;
  /** Bits per component (always 8 after decoding) */
  bitsPerComponent: number;
}

/**
 * Decode a PNG file to raw RGB pixels for PDF embedding.
 * @throws on invalid PNG data
 */
export function decodePng(data: Uint8Array): DecodedPng {
  const { width, height, rgba } = decodePngPixels(data);
  const count = width * height;
  const pixels = new Uint8Array(count * 3);
  const alpha = new Uint8Array(count);
  let opaque = true;
  for (let index = 0; index < count; index++) {
    pixels[index * 3] = rgba[index * 4]!;
    pixels[index * 3 + 1] = rgba[index * 4 + 1]!;
    pixels[index * 3 + 2] = rgba[index * 4 + 2]!;
    alpha[index] = rgba[index * 4 + 3]!;
    opaque &&= alpha[index] === 255;
  }
  return { width, height, pixels, alpha: opaque ? null : alpha, bitsPerComponent: 8 };
}
