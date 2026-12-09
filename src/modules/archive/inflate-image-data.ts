/**
 * An image's DEFLATE data inflated, as PNG's `IDAT` and TIFF's DEFLATE strips hold it: a zlib stream whose Adler-32
 * is not checked, or, with no zlib header, raw DEFLATE — leniencies the image decoders a viewer uses have too.
 */

import { decompressSync } from "@archive/compression/compress";

/**
 * `data` inflated to at most `expected` bytes. What inflates past them is ignored, as libpng and libtiff ignore it; a
 * stream inflating to more than twice them is not one of the image, and throws.
 */
export function inflateImageData(data: Uint8Array, expected: number): Uint8Array {
  const zlib =
    data.length > 6 && (data[0]! & 0x0f) === 8 && ((data[0]! << 8) | data[1]!) % 31 === 0;
  return decompressSync(zlib ? data.subarray(2, data.length - 4) : data, {
    maxOutputLength: expected * 2 + 1024
  }).subarray(0, expected);
}
