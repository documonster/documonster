/**
 * A raster picture file — PNG, JPEG, GIF, BMP or TIFF — as 8-bit RGBA, for what holds a picture in a form other than
 * the one it came in: an `.xls` background bitmap, a PDF page, an EMF+ image. Here beside the PNG and TIFF decoders,
 * which are this module's; the others are in `utils`.
 */

import { ArchiveError } from "@archive/core/errors";
import { decodePngPixels, isPng } from "@archive/png-decode";
import { decodeTiff, isTiff } from "@archive/tiff-decode";
import { decodeBmp } from "@utils/dib";
import { decodeGif, isGif } from "@utils/gif";
import { decodeJpeg, isJpeg } from "@utils/jpeg";

/** Decoded pixels: `width × height × 4` bytes, rows top first. */
export interface RasterPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

/**
 * The pixels of `bytes`, a picture of `extension` (`png`, `jpg`, `tif`, …) — or, without one, of the format its
 * signature names. `undefined` for a format this does not decode, or a file that does not decode as its format.
 */
export function decodeRasterImage(bytes: Uint8Array, extension?: string): RasterPixels | undefined {
  switch (extension === undefined ? sniff(bytes) : extension.toLowerCase()) {
    case "png":
      try {
        return decodePngPixels(bytes);
      } catch (error) {
        // A PNG the decoder refuses; anything else is a bug and propagates.
        if (error instanceof ArchiveError) {
          return undefined;
        }
        throw error;
      }
    case "jpeg":
    case "jpg":
      return decodeJpeg(bytes);
    case "gif":
      return decodeGif(bytes);
    case "bmp":
      return decodeBmp(bytes);
    case "tif":
    case "tiff":
      return decodeTiff(bytes);
    default:
      return undefined;
  }
}

function sniff(bytes: Uint8Array): string | undefined {
  return isPng(bytes)
    ? "png"
    : isJpeg(bytes)
      ? "jpeg"
      : isGif(bytes)
        ? "gif"
        : bytes[0] === 0x42 && bytes[1] === 0x4d
          ? "bmp"
          : isTiff(bytes)
            ? "tiff"
            : undefined;
}
