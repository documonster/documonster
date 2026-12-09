/**
 * A device-independent bitmap as a PNG: what a BIFF5 picture is, and what an `OfficeArtBlipDIB` in a BIFF8 drawing
 * holds. The bitmap is read by `@utils/dib`.
 */

import { encodePng } from "@archive/png";
import { decodeDib } from "@utils/dib";

/** The PNG of a DIB (its header, palette and pixels, without a file header), or `undefined` for a form not read. */
export function dibToPng(dib: Uint8Array): Uint8Array | undefined {
  const pixels = decodeDib(dib);
  return pixels === undefined ? undefined : encodePng(pixels.rgba, pixels.width, pixels.height);
}
