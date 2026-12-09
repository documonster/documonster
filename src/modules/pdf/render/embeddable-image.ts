/**
 * A picture as a PDF page embeds it. An image XObject is written from PNG or JPEG data (`Builder` decodes a PNG to its
 * samples, and passes a JPEG through as `DCTDecode`), so a picture in another raster format becomes a PNG first: a
 * GIF's first frame, a BMP's bitmap, a TIFF's first image — and a PNG is decoded too, to be sure it decodes. The two
 * bridges that put a document's pictures on a page — a workbook's and a Word document's — share this, so a format one
 * of them can draw the other can too.
 *
 * An EMF or a WMF is drawing commands rather than pixels; it is passed on as it is, to be drawn as vectors
 * (`metafile-pdf.ts`), when it is one this library reads. A PICT has no form here.
 */

import { encodePng } from "@archive/png";
import { decodeRasterImage, type RasterPixels } from "@archive/raster-decode";
import { readMetafile, type MetafileFormat } from "@pdf/render/metafile/read";

/** A picture as a page takes it, and — for a metafile — what of it is not drawn, or drawn approximately. */
export interface EmbeddableImage {
  readonly data: Uint8Array;
  readonly format: "png" | "jpeg" | MetafileFormat;
  readonly skipped?: readonly string[];
}

/** Whether a picture of `extension` has a form on a page, which {@link embeddableImage} gives it when its data decodes. */
export function hasPageForm(extension: string | undefined): boolean {
  return ["png", "jpeg", "jpg", "gif", "bmp", "tif", "tiff", "emf", "wmf"].includes(
    extension?.toLowerCase() ?? ""
  );
}

/** The data a page draws the picture in `data` from, given its format by extension; `undefined` when it has none. */
export function embeddableImage(
  data: Uint8Array,
  extension: string | undefined
): EmbeddableImage | undefined {
  const pixels = (decoded: RasterPixels | undefined) =>
    decoded === undefined
      ? undefined
      : { data: encodePng(decoded.rgba, decoded.width, decoded.height), format: "png" as const };
  switch (extension?.toLowerCase()) {
    case "png":
      // Decoded to be sure it is one: a page decodes it to its samples when it is written, and one that does not
      // decode would fail the whole document there rather than leave out the one picture.
      return decodeRasterImage(data, "png") === undefined ? undefined : { data, format: "png" };
    case "jpeg":
    case "jpg":
      return { data, format: "jpeg" };
    case "gif":
    case "bmp":
    case "tif":
    case "tiff":
      return pixels(decodeRasterImage(data, extension));
    case "emf":
    case "wmf": {
      const picture = readMetafile(data, extension.toLowerCase() as MetafileFormat);
      return picture === undefined
        ? undefined
        : { data, format: extension.toLowerCase() as MetafileFormat, skipped: picture.skipped };
    }
    default:
      return undefined;
  }
}

/** The extension of a picture's MIME type (`image/tiff` → `tiff`), for {@link embeddableImage}. */
export function imageExtensionOfMime(mimeType: string): string | undefined {
  const match = /^image\/(?:x-)?([a-z0-9.+-]+)$/i.exec(mimeType.trim());
  return match === null ? undefined : match[1]!.toLowerCase().replace(/^ms-bmp$/, "bmp");
}
