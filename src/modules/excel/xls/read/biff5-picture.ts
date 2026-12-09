/**
 * A BIFF5 (Excel 5.0/95) picture: the `ImData` record that follows the picture's `Obj`, as an image the model holds.
 *
 * BIFF8 keeps a picture's original bytes in the drawing layer; BIFF5 has no drawing layer and stores a device-independent
 * bitmap or a Windows metafile instead. Excel 16 writes every picture it saves into a BIFF5 file as a bitmap (`cf` 9),
 * an EMF or a WMF included, which is read as a PNG (see `dib.ts`). A Windows metafile (`cf` 2, Excel 5.0/95's own
 * form) is an 8-byte `METAFILEPICT` header and then the metafile's records, which are the picture: Excel 16 reads the
 * same bytes, and saves them as its XLSX's image. A metafile from a Macintosh (`env` 2) and a picture in Excel's native
 * form (`cf` 0x0E) have no form here and are reported.
 */

import { dibToPng } from "@excel/xls/read/dib";

/** `ImData.cf`: a Windows metafile, a device-independent bitmap. */
const CF_METAFILE = 0x0002;
const CF_BITMAP = 0x0009;
/** `ImData.env`: Windows. */
const ENV_WINDOWS = 0x0001;

/** A BIFF5 picture's image: its bytes and the extension its part is named with. */
export interface Biff5PictureImage {
  readonly data: Uint8Array;
  readonly extension: "png" | "wmf";
}

/**
 * The image an `ImData` payload holds, or why there is none. `payload` is the whole record, its `Continue`s joined:
 * `cf`, `env`, `lcb`, then `lcb` bytes of image data.
 */
export function readBiff5Picture(payload: Uint8Array): Biff5PictureImage | { reason: string } {
  if (payload.length < 8) {
    return { reason: "a picture whose data is cut short" };
  }
  const view = new DataView(payload.buffer, payload.byteOffset, payload.byteLength);
  const cf = view.getUint16(0, true);
  const env = view.getUint16(2, true);
  const image = payload.subarray(8, 8 + view.getUint32(4, true));
  if (cf === CF_METAFILE) {
    if (env !== ENV_WINDOWS) {
      return { reason: "a picture stored as a Macintosh metafile" };
    }
    return image.length <= 8
      ? { reason: "a picture whose data is cut short" }
      : { data: image.slice(8), extension: "wmf" };
  }
  if (cf !== CF_BITMAP) {
    return { reason: `a picture stored as ${cf === 0x000e ? "native data" : `format ${cf}`}` };
  }
  const png = dibToPng(image);
  return png === undefined
    ? { reason: "a bitmap in a form this reader does not decode" }
    : { data: png, extension: "png" };
}
