/**
 * A sheet's background picture in an `.xls` (`BkHim`, [MS-XLS] 2.4.19): a bitmap, whatever the picture was given as —
 * a device-independent bitmap with a `BITMAPCOREHEADER`, 24 bits a pixel, rows bottom first, as Excel 16 stores every
 * background it saves. Transparency becomes black in proportion, as Excel flattens it: each channel times the
 * pixel's alpha.
 */

import { decodeRasterImage, type RasterPixels } from "@archive/raster-decode";
import type { WorkbookModel } from "@excel/core/workbook-model";
import type { WorksheetModel } from "@excel/core/worksheet";
import { BiffId } from "@excel/xls/biff/record-ids";
import type { BiffStreamBuilder } from "@excel/xls/biff/writer";
import { mediaBytes } from "@excel/xls/write/pictures";
import { BinaryWriter } from "@utils/binary";

/** A `BITMAPCOREHEADER` holds the size in 16 bits. */
const MAX_SIDE = 0xffff;

/**
 * The `BkHim` payload of the sheet's background, or why there is none to write. `undefined` when the sheet has no
 * background.
 */
export async function prepareBackground(
  worksheet: WorksheetModel,
  model: WorkbookModel
): Promise<{ readonly payload: Uint8Array } | { readonly reason: string } | undefined> {
  const background = (worksheet.media ?? []).find(
    (medium: { type?: string }) => medium.type === "background"
  ) as { imageId?: string | number } | undefined;
  if (background === undefined) {
    return undefined;
  }
  const medium = model.media?.[Number(background.imageId)];
  const bytes = medium === undefined ? undefined : await mediaBytes(medium);
  if (medium === undefined || bytes === undefined) {
    return { reason: "background image with no data" };
  }
  const pixels = decodeRasterImage(bytes, medium.extension);
  if (pixels === undefined) {
    return {
      reason: `background image in ${medium.extension} format, which this writer cannot turn into a bitmap`
    };
  }
  if (pixels.width > MAX_SIDE || pixels.height > MAX_SIDE) {
    return {
      reason: `background image ${pixels.width} × ${pixels.height} pixels, larger than an .xls bitmap holds`
    };
  }
  return { payload: bkHim(pixels) };
}

function bkHim({ width, height, rgba }: RasterPixels): Uint8Array {
  const stride = Math.ceil((width * 3) / 4) * 4;
  const size = 12 + stride * height;
  const out = new BinaryWriter()
    .writeUint16(0x0009) // cf: a bitmap
    .writeUint16(0x0001) // reserved, as Excel writes it
    .writeUint32(size)
    .writeUint32(12) // BITMAPCOREHEADER
    .writeUint16(width)
    .writeUint16(height)
    .writeUint16(1) // planes
    .writeUint16(24);
  const rows = new Uint8Array(stride * height);
  for (let y = 0; y < height; y++) {
    const row = (height - 1 - y) * stride;
    for (let x = 0; x < width; x++) {
      const at = (y * width + x) * 4;
      const alpha = rgba[at + 3]!;
      const flatten = (value: number): number =>
        alpha === 255 ? value : Math.round((value * alpha) / 255);
      rows[row + x * 3] = flatten(rgba[at + 2]!);
      rows[row + x * 3 + 1] = flatten(rgba[at + 1]!);
      rows[row + x * 3 + 2] = flatten(rgba[at]!);
    }
  }
  return out.writeBytes(rows).toUint8Array();
}

/** The `BkHim` record, with its `Continue`s when the bitmap is longer than one record holds. */
export function appendBackground(stream: BiffStreamBuilder, payload: Uint8Array): void {
  stream.appendContinued(BiffId.BkHim, payload);
}
