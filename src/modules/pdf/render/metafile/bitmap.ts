/** What both metafile readers share: bitmap helpers, and a reader of a record's fields that never reads past the file. */

/** Whether a DIB stores its rows bottom first: a core header always does, an info header when its height is positive. */
export function dibIsBottomUp(dib: Uint8Array): boolean {
  const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
  return view.getUint32(0, true) === 12 || view.getInt32(8, true) > 0;
}

/**
 * The part of a bitmap a record copies. A `StretchDIBits`-style record counts its source rows from the bottom of a
 * bottom-up bitmap, as GDI does; a blit counts them from the top.
 */
export function cropDib(
  pixels: { width: number; height: number; rgba: Uint8Array },
  source: { x: number; y: number; width: number; height: number },
  fromBottom: boolean
): { width: number; height: number; rgba: Uint8Array } {
  const width = Math.max(1, Math.min(pixels.width, Math.abs(source.width) || pixels.width));
  const height = Math.max(1, Math.min(pixels.height, Math.abs(source.height) || pixels.height));
  const x0 = Math.max(0, Math.min(pixels.width - width, source.x));
  const top = fromBottom ? pixels.height - source.y - height : source.y;
  const y0 = Math.max(0, Math.min(pixels.height - height, top));
  if (x0 === 0 && y0 === 0 && width === pixels.width && height === pixels.height) {
    return pixels;
  }
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    const from = ((y0 + y) * pixels.width + x0) * 4;
    rgba.set(pixels.rgba.subarray(from, from + width * 4), y * width * 4);
  }
  return { width, height, rgba };
}

export function averageColor(rgba: Uint8Array): { r: number; g: number; b: number } {
  let [r, g, b] = [0, 0, 0];
  const count = rgba.length / 4;
  for (let index = 0; index < rgba.length; index += 4) {
    r += rgba[index]!;
    g += rgba[index + 1]!;
    b += rgba[index + 2]!;
  }
  return count === 0
    ? { r: 0.5, g: 0.5, b: 0.5 }
    : { r: r / count / 255, g: g / count / 255, b: b / count / 255 };
}

/**
 * A record's fields, little-endian. A field past the end of the file reads as zero: a record whose offsets or counts
 * point outside the file then draws what it can, instead of ending the picture there.
 */
export interface FieldView {
  getInt16(at: number, littleEndian: true): number;
  getUint16(at: number, littleEndian: true): number;
  getInt32(at: number, littleEndian: true): number;
  getUint32(at: number, littleEndian: true): number;
  getFloat32(at: number, littleEndian: true): number;
}

export function fieldView(bytes: Uint8Array): FieldView {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const read =
    (size: number, get: (at: number) => number) =>
    (at: number): number =>
      at >= 0 && at + size <= bytes.length ? get(at) : 0;
  const i16 = read(2, at => view.getInt16(at, true));
  const u16 = read(2, at => view.getUint16(at, true));
  const i32 = read(4, at => view.getInt32(at, true));
  const u32 = read(4, at => view.getUint32(at, true));
  const f32 = read(4, at => view.getFloat32(at, true));
  return {
    getInt16: at => i16(at),
    getUint16: at => u16(at),
    getInt32: at => i32(at),
    getUint32: at => u32(at),
    getFloat32: at => f32(at)
  };
}
