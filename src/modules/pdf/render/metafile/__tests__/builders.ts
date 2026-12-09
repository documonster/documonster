/** Builders for metafile fixtures: records written field by field, as [MS-EMF], [MS-EMFPLUS] and [MS-WMF] lay them out. */

/** Little-endian bytes from a list of fields: `i32` numbers by default, or `["f32", x]`, `["u16", x]`, `["u8", x]`, raw bytes. */
export type Field = number | readonly ["f32" | "u16" | "i16" | "u8", number] | Uint8Array;

export function bytes(...fields: readonly Field[]): Uint8Array {
  const parts: Uint8Array[] = fields.map(field => {
    if (field instanceof Uint8Array) {
      return field;
    }
    const [kind, value] = typeof field === "number" ? (["i32", field] as const) : field;
    const size = kind === "u8" ? 1 : kind === "u16" || kind === "i16" ? 2 : 4;
    const out = new Uint8Array(size);
    const view = new DataView(out.buffer);
    if (kind === "f32") {
      view.setFloat32(0, value, true);
    } else if (kind === "u8") {
      view.setUint8(0, value);
    } else if (kind === "u16") {
      view.setUint16(0, value, true);
    } else if (kind === "i16") {
      view.setInt16(0, value, true);
    } else {
      view.setInt32(0, value | 0, true);
    }
    return out;
  });
  const out = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

export function utf16(text: string): Uint8Array {
  return bytes(...Array.from(text, character => ["u16", character.charCodeAt(0)] as const));
}

/** An EMF record: its type, its size, its body padded to four bytes. */
export function emr(type: number, ...fields: readonly Field[]): Uint8Array {
  const body = bytes(...fields);
  const padded = new Uint8Array(Math.ceil(body.length / 4) * 4);
  padded.set(body);
  return bytes(type, 8 + padded.length, padded);
}

/**
 * An EMF: a header — bounds, a frame in 0.01 mm, a 1000 × 1000-pixel reference device 100 mm square (ten pixels a
 * millimetre) unless given — the records, and `EMR_EOF`.
 */
export function emf(
  records: readonly Uint8Array[],
  options: {
    frame?: readonly [number, number, number, number];
    device?: readonly [number, number];
  } = {}
): Uint8Array {
  const frame = options.frame ?? [0, 0, 1000, 1000];
  const device = options.device ?? [1000, 1000];
  const header = bytes(
    1,
    108,
    0,
    0,
    100,
    100,
    ...frame,
    0x464d4520,
    0x10000,
    0,
    records.length + 2,
    ["u16", 16],
    ["u16", 0],
    0,
    0,
    0,
    ...device,
    100,
    100,
    0,
    0,
    0,
    100000,
    100000
  );
  const eof = emr(14, 0, 16, 20);
  return bytes(header, ...records, eof);
}

/** An `EMR_GDICOMMENT` carrying EMF+ records. */
export function emfPlus(...records: readonly Uint8Array[]): Uint8Array {
  const data = bytes(0x2b464d45, ...records);
  return emr(70, data.length, data);
}

/** An EMF+ record: type, flags, size, data size, data padded to four bytes. */
export function plus(type: number, flags: number, ...fields: readonly Field[]): Uint8Array {
  const data = bytes(...fields);
  const padded = new Uint8Array(Math.ceil(data.length / 4) * 4);
  padded.set(data);
  return bytes(["u16", type], ["u16", flags], 12 + padded.length, data.length, padded);
}

/** The EMF+ header record: dual (GDI records draw too), at 96 DPI. */
export function plusHeader(): Uint8Array {
  return plus(0x4001, 1, 0xdbc01002, 0, 96, 96);
}

/** The EMF+ end-of-file record. */
export function plusEof(): Uint8Array {
  return plus(0x4002, 0);
}

const GRAPHICS_VERSION = 0xdbc01002;

/** An EMF+ solid brush object's data. */
export function solidBrush(argb: number): Field[] {
  return [GRAPHICS_VERSION, 0, argb];
}

/** An EMF+ pen object's data: no optional fields, `width` in world units, a solid brush. */
export function pen(
  width: number,
  argb: number,
  optional: { flags?: number; fields?: Field[] } = {}
): Field[] {
  return [
    GRAPHICS_VERSION,
    0,
    optional.flags ?? 0,
    0,
    ["f32", width],
    ...(optional.fields ?? []),
    ...solidBrush(argb)
  ];
}

/** A WMF record: its size in words, its function, its parameters (16-bit unless given). */
export function metaRecord(fn: number, ...fields: readonly Field[]): Uint8Array {
  const body = bytes(
    ...fields.map(field => (typeof field === "number" ? (["i16", field] as const) : field))
  );
  const padded = new Uint8Array(Math.ceil(body.length / 2) * 2);
  padded.set(body);
  return bytes((6 + padded.length) / 2, ["u16", fn], padded);
}

/** A placeable WMF: the 22-byte header with its box (in units of which `inch` make an inch), `META_HEADER`, records, EOF. */
export function wmf(
  records: readonly Uint8Array[],
  box: readonly [number, number, number, number] = [0, 0, 1000, 1000],
  inch = 1000
): Uint8Array {
  const placeable = bytes(
    0x9ac6cdd7,
    ["u16", 0],
    ["i16", box[0]],
    ["i16", box[1]],
    ["i16", box[2]],
    ["i16", box[3]],
    ["u16", inch],
    0,
    ["u16", 0]
  );
  const body = bytes(...records, metaRecord(0));
  const header = bytes(["u16", 1], ["u16", 9], ["u16", 0x300], 9 + body.length / 2, ["u16", 0], 0, [
    "u16",
    0
  ]);
  return bytes(placeable, header, body);
}

/** A 24-bit bottom-up DIB (`BITMAPINFOHEADER` and pixels) of `width × height`, each pixel `[r, g, b]` by its row from the top. */
export function dib(
  width: number,
  height: number,
  pixel: (x: number, y: number) => readonly [number, number, number]
): Uint8Array {
  const stride = Math.ceil((width * 3) / 4) * 4;
  const rows = new Uint8Array(stride * height);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const [r, g, b] = pixel(x, y);
      rows.set([b, g, r], (height - 1 - y) * stride + x * 3);
    }
  }
  return bytes(40, width, height, ["u16", 1], ["u16", 24], 0, rows.length, 0, 0, 0, 0, rows);
}
