import { ExcelError } from "@excel/errors";
import { BiffId } from "@excel/xls/biff/record-ids";
import {
  BiffStreamBuilder,
  encodeContinuedRecord,
  encodeExtSst,
  encodeRecord,
  encodeSst,
  shortXlUnicodeString,
  xlUnicodeString
} from "@excel/xls/biff/writer";
import { describe, expect, it } from "vitest";

/** Split encoded bytes back into `[id, payload]` pairs. */
function split(bytes: Uint8Array): [number, Uint8Array][] {
  const out: [number, Uint8Array][] = [];
  let at = 0;
  while (at < bytes.length) {
    const id = bytes[at]! | (bytes[at + 1]! << 8);
    const length = bytes[at + 2]! | (bytes[at + 3]! << 8);
    out.push([id, bytes.subarray(at + 4, at + 4 + length)]);
    at += 4 + length;
  }
  return out;
}

describe("BIFF8 strings", () => {
  it("stores a Latin-1 string compressed and anything wider as UTF-16", () => {
    expect([...xlUnicodeString("Ab")]).toEqual([2, 0, 0, 0x41, 0x62]);
    expect([...xlUnicodeString("é")]).toEqual([1, 0, 0, 0xe9]);
    expect([...xlUnicodeString("中")]).toEqual([1, 0, 1, 0x2d, 0x4e]);
    expect([...shortXlUnicodeString("Ab")]).toEqual([2, 0, 0x41, 0x62]);
    expect(() => shortXlUnicodeString("x".repeat(256))).toThrow(ExcelError);
  });
});

describe("BIFF8 records", () => {
  it("refuses a payload past 8,224 bytes rather than splitting a record that may not continue", () => {
    expect(() => encodeRecord(0x00e5, new Uint8Array(8225))).toThrow(ExcelError);
    expect(encodeRecord(0x00e5, new Uint8Array(8224)).length).toBe(8228);
  });

  it("splits a continuable payload into the record and Continue records of at most 8,224 bytes", () => {
    const payload = Uint8Array.from({ length: 20_000 }, (_, index) => index & 0xff);
    const parts = split(encodeContinuedRecord(0x00eb, payload));
    expect(parts.map(([id, data]) => [id, data.length])).toEqual([
      [0x00eb, 8224],
      [BiffId.Continue, 8224],
      [BiffId.Continue, 20_000 - 2 * 8224]
    ]);
    expect(parts.flatMap(([, data]) => [...data])).toEqual([...payload]);
  });

  it("knows the offset of every record and patches a field once a later position is known", () => {
    const stream = new BiffStreamBuilder();
    const first = stream.append(0x0085, new Uint8Array(4));
    stream.append(0x000a);
    stream.patchUint32(first, 0x12345678);
    const bytes = stream.toUint8Array();
    expect(first).toBe(4);
    expect(stream.position).toBe(12);
    expect([...bytes.subarray(4, 8)]).toEqual([0x78, 0x56, 0x34, 0x12]);
  });
});

describe("SST", () => {
  it("restarts a string split across a Continue with a fresh option byte", () => {
    // One long compressed string: the header in the SST, the characters spilling into a Continue.
    const text = "a".repeat(10_000);
    const sst = encodeSst([{ text }], 1);
    const parts = split(sst.bytes);
    expect(parts[0]![0]).toBe(BiffId.SST);
    expect(parts[1]![0]).toBe(BiffId.Continue);
    // SST: cstTotal, cstUnique, cch, grbit, then 8,224 - 11 characters.
    expect(parts[0]![1].length).toBe(8224);
    expect(parts[0]![1][10]).toBe(0);
    // The Continue starts with the option byte, then the rest of the characters.
    expect(parts[1]![1][0]).toBe(0);
    expect(parts[1]![1].length).toBe(1 + 10_000 - (8224 - 11));
  });

  it("never splits a string header, and keeps UTF-16 characters whole", () => {
    const filler = "b".repeat(8224 - 8 - 3 - 2);
    // The filler leaves two bytes: too few for the next header and its first character.
    const sst = encodeSst([{ text: filler }, { text: "中文" }], 2);
    const parts = split(sst.bytes);
    expect(parts.map(([id]) => id)).toEqual([BiffId.SST, BiffId.Continue]);
    expect([...parts[1]![1]]).toEqual([2, 0, 1, 0x2d, 0x4e, 0x87, 0x65]);
    // The SST record ended two bytes short of full: 8,222 bytes of payload and its header.
    expect(sst.positions[1]).toEqual({ streamOffset: 8226 + 4, recordOffset: 4 });
  });

  it("writes rich runs after the characters, four bytes each, and flags them", () => {
    const sst = encodeSst(
      [
        {
          text: "ab",
          runs: [
            { at: 0, font: 5 },
            { at: 1, font: 6 }
          ]
        }
      ],
      1
    );
    const [[, data]] = split(sst.bytes) as [[number, Uint8Array]];
    expect([...data.subarray(8)]).toEqual([2, 0, 0x08, 2, 0, 0x61, 0x62, 0, 0, 5, 0, 1, 0, 6, 0]);
  });

  it("indexes every eighth string in ExtSST by its stream and record offsets", () => {
    const sst = encodeSst(
      Array.from({ length: 17 }, (_, index) => ({ text: `s${index}` })),
      17
    );
    const ext = encodeExtSst(sst.positions, 1000);
    expect(ext[0]).toBe(8);
    // Three buckets: strings 0, 8 and 16.
    expect(ext.length).toBe(2 + 3 * 8);
    const view = new DataView(ext.buffer);
    expect(view.getUint32(2, true)).toBe(1000 + 12);
    expect(view.getUint16(6, true)).toBe(12);
  });
});
