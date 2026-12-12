/**
 * A ZIP64 data descriptor is 24 bytes, its sizes eight bytes each, and a reader walking the local headers can only
 * know that from the entry's local header (APPNOTE 4.3.9.2) — or, for an entry that outgrew 32 bits after its header
 * went out, from the descriptor itself. The streaming writer gave a `zip64: true` entry a 24-byte descriptor behind a
 * header that did not say so, and the streaming reader only knew the 16-byte kind, so it could not read the archive
 * back at all.
 */
import { Readable } from "node:stream";

import type { ZipEntry } from "@archive/unzip/stream";
import { createParse } from "@archive/unzip/stream";
import { StreamingZip, ZipDeflateFile } from "@archive/zip/stream";
import { describe, expect, it } from "vitest";

const LOCAL_HEADER = 0x04034b50;
const CENTRAL_HEADER = 0x02014b50;
const ZIP64_EXTRA = 0x0001;

async function archive(
  entries: readonly [string, Uint8Array][],
  level: number,
  chunk = 1000,
  zip64 = true
): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  let done!: () => void;
  const finished = new Promise<void>(resolve => (done = resolve));
  const zip = new StreamingZip((err, data, final) => {
    if (err) {
      throw err;
    }
    if (data.length > 0) {
      chunks.push(data);
    }
    if (final) {
      done();
    }
  });
  for (const [name, data] of entries) {
    const file = new ZipDeflateFile(name, {
      level,
      zip64,
      modTime: new Date(0),
      smartStore: false
    });
    zip.add(file);
    for (let at = 0; at < data.length; at += chunk) {
      await file.push(data.subarray(at, at + chunk), at + chunk >= data.length);
    }
    await file.complete();
  }
  zip.end();
  await finished;
  return Uint8Array.from(Buffer.concat(chunks));
}

async function walk(bytes: Uint8Array): Promise<[string, Uint8Array][]> {
  const parse = createParse({ forceStream: true });
  Readable.from([bytes]).pipe(parse);
  const out: [string, Uint8Array][] = [];
  for await (const entry of parse) {
    out.push([(entry as ZipEntry).path, Uint8Array.from(await (entry as ZipEntry).buffer())]);
  }
  return out;
}

/** The first local header's sizes and whether its extra field has a ZIP64 record. */
function firstHeader(bytes: Uint8Array) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  expect(view.getUint32(0, true)).toBe(LOCAL_HEADER);
  const nameLength = view.getUint16(26, true);
  const extraLength = view.getUint16(28, true);
  let zip64 = false;
  for (let at = 30 + nameLength; at + 4 <= 30 + nameLength + extraLength;) {
    zip64 ||= view.getUint16(at, true) === ZIP64_EXTRA;
    at += 4 + view.getUint16(at + 2, true);
  }
  return { compressedSize: view.getUint32(18, true), zip64, nameLength, extraLength };
}

const text = (value: string) => new TextEncoder().encode(value.repeat(400));

describe("a ZIP64 data descriptor", () => {
  it.each([0, 6])(
    "is announced by the local header, and read back by a header walker (level %i)",
    async level => {
      const entries: [string, Uint8Array][] = [
        ["a.txt", text("first entry ")],
        ["b.txt", text("second entry ")]
      ];
      const bytes = await archive(entries, level);
      const header = firstHeader(bytes);
      expect(header.zip64).toBe(true);
      expect(header.compressedSize).toBe(0xffffffff);
      expect(await walk(bytes)).toEqual(entries);
    }
  );

  it("is found by its sizes when the local header does not announce it", async () => {
    // What a writer produces for an entry that outgrew 32 bits after its header went out: no ZIP64 record in the
    // header, a 24-byte descriptor after the data. Made here by taking the record out of a header that had one.
    const entries: [string, Uint8Array][] = [
      ["a.txt", text("first entry ")],
      ["b.txt", text("second entry ")]
    ];
    const bytes = await archive(entries, 6);
    expect(await walk(withoutZip64Records(bytes, entries.length))).toEqual(entries);
  });

  // 0x02014b50 is the central directory's signature: as the low half of a 24-byte descriptor's uncompressed size it
  // stands where a 16-byte descriptor's next record would.
  const SIGNATURE_SIZED = new Uint8Array(0x02014b50);

  it("is not taken for a 16-byte one when its uncompressed size reads as a signature", async () => {
    const entries: [string, Uint8Array][] = [
      ["big.bin", SIGNATURE_SIZED],
      ["after.txt", text("after ")]
    ];
    const bytes = await archive(entries, 6, 1 << 20);
    const read = await walk(bytes);
    expect(read.map(([name, data]) => [name, data.length])).toEqual([
      ["big.bin", SIGNATURE_SIZED.length],
      ["after.txt", entries[1]![1].length]
    ]);
    expect(read[1]![1]).toEqual(entries[1]![1]);
  }, 60_000);

  it("is not taken for a 16-byte one there when the local header does not announce it either", async () => {
    const entries: [string, Uint8Array][] = [
      ["big.bin", SIGNATURE_SIZED],
      ["after.txt", text("after ")]
    ];
    const read = await walk(
      withoutZip64Records(await archive(entries, 6, 1 << 20), entries.length)
    );
    expect(read.map(([name, data]) => [name, data.length])).toEqual([
      ["big.bin", SIGNATURE_SIZED.length],
      ["after.txt", entries[1]![1].length]
    ]);
  }, 60_000);

  it("still reads a 16-byte descriptor after a header that announced a ZIP64 one", async () => {
    // A writer that announces ZIP64 and then writes the classic descriptor. APPNOTE says the sizes are then eight bytes;
    // the descriptor's own sizes and the signature after it say otherwise, and they are what is read.
    const entries: [string, Uint8Array][] = [
      ["a.txt", text("first entry ")],
      ["b.txt", text("second entry ")]
    ];
    const plain = await archive(entries, 6, 1000, false);
    expect(await walk(withZip64Records(plain, entries.length))).toEqual(entries);
  });
});

/**
 * `bytes` with the ZIP64 record taken out of each of its `count` local headers and their sizes zeroed — what a writer
 * produces for an entry that outgrew 32 bits after its header went out. Only the local headers change; the central
 * directory is left as it was written. An entry ends at the next local header, the last at the central directory.
 */
function withoutZip64Records(bytes: Uint8Array, count: number): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const out: Uint8Array[] = [];
  let at = 0;
  for (let entry = 0; entry < count; entry++) {
    const nameLength = view.getUint16(at + 26, true);
    const extraLength = view.getUint16(at + 28, true);
    const header = bytes.slice(at, at + 30 + nameLength);
    const headerView = new DataView(header.buffer);
    headerView.setUint16(28, 0, true);
    headerView.setUint32(18, 0, true);
    headerView.setUint32(22, 0, true);
    out.push(header);
    at += 30 + nameLength + extraLength;
    const next = findSignature(bytes, at, entry === count - 1 ? CENTRAL_HEADER : LOCAL_HEADER);
    out.push(bytes.slice(at, next));
    at = next;
  }
  out.push(bytes.slice(at));
  return Uint8Array.from(Buffer.concat(out));
}

function findSignature(bytes: Uint8Array, from: number, signature: number): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let at = from; at + 4 <= bytes.length; at++) {
    if (view.getUint32(at, true) === signature) {
      return at;
    }
  }
  return bytes.length;
}

/**
 * `bytes` with a ZIP64 record, both sizes zero, added to each of its `count` local headers and their sizes set to
 * 0xFFFFFFFF — a header announcing a ZIP64 descriptor — and the descriptors left as they are.
 */
function withZip64Records(bytes: Uint8Array, count: number): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const out: Uint8Array[] = [];
  let at = 0;
  const record = Uint8Array.of(0x01, 0x00, 0x10, 0x00, ...new Uint8Array(16));
  for (let entry = 0; entry < count; entry++) {
    const nameLength = view.getUint16(at + 26, true);
    const extraLength = view.getUint16(at + 28, true);
    const header = bytes.slice(at, at + 30 + nameLength + extraLength);
    const headerView = new DataView(header.buffer);
    headerView.setUint16(28, extraLength + record.length, true);
    headerView.setUint32(18, 0xffffffff, true);
    headerView.setUint32(22, 0xffffffff, true);
    out.push(header, record);
    at += 30 + nameLength + extraLength;
    const next = findSignature(bytes, at, entry === count - 1 ? CENTRAL_HEADER : LOCAL_HEADER);
    out.push(bytes.slice(at, next));
    at = next;
  }
  out.push(bytes.slice(at));
  return Uint8Array.from(Buffer.concat(out));
}
