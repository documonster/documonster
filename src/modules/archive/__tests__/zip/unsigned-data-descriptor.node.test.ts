/**
 * A data descriptor need not carry the `0x08074b50` signature: "ZIP files may be encountered with or without this
 * signature marking data descriptors and should account for either case when reading" (APPNOTE 4.3.9.3). The streaming
 * reader looked for the signature to find where an entry's data ended, so an archive whose descriptors had none could
 * not be read at all; and with the sizes in the local header it read the descriptor from four bytes too early.
 */
import { Readable } from "node:stream";

import type { ZipEntry } from "@archive/unzip/stream";
import { createParse } from "@archive/unzip/stream";
import { StreamingZip, ZipDeflateFile } from "@archive/zip/stream";
import { describe, expect, it } from "vitest";

const LOCAL_HEADER = 0x04034b50;
const CENTRAL_HEADER = 0x02014b50;
const DESCRIPTOR = 0x08074b50;

async function archive(entries: readonly [string, Uint8Array][], level: number, zip64 = false) {
  const chunks: Uint8Array[] = [];
  let done!: () => void;
  const finished = new Promise<void>(resolve => (done = resolve));
  const zip = new StreamingZip((err, data, final) => {
    if (err) {
      throw err;
    }
    chunks.push(data);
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
    for (let at = 0; at < data.length; at += 1000) {
      await file.push(data.subarray(at, at + 1000), at + 1000 >= data.length);
    }
    if (data.length === 0) {
      await file.push(data, true);
    }
    await file.complete();
  }
  zip.end();
  await finished;
  return Uint8Array.from(Buffer.concat(chunks));
}

/**
 * `bytes` with the signature taken out of each of its `count` entries' descriptors. An entry's data and descriptor
 * end at the next local header, the last at the central directory, whose offsets are left as they were: only the
 * local records are walked.
 */
function unsigned(bytes: Uint8Array, count: number, sizesInHeader = false): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const out: Uint8Array[] = [];
  let at = 0;
  for (let entry = 0; entry < count; entry++) {
    const headerLength = 30 + view.getUint16(at + 26, true) + view.getUint16(at + 28, true);
    const next = findSignature(
      bytes,
      at + headerLength,
      entry === count - 1 ? CENTRAL_HEADER : LOCAL_HEADER
    );
    // An entry whose sizes were known before its header has no descriptor to take the signature from.
    if ((view.getUint16(at + 6, true) & 0x08) === 0) {
      out.push(bytes.subarray(at, next));
      at = next;
      continue;
    }
    const descriptorStart = lastSignature(bytes, at + headerLength, next, DESCRIPTOR);
    const header = bytes.slice(at, at + headerLength);
    if (sizesInHeader) {
      // The descriptor's CRC and sizes in the header too, the flag still saying a descriptor follows.
      header.set(bytes.subarray(descriptorStart + 4, descriptorStart + 16), 14);
    }
    out.push(header, bytes.subarray(at + headerLength, descriptorStart));
    out.push(bytes.subarray(descriptorStart + 4, next));
    at = next;
  }
  out.push(bytes.subarray(at));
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

function lastSignature(bytes: Uint8Array, from: number, before: number, signature: number): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let at = before - 4; at >= from; at--) {
    if (view.getUint32(at, true) === signature) {
      return at;
    }
  }
  throw new Error(`no descriptor between ${from} and ${before}`);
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

const text = (value: string) => new TextEncoder().encode(value.repeat(400));
const ENTRIES: [string, Uint8Array][] = [
  ["a.txt", text("first entry ")],
  ["empty.txt", new Uint8Array(0)],
  ["b.txt", text("second entry ")]
];

describe("a data descriptor without its signature", () => {
  it.each([
    ["DEFLATE", 6, false],
    ["STORED", 0, false],
    ["DEFLATE, ZIP64", 6, true],
    ["STORED, ZIP64", 0, true]
  ] as const)("is found after %s data", async (_label, level, zip64) => {
    const bytes = unsigned(await archive(ENTRIES, level, zip64), ENTRIES.length);
    expect(await walk(bytes)).toEqual(ENTRIES);
  });

  it("is read from where it starts when the local header states the sizes too", async () => {
    const bytes = unsigned(await archive(ENTRIES, 6), ENTRIES.length, true);
    expect(await walk(bytes)).toEqual(ENTRIES);
  });
});
