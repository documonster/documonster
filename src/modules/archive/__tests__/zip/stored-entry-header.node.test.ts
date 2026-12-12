/**
 * A STORED entry carries nothing that says where its bytes end, so a reader walking the local headers — SheetJS, Java's
 * `ZipInputStream` — takes its length from the header. The streaming writer wrote every entry with zeros there and a
 * data descriptor after the data, so an incompressible picture an XLSX save STORED was unreadable to both (issue #299).
 * A STORED entry now states its CRC and sizes in its header whenever its bytes are all in hand before the header. One
 * whose sizes are not is still STORED with a descriptor by default — the cheap choice for an archive of media — and
 * DEFLATEd, which marks its own end, where the writer asks for `storedDataDescriptor: false`, as the OOXML writers do.
 */
import { Readable } from "node:stream";

import { crc32 } from "@archive/compression/crc32";
import type { ZipEntry } from "@archive/unzip/stream";
import { createParse } from "@archive/unzip/stream";
import { StreamingZip, ZipDeflateFile } from "@archive/zip/stream";
import { describe, expect, it } from "vitest";

const DATA_DESCRIPTOR = 0x08;
const LOCAL_HEADER = 0x04034b50;
const CENTRAL_HEADER = 0x02014b50;

function noise(length: number): Uint8Array {
  const out = new Uint8Array(length);
  let seed = 12345;
  for (let i = 0; i < length; i++) {
    seed = (seed * 1103515245 + 12345) >>> 0;
    out[i] = seed >>> 24;
  }
  return out;
}

/** An archive of one entry, `write` pushing its bytes into it. */
async function archive(
  level: number,
  write: (file: ZipDeflateFile) => Promise<void> | void,
  storedDataDescriptor?: boolean,
  zip64?: boolean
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
  const file = new ZipDeflateFile("image1.png", {
    level,
    modTime: new Date(0),
    ...(storedDataDescriptor === undefined ? {} : { storedDataDescriptor }),
    ...(zip64 === undefined ? {} : { zip64 })
  });
  zip.add(file);
  await write(file);
  await file.complete();
  zip.end();
  await finished;
  return Uint8Array.from(Buffer.concat(chunks));
}

function localHeader(bytes: Uint8Array) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  expect(view.getUint32(0, true)).toBe(LOCAL_HEADER);
  const nameLength = view.getUint16(26, true);
  const extraLength = view.getUint16(28, true);
  return {
    flags: view.getUint16(6, true),
    method: view.getUint16(8, true),
    crc32: view.getUint32(14, true),
    compressedSize: view.getUint32(18, true),
    uncompressedSize: view.getUint32(22, true),
    dataStart: 30 + nameLength + extraLength,
    view
  };
}

/** Every entry as a reader that walks the local headers sees it. */
async function walk(bytes: Uint8Array): Promise<Uint8Array[]> {
  const parse = createParse({ forceStream: true });
  Readable.from([bytes]).pipe(parse);
  const out: Uint8Array[] = [];
  for await (const entry of parse) {
    out.push(Uint8Array.from(await (entry as ZipEntry).buffer()));
  }
  return out;
}

describe("a STORED entry's local header", () => {
  it("states the CRC and sizes of an incompressible entry given whole, with no data descriptor", async () => {
    const data = noise(49_000);
    const bytes = await archive(6, file => file.push(data, true));
    const header = localHeader(bytes);
    expect(header.method).toBe(0);
    expect(header.flags & DATA_DESCRIPTOR).toBe(0);
    expect(header.crc32).toBe(crc32(data));
    expect(header.compressedSize).toBe(data.length);
    expect(header.uncompressedSize).toBe(data.length);
    // The central directory follows the data directly: there is no descriptor between them.
    expect(header.view.getUint32(header.dataStart + data.length, true)).toBe(CENTRAL_HEADER);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("states them for an entry whose last piece arrives before the sample is full", async () => {
    // 5 KB held while sampling, then the rest with the end: every byte is in hand when the method is chosen.
    const data = noise(49_000);
    const bytes = await archive(6, file => {
      file.push(data.subarray(0, 5_000));
      return file.push(data.subarray(5_000), true);
    });
    const header = localHeader(bytes);
    expect(header.method).toBe(0);
    expect(header.flags & DATA_DESCRIPTOR).toBe(0);
    expect(header.uncompressedSize).toBe(data.length);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("states them at level 0 for an entry given whole", async () => {
    const data = new TextEncoder().encode("mimetype-like text that compresses well ".repeat(100));
    const bytes = await archive(0, file => file.push(data, true));
    const header = localHeader(bytes);
    expect(header.method).toBe(0);
    expect(header.flags & DATA_DESCRIPTOR).toBe(0);
    expect(header.crc32).toBe(crc32(data));
    expect(await walk(bytes)).toEqual([data]);
  });

  it("DEFLATEs an incompressible entry whose sizes are not known before its header, when asked to", async () => {
    // Past the 16 KB sample before the last byte arrives: the header has to go out first.
    const data = noise(100_000);
    const bytes = await archive(
      6,
      async file => {
        await file.push(data.subarray(0, 40_000));
        await file.push(data.subarray(40_000), true);
      },
      false
    );
    const header = localHeader(bytes);
    expect(header.method).toBe(8);
    expect(header.flags & DATA_DESCRIPTOR).toBe(DATA_DESCRIPTOR);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("STOREs it with a data descriptor by default, without compressing what does not compress", async () => {
    const data = noise(100_000);
    const bytes = await archive(6, async file => {
      await file.push(data.subarray(0, 40_000));
      await file.push(data.subarray(40_000), true);
    });
    const header = localHeader(bytes);
    expect(header.method).toBe(0);
    expect(header.flags & DATA_DESCRIPTOR).toBe(DATA_DESCRIPTOR);
    // The central directory has the sizes, which is where every reader but a local-header walker takes them from.
    expect(header.compressedSize).toBe(0);
  });

  it("states an empty entry's zero sizes in its header", async () => {
    const bytes = await archive(6, file => file.push(new Uint8Array(0), true));
    const header = localHeader(bytes);
    expect(header.flags & DATA_DESCRIPTOR).toBe(0);
    expect(header.uncompressedSize).toBe(0);
    expect(await walk(bytes)).toEqual([new Uint8Array(0)]);
  });

  it("DEFLATEs at level 0 — stored blocks — an entry whose sizes are not known before its header, when asked to", async () => {
    const data = noise(100_000);
    const bytes = await archive(
      0,
      async file => {
        await file.push(data.subarray(0, 40_000));
        await file.push(data.subarray(40_000), true);
      },
      false
    );
    const header = localHeader(bytes);
    expect(header.method).toBe(8);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("STOREs at level 0 with the sizes in the header when every byte arrives before the header, when asked to", async () => {
    const data = noise(10_000);
    const bytes = await archive(
      0,
      file => {
        file.push(data.subarray(0, 4_000));
        return file.push(data.subarray(4_000), true);
      },
      false
    );
    const header = localHeader(bytes);
    expect(header.method).toBe(0);
    expect(header.flags & DATA_DESCRIPTOR).toBe(0);
    expect(header.uncompressedSize).toBe(data.length);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("DEFLATEs an entry that must be ZIP64 rather than STORE it with a descriptor, when asked to", async () => {
    // A ZIP64 entry states its sizes in the descriptor, so the header cannot.
    const data = noise(49_000);
    const bytes = await archive(6, file => file.push(data, true), false, true);
    const header = localHeader(bytes);
    expect(header.method).toBe(8);
    expect(header.flags & DATA_DESCRIPTOR).toBe(DATA_DESCRIPTOR);
    expect(await walk(bytes)).toEqual([data]);
  });

  it("DEFLATEs an empty ZIP64 entry rather than STORE it with a descriptor, when asked to", async () => {
    // Empty, so STORED would do — but a ZIP64 entry's sizes are in its descriptor, which STORED may not have here.
    for (const level of [0, 6]) {
      const bytes = await archive(level, file => file.push(new Uint8Array(0), true), false, true);
      const header = localHeader(bytes);
      expect(header.method, `level ${level}`).toBe(8);
      expect(await walk(bytes)).toEqual([new Uint8Array(0)]);
    }
  });
});
