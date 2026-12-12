/**
 * The browser's Blob fast path writes each entry's CRC and sizes in its local header, as every other in-memory builder
 * does, rather than zeros and a data descriptor: a STORED entry laid out that way is one SheetJS and Java's
 * `ZipInputStream` cannot read (issue #299).
 */
import { crc32 } from "@archive/compression/crc32";
import { createZip } from "@archive/create-archive";
import { unpackZip } from "@archive/zip-one-shot";
import { describe, expect, it } from "vitest";

describe("the Blob fast path", () => {
  it.each([0, 6])("states the sizes in each local header (level %i)", async level => {
    const data = new Uint8Array(40_000);
    crypto.getRandomValues(data);
    const archive = createZip({ level, smartStore: false, modTime: new Date(0) });
    archive.add("image1.png", new Blob([data]));
    const bytes = await archive.toBuffer();

    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    expect(view.getUint32(0, true)).toBe(0x04034b50);
    expect(view.getUint16(6, true) & 0x08).toBe(0);
    expect(view.getUint32(14, true)).toBe(crc32(data));
    expect(view.getUint32(22, true)).toBe(data.length);
    const compressed = view.getUint32(18, true);
    if (level === 0) {
      expect(compressed).toBe(data.length);
    }
    // The central directory follows the data directly: there is no descriptor between them.
    const dataStart = 30 + view.getUint16(26, true) + view.getUint16(28, true);
    expect(view.getUint32(dataStart + compressed, true)).toBe(0x02014b50);

    const files = await unpackZip(bytes);
    expect(files.get("image1.png")!.data).toEqual(data);
  });
});
