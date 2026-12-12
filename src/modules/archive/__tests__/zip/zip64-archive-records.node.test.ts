/**
 * Two ZIP64 records of an archive's own: the end of central directory that `zip64: true` writes before the classic
 * one, and each entry's ZIP64 extended information, which states that archive's sizes and offsets.
 *
 * - The streaming reader read every entry of a `zip64: true` archive and then failed at its end: looking for the
 *   classic end record past the ZIP64 one, it refused because the input had finished — with the record already read
 *   in.
 * - `ZipEditor` copied each kept entry's extra field verbatim, ZIP64 record and all, and the writer added its own: the
 *   edited archive's central directory held two, the first naming where the entry was in the old archive.
 */
import { Readable } from "node:stream";

import { Archive } from "@archive";
import type { ZipEntry } from "@archive/unzip/stream";
import { createParse } from "@archive/unzip/stream";
import { describe, expect, it } from "vitest";

const CENTRAL_HEADER = 0x02014b50;

async function walk(bytes: Uint8Array): Promise<[string, string][]> {
  const parse = createParse({ forceStream: true });
  Readable.from([bytes]).pipe(parse);
  const out: [string, string][] = [];
  for await (const entry of parse) {
    out.push([
      (entry as ZipEntry).path,
      new TextDecoder().decode(await (entry as ZipEntry).buffer())
    ]);
  }
  return out;
}

/** How many ZIP64 records (0x0001) each central directory header's extra field holds, in order. */
function zip64RecordsPerEntry(bytes: Uint8Array): number[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const counts: number[] = [];
  for (let at = 0; at + 46 <= bytes.length; at++) {
    if (view.getUint32(at, true) !== CENTRAL_HEADER) {
      continue;
    }
    const nameLength = view.getUint16(at + 28, true);
    const extraLength = view.getUint16(at + 30, true);
    let count = 0;
    for (let field = at + 46 + nameLength; field + 4 <= at + 46 + nameLength + extraLength;) {
      count += view.getUint16(field, true) === 0x0001 ? 1 : 0;
      field += 4 + view.getUint16(field + 2, true);
    }
    counts.push(count);
    at += 45 + nameLength + extraLength;
  }
  return counts;
}

const ENTRIES: [string, string][] = [
  ["a.txt", "aaaa".repeat(100)],
  ["b.txt", "bbbb".repeat(100)]
];

describe("an archive's ZIP64 records", () => {
  it("are read past by the streaming reader to the end of the archive", async () => {
    const bytes = await Archive.packZip(ENTRIES, { zip64: true });
    expect(await walk(bytes)).toEqual(ENTRIES);
  });

  it("are written once per entry, as the edited archive's own, by ZipEditor", async () => {
    const source = await Archive.packZip(ENTRIES, { zip64: true });
    const editor = await Archive.ZipEditor.open(source, { zip64: true });
    editor.set("c.txt", "cccc");
    const edited = await editor.toBuffer();
    expect(zip64RecordsPerEntry(edited)).toEqual([1, 1, 1]);
    expect(await walk(edited)).toEqual([...ENTRIES, ["c.txt", "cccc"]]);
    const files = await Archive.unpackZip(edited);
    expect(new TextDecoder().decode(files.get("b.txt")!.data)).toBe(ENTRIES[1]![1]);
  });
});
