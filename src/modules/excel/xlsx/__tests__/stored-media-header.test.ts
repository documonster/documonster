/**
 * A picture that does not compress is written STORED, and a STORED entry has to state its CRC and sizes in its local
 * header: SheetJS and Java's `ZipInputStream` find where its bytes end from there. The XLSX writer wrote it with zeros
 * and a data descriptor, as it writes every part (issue #299).
 */
import { Archive } from "@archive";
import { Image, Workbook } from "@excel";
import type { XlsxWritable } from "@excel/core/xlsx-io-types";
import { createZipWriterAdapter } from "@excel/xlsx/zip-writer";
import { concatUint8Arrays } from "@utils/binary";
import { describe, expect, it } from "vitest";

/** A 128×128 PNG of noise: 64 KB of pixels that, like most pictures, do not compress further. */
function noisyPng(): Uint8Array {
  const rgba = new Uint8Array(128 * 128 * 4);
  crypto.getRandomValues(rgba);
  return Archive.encodePng(rgba, 128, 128);
}

describe("an incompressible picture in an XLSX", () => {
  it("is STORED with its CRC and sizes in its local header", async () => {
    const png = noisyPng();
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Sheet1");
    Image.place(sheet, Image.add(workbook, { extension: "png", buffer: png }), "B2:C4");
    const bytes = await Workbook.toBuffer(workbook);

    // The picture's local header comes 30 bytes before the first copy of its name.
    const at = new TextDecoder("latin1").decode(bytes).indexOf("xl/media/image1.png") - 30;
    const view = new DataView(bytes.buffer, bytes.byteOffset + at);
    expect(view.getUint32(0, true)).toBe(0x04034b50);
    expect(view.getUint16(8, true)).toBe(0); // STORED
    expect(view.getUint16(6, true) & 0x08).toBe(0); // no data descriptor
    expect(view.getUint32(18, true)).toBe(png.length);
    expect(view.getUint32(22, true)).toBe(png.length);

    const files = await Archive.unpackZip(bytes);
    expect(files.get("xl/media/image1.png")!.data).toEqual(png);
  });
});

describe("an incompressible part streamed into an OOXML package", () => {
  it("is DEFLATEd rather than STORED with its sizes after it", async () => {
    // Its header goes out before its last byte arrives, so a STORED entry would carry its sizes in a data descriptor —
    // which a general-purpose archive may, and an OOXML package must not (`storedDataDescriptor: false`).
    const chunks: Uint8Array[] = [];
    const sink: XlsxWritable = {
      write(data) {
        chunks.push(typeof data === "string" ? new TextEncoder().encode(data) : data);
        return true;
      },
      end() {},
      on() {
        return this;
      },
      once() {
        return this;
      },
      off() {
        return this;
      }
    };
    const zip = createZipWriterAdapter({});
    zip.pipe(sink);
    const noise = new Uint8Array(100_000);
    // `getRandomValues` fills at most 64 KB a call.
    for (let at = 0; at < noise.length; at += 50_000) {
      crypto.getRandomValues(noise.subarray(at, at + 50_000));
    }
    const entry = zip.createEntry("xl/media/image1.png");
    for (let at = 0; at < noise.length; at += 20_000) {
      entry.write(noise.subarray(at, at + 20_000));
    }
    entry.end();
    await zip.waitForDrain();
    await new Promise<void>(resolve => {
      zip.on("finish", () => resolve());
      zip.finalize();
    });
    const bytes = concatUint8Arrays(chunks);
    const view = new DataView(bytes.buffer, bytes.byteOffset);
    expect(view.getUint32(0, true)).toBe(0x04034b50);
    expect(view.getUint16(8, true)).toBe(8); // DEFLATE
    const files = await Archive.unpackZip(bytes);
    expect(files.get("xl/media/image1.png")!.data).toEqual(noise);
  });
});
