import { readDocumentProperties } from "@excel/xls/read/summary";
import { describe, expect, it } from "vitest";

/** A property-set stream with one set: the code page, then `properties` as `[id, type, bytes]`. */
function propertySet(codePage: number, properties: [number, number, number[]][]): Uint8Array {
  const entries: [number, number[]][] = [
    [1, [2, 0, 0, 0, codePage & 0xff, codePage >> 8, 0, 0]],
    ...properties.map(([id, type, bytes]): [number, number[]] => [id, [type, 0, 0, 0, ...bytes]])
  ];
  const headerSize = 8 + entries.length * 8;
  const body: number[] = [];
  const index: number[] = [];
  for (const [id, bytes] of entries) {
    index.push(...u32(id), ...u32(headerSize + body.length));
    body.push(...bytes);
    while (body.length % 4 !== 0) {
      body.push(0);
    }
  }
  const set = [...u32(headerSize + body.length), ...u32(entries.length), ...index, ...body];
  return Uint8Array.of(
    0xfe,
    0xff,
    0,
    0,
    0,
    0,
    0,
    0,
    ...new Array(16).fill(0),
    ...u32(1),
    ...new Array(16).fill(0),
    ...u32(48),
    ...set
  );
}

function u32(value: number): number[] {
  return [value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff, (value >>> 24) & 0xff];
}

describe("document properties", () => {
  it("reads ANSI strings in the set's code page, and FILETIME dates", () => {
    const title = [...new TextEncoder().encode("Caf"), 0xe9, 0];
    // 2020-01-02T03:04:05Z as 100 ns ticks since 1601.
    const ticks = BigInt(Date.UTC(2020, 0, 2, 3, 4, 5) + 11_644_473_600_000) * 10_000n;
    const time = [...u32(Number(ticks & 0xffffffffn)), ...u32(Number(ticks >> 32n))];
    const summary = propertySet(1252, [
      [2, 0x1e, [...u32(title.length), ...title]],
      [12, 0x40, time]
    ]);
    expect(readDocumentProperties(summary, undefined)).toEqual({
      title: "Café",
      created: new Date(Date.UTC(2020, 0, 2, 3, 4, 5))
    });
  });

  it("reads the document summary's company and ignores a stream that is not a property set", () => {
    const company = [...new TextEncoder().encode("ACME"), 0];
    const documentSummary = propertySet(65001, [[15, 0x1e, [...u32(company.length), ...company]]]);
    expect(readDocumentProperties(Uint8Array.of(1, 2, 3), documentSummary)).toEqual({
      company: "ACME"
    });
  });
});
