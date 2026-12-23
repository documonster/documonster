/**
 * The DER encoder's `SET OF` order (X.690 §11.6) — what makes the signed attributes and the
 * certificates of a CMS SignedData come out the way a verifier re-encodes them.
 */
import {
  MAX_DEPTH,
  asn1Encode,
  asn1IntegerValue,
  asn1Oid,
  asn1Parse,
  asn1ParseExact,
  asn1Reencode,
  asn1SetOf,
  asn1Time,
  compareDer,
  decodeOid,
  decodeTime,
  derSetOfContent
} from "@utils/der";
import { DerParseError } from "@utils/errors";
import { describe, expect, it } from "vitest";

const bytes = (...values: number[]) => new Uint8Array(values);

describe("DER SET OF order", () => {
  it("compares encodings as octet strings, the shorter padded with trailing zeros", () => {
    expect(compareDer(bytes(1, 2), bytes(1, 3))).toBeLessThan(0);
    expect(compareDer(bytes(2), bytes(1, 0xff))).toBeGreaterThan(0);
    expect(compareDer(bytes(1), bytes(1, 1))).toBeLessThan(0);
    expect(compareDer(bytes(1, 1), bytes(1))).toBeGreaterThan(0);
    // Only zero octets past the prefix: equal under the padding rule.
    expect(compareDer(bytes(1), bytes(1, 0, 0))).toBe(0);
    expect(compareDer(bytes(), bytes())).toBe(0);
  });

  it("sorts a SET OF whatever order its elements are given in", () => {
    const long = asn1IntegerValue(256n); // 02 02 01 00
    const short = asn1IntegerValue(5n); // 02 01 05 — sorts first by its length octet
    const oid = asn1Oid("1.2.840.113549.1.7.1"); // tag 06 sorts after every INTEGER
    const expected = [...short, ...long, ...oid];
    expect([...derSetOfContent([oid, long, short])]).toEqual(expected);
    expect([...derSetOfContent([short, oid, long])]).toEqual(expected);
    expect(asn1SetOf(oid, long, short)).toEqual(asn1Encode(0x31, new Uint8Array(expected)));
  });

  it("does not reorder its argument", () => {
    const elements = [bytes(2, 1, 9), bytes(2, 1, 1)];
    derSetOfContent(elements);
    expect(elements[0]).toEqual(bytes(2, 1, 9));
  });

  it("encodes long lengths and multi-byte OID arcs", () => {
    const value = new Uint8Array(70_000);
    const encoded = asn1Encode(0x04, value);
    expect([...encoded.subarray(0, 5)]).toEqual([0x04, 0x83, 0x01, 0x11, 0x70]);
    expect(asn1Parse(encoded).bytes).toHaveLength(70_000);
    expect(decodeOid(asn1Parse(asn1Oid("2.16.840.1.101.3.4.2.1")).bytes)).toBe(
      "2.16.840.1.101.3.4.2.1"
    );
  });

  it("refuses bytes that are not DER as DerParseError", () => {
    expect(() => asn1Parse(bytes(0x30, 0x80, 1))).toThrow(DerParseError);
    expect(() => asn1Parse(bytes(0x30, 0x05, 1))).toThrow(DerParseError);
  });

  it("refuses a length not in its fewest octets, so a node re-encodes to what was read", () => {
    expect(() => asn1Parse(bytes(0x04, 0x81, 0x05, 1, 2, 3, 4, 5))).toThrow(/not DER/);
    expect(() => asn1Parse(bytes(0x04, 0x82, 0x00, 0x80, ...new Uint8Array(128)))).toThrow(
      /not DER/
    );
    // Nested too: a SEQUENCE holding a padded length is not DER either.
    expect(() => asn1Parse(bytes(0x30, 0x04, 0x04, 0x81, 0x01, 0xaa))).toThrow(/not DER/);
    const minimal = bytes(0x04, 0x81, 0x80, ...new Uint8Array(128));
    expect(asn1Reencode(asn1Parse(minimal))).toEqual(minimal);
  });

  it("refuses the high-tag-number form rather than reading its next octet as a length", () => {
    expect(() => asn1Parse(bytes(0x9f, 0x81, 0x00, 0x01, 0xff))).toThrow(/high-tag-number/);
  });

  it("refuses bytes after the element only where one element is expected", () => {
    const padded = bytes(0x05, 0x00, 0x00, 0x00);
    expect(asn1Parse(padded).tag).toBe(0x05);
    expect(() => asn1ParseExact(padded)).toThrow(/2 bytes after the element/);
    expect(asn1ParseExact(bytes(0x05, 0x00)).tag).toBe(0x05);
  });

  it("reads no OBJECT IDENTIFIER from octets that are not one", () => {
    expect(decodeOid(bytes())).toBeUndefined();
    expect(decodeOid(bytes(0x2a, 0x86))).toBeUndefined(); // ends inside a subidentifier
    expect(decodeOid(bytes(0x2a, 0x80, 0x01))).toBeUndefined(); // padded with 0x80
    // 2^63: past Number's exact range.
    expect(decodeOid(bytes(0x2a, 0x81, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x00))).toBe(
      undefined
    );
    expect(decodeOid(bytes(0x2a, 0x86, 0x48))).toBe("1.2.840");
  });

  it("reads no time from a field out of its range, rather than rolling it over", () => {
    const time = (tag: number, text: string) =>
      decodeTime({ tag, bytes: new TextEncoder().encode(text) });
    expect(time(0x17, "251301000000Z")).toBeUndefined(); // month 13
    expect(time(0x17, "250101250000Z")).toBeUndefined(); // hour 25
    expect(time(0x18, "20250230000000Z")).toBeUndefined(); // 30 February
    expect(time(0x18, "20240229235959Z")?.toISOString()).toBe("2024-02-29T23:59:59.000Z");
    // RFC 5280 §4.1.2.5.1: 49 is 2049, 50 is 1950.
    expect(time(0x17, "491231235959Z")?.toISOString()).toBe("2049-12-31T23:59:59.000Z");
    expect(time(0x17, "500101000000Z")?.toISOString()).toBe("1950-01-01T00:00:00.000Z");
  });

  it("writes UTCTime from 1950 through 2049 and GeneralizedTime either side", () => {
    expect(asn1Time(new Date("1949-12-31T23:59:59Z"))[0]).toBe(0x18);
    expect(asn1Time(new Date("1950-01-01T00:00:00Z"))[0]).toBe(0x17);
    expect(asn1Time(new Date("2049-12-31T23:59:59Z"))[0]).toBe(0x17);
    expect(asn1Time(new Date("2050-01-01T00:00:00Z"))[0]).toBe(0x18);
  });

  it("refuses nesting past MAX_DEPTH as DerParseError, not a stack overflow", () => {
    // 0x30 0x00 innermost, each wrapper a SEQUENCE with a short or long length.
    const nest = (levels: number): Uint8Array => {
      let element = bytes(0x30, 0x00);
      for (let i = 0; i < levels; i++) {
        element = asn1Encode(0x30, element);
      }
      return element;
    };
    expect(asn1Parse(nest(MAX_DEPTH)).tag).toBe(0x30);
    expect(() => asn1Parse(nest(MAX_DEPTH + 1))).toThrow(/nested deeper than 256/);
    // 200,000 levels in 1.2 MB, each a SEQUENCE with a four-octet length holding the rest: well
    // formed all the way down, so only the depth limit stops the recursion.
    const levels = 200_000;
    const deep = new Uint8Array(levels * 6 + 2);
    for (let i = 0; i < levels; i++) {
      const length = deep.length - 6 * (i + 1);
      deep.set(
        [0x30, 0x84, length >>> 24, (length >>> 16) & 0xff, (length >>> 8) & 0xff, length & 0xff],
        6 * i
      );
    }
    deep.set([0x30, 0x00], levels * 6);
    expect(() => asn1Parse(deep)).toThrow(DerParseError);
  });
});
