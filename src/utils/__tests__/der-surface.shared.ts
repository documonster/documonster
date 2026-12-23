/**
 * `Der` from `documonster/utils`: exact DER for each type, a decoder that owns what it returns,
 * and wrong arguments refused as `UtilsArgumentError` naming the call and the field.
 */
import { Bytes, Der, UtilsArgumentError } from "@utils/index";
import type { UtilsDerNode } from "@utils/index";
import { describe, expect, it } from "vitest";

const hex = (bytes: Uint8Array) => Bytes.toHex(bytes);

function refusal(run: () => unknown): UtilsArgumentError {
  try {
    run();
  } catch (error) {
    expect(error).toBeInstanceOf(UtilsArgumentError);
    return error as UtilsArgumentError;
  }
  throw new Error("expected a refusal");
}

export function defineDerSuite(): void {
  describe("Der", () => {
    it("writes each type in its DER form", () => {
      expect(hex(Der.null())).toBe("0500");
      expect(hex(Der.boolean(true))).toBe("0101ff");
      expect(hex(Der.boolean(false))).toBe("010100");
      expect(hex(Der.octetString(Bytes.fromHex("0102")))).toBe("04020102");
      expect(hex(Der.utf8String("é"))).toBe("0c02c3a9");
      expect(hex(Der.printableString("AU"))).toBe("13024155");
      expect(hex(Der.bitString(Bytes.fromHex("80"), { unusedBits: 7 }))).toBe("03020780");
      expect(hex(Der.bitString(new Uint8Array()))).toBe("030100");
      expect(hex(Der.encode(0x80, Bytes.fromHex("ab")))).toBe("8001ab");
      expect(hex(Der.explicit(3, Der.null()))).toBe("a3020500");
      expect(hex(Der.explicit(30, Der.null()))).toBe("be020500");
      expect(hex(Der.implicit(30, Der.null()))).toBe("9e00");
      expect(hex(Der.implicit(0, Der.octetString(Bytes.fromHex("ab"))))).toBe("8001ab");
      expect(hex(Der.implicit(1, Der.sequence([Der.null()])))).toBe("a1020500");
    });

    it("writes INTEGERs in the fewest two's-complement octets", () => {
      const cases: [bigint | number, string][] = [
        [0, "020100"],
        [127, "02017f"],
        [128, "02020080"],
        [256, "02020100"],
        [-1, "0201ff"],
        [-128, "020180"],
        [-129, "0202ff7f"],
        [2n ** 64n, "0209010000000000000000"]
      ];
      for (const [value, expected] of cases) {
        expect([value, hex(Der.integer(value))]).toEqual([value, expected]);
        expect(Der.getInteger(Der.parse(Der.integer(value)))).toBe(BigInt(value));
      }
    });

    it("writes OBJECT IDENTIFIERs, including arcs past one octet and past 2^31", () => {
      expect(hex(Der.oid("1.2.840.113549.1.1.11"))).toBe("06092a864886f70d01010b");
      // X.690 §8.19.5's example: the first subidentifier 2 * 40 + 999 takes two octets.
      expect(hex(Der.oid("2.999.3"))).toBe("0603883703");
      for (const text of ["2.999.3", "1.3.6.1.4.1.4294967296", "0.0"]) {
        expect(Der.getOid(Der.parse(Der.oid(text)))).toBe(text);
      }
    });

    it("sorts a SET OF and writes a SEQUENCE in order", () => {
      const a = Der.integer(1);
      const b = Der.oid("2.5.4.3");
      expect(hex(Der.setOf([b, a]))).toBe(hex(Der.setOf([a, b])));
      expect(hex(Der.setOf([b, a]))).toBe(`3108${hex(a)}${hex(b)}`);
      expect(hex(Der.sequence([b, a]))).toBe(`3008${hex(b)}${hex(a)}`);
    });

    it("writes times as UTCTime through 2049 and GeneralizedTime after, and reads them back", () => {
      const cases: [string, string][] = [
        ["2049-12-31T23:59:59.999Z", "170d3439313233313233353935395a"],
        ["2050-01-01T00:00:00Z", "180f32303530303130313030303030305a"]
      ];
      for (const [iso, expected] of cases) {
        expect(hex(Der.time(new Date(iso)))).toBe(expected);
      }
      expect(Der.getTime(Der.parse(Der.time(new Date("0099-03-04T05:06:07Z")))).toISOString()).toBe(
        "0099-03-04T05:06:07.000Z"
      );
      expect(Der.getTime(Der.parse(Der.time(new Date("1999-01-01T00:00:00Z")))).toISOString()).toBe(
        "1999-01-01T00:00:00.000Z"
      );
    });

    it("parses an ArrayBuffer or any view as well as a Uint8Array", () => {
      const bytes = Der.integer(300);
      expect(Der.getInteger(Der.parse(bytes.buffer.slice(0) as ArrayBuffer))).toBe(300n);
      expect(Der.getInteger(Der.parse(new DataView(bytes.buffer)))).toBe(300n);
    });

    it("parses a tree of its own, which later edits to the input do not reach", () => {
      const input = Der.sequence([Der.integer(5), Der.sequence([Der.boolean(true)])]);
      const tree: UtilsDerNode = Der.parse(input);
      input.fill(0);
      expect(tree.tag).toBe(0x30);
      expect(tree.children.map(child => child.tag)).toEqual([0x02, 0x30]);
      expect(Der.getInteger(tree.children[0])).toBe(5n);
      expect([...tree.children[1].children[0].bytes]).toEqual([0xff]);
    });

    it("refuses arguments it cannot use, naming the call and the field", () => {
      const cases: [() => unknown, string, string][] = [
        [
          () => Der.parse([0x05, 0x00] as never),
          "data",
          "Der.parse: data must be an ArrayBuffer or ArrayBufferView"
        ],
        [() => Der.parse(Bytes.fromHex("3080")), "data", "Der.parse: data is not DER — "],
        [() => Der.parse(Bytes.fromHex("3005")), "data", "Der.parse: data is not DER — "],
        [() => Der.encode(0x1f, new Uint8Array()), "tag", "Der.encode: tag must be "],
        [() => Der.encode(256, new Uint8Array()), "tag", "Der.encode: tag must be "],
        [
          () => Der.sequence([Der.null(), "x" as never]),
          "elements[1]",
          "Der.sequence: elements[1] must be "
        ],
        [() => Der.setOf(undefined as never), "elements", "Der.setOf: elements must be "],
        [() => Der.explicit(31, Der.null()), "tagNumber", "Der.explicit: tagNumber must be "],
        [
          () => Der.implicit(0, Bytes.fromHex("30")),
          "element",
          "Der.implicit: element is not DER — "
        ],
        [
          () => Der.implicit(0, Bytes.fromHex("05000101ff")),
          "element",
          "Der.implicit: element is not DER — ASN.1: 3 bytes after the element"
        ],
        [() => Der.parse(new Uint8Array()), "data", "Der.parse: data is not DER — "],
        [() => Der.parse(Bytes.fromHex("048101ff")), "data", "Der.parse: data is not DER — "],
        [() => Der.encode(0x00, new Uint8Array()), "tag", "Der.encode: tag must be "],
        [() => Der.oid("1.40"), "text", "Der.oid: text must be "],
        [() => Der.oid("3.1"), "text", "Der.oid: text must be "],
        [() => Der.oid("1"), "text", "Der.oid: text must be "],
        [() => Der.oid("1..2"), "text", "Der.oid: text must be "],
        [() => Der.oid("1.02"), "text", "Der.oid: text must be "],
        [() => Der.integer(1.5), "value", "Der.integer: value must be "],
        [() => Der.integer(2 ** 53), "value", "Der.integer: value must be "],
        [() => Der.boolean(1 as never), "value", "Der.boolean: value must be "],
        [
          () => Der.bitString(Bytes.fromHex("81"), { unusedBits: 1 }),
          "options.unusedBits",
          "Der.bitString: options.unusedBits must be "
        ],
        [
          () => Der.bitString(new Uint8Array(), { unusedBits: 1 }),
          "options.unusedBits",
          "Der.bitString: options.unusedBits must be "
        ],
        [
          () => Der.bitString(new Uint8Array(), { unusedBits: 8 }),
          "options.unusedBits",
          "Der.bitString: options.unusedBits must be "
        ],
        [() => Der.printableString("é"), "text", "Der.printableString: text must be "],
        [() => Der.time(new Date(Number.NaN)), "time", "Der.time: time must be "],
        [
          () => Der.getOid(Der.parse(Der.null())),
          "node",
          "Der.getOid: node must be an OBJECT IDENTIFIER node, got a node of tag 0x05"
        ],
        [
          () => Der.getInteger({ tag: 2, bytes: new Uint8Array(), children: [] }),
          "node",
          "Der.getInteger: node must be "
        ],
        [
          () => Der.getTime(Der.parse(Der.encode(0x17, Bytes.fromText("nope")))),
          "node",
          "Der.getTime: node must be "
        ],
        [
          () => Der.getOid(Der.parse(Bytes.fromHex("06022a86"))),
          "node",
          "Der.getOid: node must be an OBJECT IDENTIFIER node, got content octets that are not one"
        ],
        [
          () => Der.getTime(Der.parse(Der.encode(0x17, Bytes.fromText("251301000000Z")))),
          "node",
          "Der.getTime: node must be "
        ],
        [() => Der.getTime({} as never), "node", "Der.getTime: node must be "]
      ];
      for (const [run, field, message] of cases) {
        const error = refusal(run);
        expect({
          field: error.field,
          start: error.message.startsWith(message),
          message: error.message
        }).toMatchObject({
          field,
          start: true
        });
      }
    });
  });
}
