import { decodeOoxmlEscape, encodeOoxmlEscape, encodeOoxmlAttr } from "@utils/utils";
import { describe, it, expect } from "vitest";

describe("decodeOoxmlEscape", () => {
  it("decodes uppercase hex digits", () => {
    expect(decodeOoxmlEscape("_x000D_")).toBe("\r");
    expect(decodeOoxmlEscape("_x000A_")).toBe("\n");
    expect(decodeOoxmlEscape("_x0041_")).toBe("A");
  });

  it("decodes lowercase hex digits", () => {
    expect(decodeOoxmlEscape("_x000d_")).toBe("\r");
    expect(decodeOoxmlEscape("_x000a_")).toBe("\n");
    expect(decodeOoxmlEscape("_x0041_")).toBe("A");
  });

  it("decodes mixed-case hex digits", () => {
    expect(decodeOoxmlEscape("_x00aB_")).toBe("\u00AB");
    expect(decodeOoxmlEscape("_x00Ab_")).toBe("\u00AB");
  });

  it("decodes escape sequences within surrounding text", () => {
    expect(decodeOoxmlEscape("Col3_x000a_new line")).toBe("Col3\nnew line");
    expect(decodeOoxmlEscape("Hello_x000D_World")).toBe("Hello\rWorld");
  });

  it("decodes multiple escape sequences", () => {
    expect(decodeOoxmlEscape("A_x000a_B_x000d_C")).toBe("A\nB\rC");
  });

  it("handles _x005F_ escaped underscore correctly", () => {
    // _x005F_ decodes to _ and prevents the following x000D_ from forming a pattern
    expect(decodeOoxmlEscape("_x005F_x000D_")).toBe("_x000D_");
    expect(decodeOoxmlEscape("_x005f_x000d_")).toBe("_x000d_");
  });

  it("passes through text without escape sequences unchanged", () => {
    expect(decodeOoxmlEscape("Hello World")).toBe("Hello World");
    expect(decodeOoxmlEscape("")).toBe("");
    expect(decodeOoxmlEscape("_test_")).toBe("_test_");
    expect(decodeOoxmlEscape("_xZZZZ_")).toBe("_xZZZZ_");
  });

  it("decodes the escape of a character XML cannot hold", () => {
    expect(decodeOoxmlEscape("a_x001A_b")).toBe("a\u001Ab");
    expect(decodeOoxmlEscape("_xD83D__xDE00_")).toBe("\u{1F600}");
  });
});

describe("encodeOoxmlEscape", () => {
  it("escapes literal _xHHHH_ patterns", () => {
    expect(encodeOoxmlEscape("_x000D_")).toBe("_x005F_x000D_");
    expect(encodeOoxmlEscape("_x000a_")).toBe("_x005F_x000a_");
  });

  it("passes through normal text unchanged", () => {
    expect(encodeOoxmlEscape("Hello World")).toBe("Hello World");
    expect(encodeOoxmlEscape("")).toBe("");
    expect(encodeOoxmlEscape("_test_")).toBe("_test_");
  });

  it("does not escape non-hex patterns", () => {
    expect(encodeOoxmlEscape("_xZZZZ_")).toBe("_xZZZZ_");
  });

  it("writes a character XML cannot hold as its escape, as Excel does, instead of dropping it", () => {
    expect(encodeOoxmlEscape("a\u001Ab")).toBe("a_x001A_b");
    expect(encodeOoxmlEscape("\u0000\u0008\u000B\u001F\u007F")).toBe(
      "_x0000__x0008__x000B__x001F__x007F_"
    );
    expect(encodeOoxmlEscape("\uFFFE\uFFFF")).toBe("_xFFFE__xFFFF_");
  });

  it("keeps tab, LF, CR and surrogate pairs as they are, and escapes a lone surrogate half", () => {
    expect(encodeOoxmlEscape("a\tb\nc\rd")).toBe("a\tb\nc\rd");
    expect(encodeOoxmlEscape("\u{1F600}")).toBe("\u{1F600}");
    expect(encodeOoxmlEscape("a\uD83Db")).toBe("a_xD83D_b");
    expect(encodeOoxmlEscape("a\uDE00b")).toBe("a_xDE00_b");
  });

  it("escapes the underscore of a literal _xHHHH that an escaped character would complete", () => {
    // `_x0041` followed by U+0001 would be written `_x0041_x0001_`, which reads back as `A` + `x0001_`.
    expect(encodeOoxmlEscape("_x0041\u0001")).toBe("_x005F_x0041_x0001_");
  });

  it("roundtrips correctly with decodeOoxmlEscape", () => {
    const testCases = [
      "_x000D_",
      "_x000a_",
      "Col3_x000A_new line",
      "Hello World",
      "",
      "a\u001Ab",
      "_x0041\u0001",
      "__x0041_",
      "\u0000_x005F_\uD800\uDC00\uDC00",
      "\uFFFF_xFFFF_"
    ];
    for (const input of testCases) {
      expect(decodeOoxmlEscape(encodeOoxmlEscape(input))).toBe(input);
    }
  });
});

describe("encodeOoxmlAttr", () => {
  it("encodes newline as _x000A_", () => {
    expect(encodeOoxmlAttr("Col3\nnew line")).toBe("Col3_x000A_new line");
  });

  it("encodes carriage return as _x000D_", () => {
    expect(encodeOoxmlAttr("Hello\rWorld")).toBe("Hello_x000D_World");
  });

  it("encodes tab as _x0009_", () => {
    expect(encodeOoxmlAttr("A\tB")).toBe("A_x0009_B");
  });

  it("encodes multiple control characters", () => {
    expect(encodeOoxmlAttr("A\nB\rC\tD")).toBe("A_x000A_B_x000D_C_x0009_D");
  });

  it("escapes literal _xHHHH_ patterns AND encodes control chars", () => {
    // A string with both a literal _x000D_ pattern and a real \n
    expect(encodeOoxmlAttr("_x000D_\n")).toBe("_x005F_x000D__x000A_");
  });

  it("passes through normal text unchanged", () => {
    expect(encodeOoxmlAttr("Hello World")).toBe("Hello World");
    expect(encodeOoxmlAttr("")).toBe("");
  });

  it("roundtrips correctly with decodeOoxmlEscape", () => {
    const testCases = [
      "Col3\nnew line",
      "Hello\rWorld",
      "A\tB",
      "_x000D_",
      "_x000a_\ntest",
      "Hello World",
      "",
      "a\u001Ab",
      "_x0041\n",
      "\u0000\uD800"
    ];
    for (const input of testCases) {
      expect(decodeOoxmlEscape(encodeOoxmlAttr(input))).toBe(input);
    }
  });
});
