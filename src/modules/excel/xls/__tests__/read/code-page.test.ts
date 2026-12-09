import { codePageText, encodingsOf } from "@excel/xls/biff/code-page";
import { describe, expect, it } from "vitest";

/**
 * Each code page read as Windows reads it. The expected text is Python's codec for the page (Microsoft's tables for the
 * Windows and DOS pages); every page was also compared with it over every code when its decoder was written. The bytes
 * include the codes a platform decoder reads otherwise and this module corrects: Windows-932's control and private-use
 * bytes, Windows-949's Unified Hangul Code and KS X 1001:1998 signs, Windows-950's ETEN extensions.
 */
describe("code pages", () => {
  it.each([
    [437, [0x80, 0x9b, 0xe1, 0xe9, 0xfe], "\u00c7\u00a2\u00df\u0398\u25a0"],
    [720, [0x92, 0xe5], "\u0652\u0641"],
    [737, [0x80, 0x98, 0xe0], "\u0391\u03b1\u03c9"],
    [775, [0x80, 0xd0], "\u0106\u0105"],
    [850, [0x80, 0x9e, 0xd5], "\u00c7\u00d7\u0131"],
    [852, [0x80, 0xa5], "\u00c7\u0105"],
    [855, [0x80, 0xff], "\u0452\u00a0"],
    [857, [0x80, 0xd6, 0xa6], "\u00c7\u00cd\u011e"],
    [858, [0xd5], "\u20ac"],
    [860, [0x80, 0x8c], "\u00c7\u00d4"],
    [861, [0x8c, 0x95], "\u00f0\u00fe"],
    [862, [0x80, 0x9a], "\u05d0\u05ea"],
    [863, [0x80, 0x8d], "\u00c7\u2017"],
    [864, [0x25, 0x80, 0xfd], "\u066a\u00b0\ufef1"],
    [865, [0x9b, 0xaf], "\u00f8\u00a4"],
    [869, [0x86, 0xb5], "\u0386\u039a"],
    [10006, [0x80, 0xa1], "\u00c4\u0393"],
    [10029, [0x80, 0xff], "\u00c4\u02c7"],
    [10079, [0xa0, 0xdc], "\u00dd\u00d0"],
    [10081, [0xda, 0xdb], "\u011e\u011f"],
    [
      932,
      [0x1a, 0x1c, 0x7f, 0x80, 0xa0, 0xfd, 0x82, 0xa0, 0x93, 0xfa],
      "\u001a\u001c\u007f\u0080\uf8f0\uf8f1\u3042\u65e5"
    ],
    [
      949,
      [0x81, 0x41, 0xa2, 0xe6, 0xa2, 0xe7, 0xb0, 0xa1, 0xc6, 0x52],
      "\uac02\u20ac\u00ae\uac00\ud7a3"
    ],
    [950, [0xc6, 0xa1, 0xc7, 0xf3, 0xa4, 0x40, 0xa3, 0xe1], "\u30fe\u2474\u4e00\u20ac"],
    [1361, [0x88, 0x61, 0x84, 0x41, 0xd9, 0x31, 0xe0, 0x31], "\uac00\u3000\u3000\u4f3d"],
    [936, [0xc4, 0xe3, 0xa1, 0xa1], "\u4f60\u3000"],
    [1252, [0x80, 0x9f], "\u20ac\u0178"],
    [10000, [0xa5, 0xdb], "\u2022\u20ac"]
  ] as const)("reads code page %i as Windows does", (codePage, bytes, text) => {
    const page = codePageText(codePage);
    expect(page.exact).toBe(true);
    expect(page.decode(Uint8Array.from(bytes))).toBe(text);
  });

  it("reads a page it does not know as Windows-1252, and says so", () => {
    const page = codePageText(12345);
    expect(page.exact).toBe(false);
    expect(page.decode(Uint8Array.of(0x80, 0xe9))).toBe("\u20ac\u00e9");
  });

  it("spells text in every page that can, for a digest of text whose page the file does not state", () => {
    const spellings = encodingsOf("caf\u00e9");
    // Windows-1252 and Mac Roman, among others.
    expect(spellings).toContainEqual([0x63, 0x61, 0x66, 0xe9]);
    expect(spellings).toContainEqual([0x63, 0x61, 0x66, 0x8e]);
    // A DOS page, which has its own table.
    expect(spellings).toContainEqual([0x63, 0x61, 0x66, 0x82]);
  });
});
