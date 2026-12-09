import { BiffCursor } from "@excel/xls/biff/reader";
import { buildStyleTable, readXfExtension, type XlsXf } from "@excel/xls/read/styles";
import { describe, expect, it } from "vitest";

function xf(overrides: Partial<XlsXf> = {}): XlsXf {
  return {
    font: 0,
    format: 0,
    isStyle: false,
    parent: 0,
    locked: true,
    hidden: false,
    alignment: undefined,
    border: {
      left: 0,
      right: 0,
      top: 1,
      bottom: 0,
      diagonal: 0,
      leftColor: 8,
      rightColor: 8,
      topColor: 8,
      bottomColor: 8,
      diagonalColor: 8,
      diagonalDown: false,
      diagonalUp: false
    },
    pattern: 1,
    foreground: 10,
    background: 65,
    ...overrides
  };
}

/** An `ExtProp` holding a `FullColorExt`. */
function colorProp(type: number, xclrType: number, value: number[], tint = 0): number[] {
  const tintBytes = [tint & 0xff, (tint >> 8) & 0xff];
  return [type, 0, 20, 0, xclrType, 0, ...tintBytes, ...value, 0, 0, 0, 0, 0, 0, 0, 0];
}

describe("XFExt", () => {
  it("applies exact RGB and theme colours over the palette's", () => {
    const payload = Uint8Array.of(
      ...new Array(12).fill(0),
      0,
      0,
      16,
      0, // ixfe 16
      0,
      0,
      4,
      0, // cexts
      ...colorProp(0x04, 2, [0x12, 0xab, 0x34, 0xff]),
      ...colorProp(0x0d, 3, [4, 0, 0, 0], 0x3fff),
      ...colorProp(0x07, 2, [0x01, 0x02, 0x03, 0]),
      0x0e,
      0,
      5,
      0,
      2
    );
    const { xf: index, extensions } = readXfExtension(BiffCursor.of(payload, "test"));
    expect(index).toBe(16);
    const table = buildStyleTable({
      fonts: [{ font: { name: "Arial", size: 10 }, color: 0x7fff }],
      formats: new Map(),
      xfs: Array.from({ length: 17 }, () => xf({ hasExtension: true })),
      styles: [],
      palette: undefined,
      xfExtensions: new Map([[16, extensions]])
    });
    expect(table.fills[16]).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF12AB34" }
    });
    expect(table.fills[15]).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFF0000" }
    });
    expect(table.fonts[16]).toEqual({
      name: "Arial",
      size: 10,
      // As stored: 16383 / 32767, the value Excel writes for "Lighter 50%" in an XLSX.
      color: { theme: 4, tint: 16383 / 32767 },
      scheme: "minor"
    });
    expect(table.borders[16]).toEqual({ top: { style: "thin", color: { argb: "FF010203" } } });
  });

  // Excel for Mac 16.115.3: an XF without `fHasXFExt` shows its `XFExt` font colour, and its palette fill and border.
  it("applies only the font's to an XF that does not say it has an XFExt", () => {
    const payload = Uint8Array.of(
      ...new Array(14).fill(0),
      1,
      0, // ixfe 1
      0,
      0,
      3,
      0, // cexts
      ...colorProp(0x04, 2, [0x12, 0xab, 0x34, 0xff]),
      ...colorProp(0x0d, 3, [4, 0, 0, 0]),
      ...colorProp(0x07, 2, [0x01, 0x02, 0x03, 0])
    );
    const { extensions } = readXfExtension(BiffCursor.of(payload, "test"));
    const table = buildStyleTable({
      fonts: [{ font: { name: "Arial", size: 10 }, color: 0x7fff }],
      formats: new Map(),
      xfs: [xf(), xf()],
      styles: [],
      palette: undefined,
      xfExtensions: new Map([[1, extensions]])
    });
    expect(table.fonts[1]?.color).toEqual({ theme: 4 });
    expect(table.fills[1]).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFF0000" }
    });
    expect(table.borders[1]?.top?.color).toEqual({ argb: "FF000000" });
  });

  it("reports a gradient so a strict read can refuse it", () => {
    const payload = Uint8Array.of(
      ...new Array(12).fill(0),
      0,
      0,
      15,
      0,
      0,
      0,
      1,
      0,
      0x06,
      0,
      8,
      0,
      1,
      2,
      3,
      4
    );
    expect(readXfExtension(BiffCursor.of(payload, "test")).extensions).toEqual([
      { kind: "gradient" }
    ]);
  });
});
