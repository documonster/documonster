import { zlibSync } from "@archive/compression/compress";
import { BiffCursor } from "@excel/xls/biff/reader";
import type { XlsFormulaContext } from "@excel/xls/formula/ptg-decode";
import { XlsConditionalFormatReader } from "@excel/xls/read/conditional-formatting";
import { readBlipStore, readDrawingPictures } from "@excel/xls/read/drawing";
import { describe, expect, it } from "vitest";

const hex = (text: string): Uint8Array =>
  Uint8Array.from(text.match(/../g)!.map(byte => parseInt(byte, 16)));
const cursor = (text: string): BiffCursor => new BiffCursor([hex(text)], "test");

const context: XlsFormulaContext = {
  sheetNames: ["Data"],
  externSheets: [],
  supBooks: [],
  names: []
};

// Records as Excel 16 wrote them for `excel-features.xls`.
const CONDFMT = "02000200040009000000000001000400090000000000";
const CF_CELL_IS =
  "010503000000ffff3aa40280000004000900000000000d0016001b2449a6fc4347f6a371b85f3ddac93900008200d0b600000000905f01008400905f01008b0002000000bf00080008005801ffffffff00000000bc02ffffff0000000a00000000000000feffffff01000000010000000000000001000000000000000000000001000004c0061e0700";
const CONDFMT12_SCALE = "79080100040009000100010001000500040009000100010001000400090001000100";
const CF12_SCALE =
  "7a08000000000000000000000300000000000000000000000000010300020010000000000000000000000000000000005a00000202030200000000000000000000030000000000000000f03f000000000000000002000000f8696bff0000000000000000000000000000f03f0200000063be7bff0000000000000000";
const CONDFMT12_BAR = "79080100040009000200020001000700040009000200020001000400090002000200";
const CF12_BAR =
  "7a08000000000000000000000400000000000000000000000000010400030010000000000000000000000000000000002a000000006402000000638ec6ff0000000000000000020000030000";

describe("conditional formatting records", () => {
  it("reads a CondFmt block and its CF rule, with the differential format", () => {
    const reader = new XlsConditionalFormatReader(context, undefined);
    reader.condFmt(cursor(CONDFMT), false);
    reader.cf(cursor(CF_CELL_IS), "test");
    const [block] = reader.finish();
    expect(block.ref).toBe("A5:A10");
    expect(block.rules).toEqual([
      {
        type: "cellIs",
        operator: "greaterThan",
        formulae: ["7"],
        priority: 1,
        style: {
          font: { bold: true, color: { argb: "FFFF0000" } },
          fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFFF00" } }
        }
      }
    ]);
  });

  it("reads a colour scale and a data bar from CF12", () => {
    const reader = new XlsConditionalFormatReader(context, undefined);
    reader.condFmt(cursor(CONDFMT12_SCALE), true);
    reader.cf12(cursor(CF12_SCALE), "test");
    reader.condFmt(cursor(CONDFMT12_BAR), true);
    reader.cf12(cursor(CF12_BAR), "test");
    const [scale, bar] = reader.finish();
    expect(scale.ref).toBe("B5:B10");
    expect(scale.rules).toEqual([
      {
        type: "colorScale",
        priority: 3,
        cfvo: [{ type: "min" }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
      }
    ]);
    expect(bar.ref).toBe("C5:C10");
    expect(bar.rules).toEqual([
      {
        type: "dataBar",
        priority: 4,
        cfvo: [{ type: "min" }, { type: "max" }],
        minLength: 0,
        maxLength: 100,
        color: { argb: "FF638EC6" }
      }
    ]);
  });

  it("numbers a rule with no CF12 or CFEx priority after the others", () => {
    const reader = new XlsConditionalFormatReader(context, undefined);
    reader.condFmt(cursor(CONDFMT12_SCALE), true);
    reader.cf12(cursor(CF12_SCALE), "test");
    reader.condFmt(cursor(CONDFMT), false);
    reader.cf(cursor(CF_CELL_IS), "test");
    const blocks = reader.finish();
    expect(blocks.map(block => block.rules[0].priority)).toEqual([3, 4]);
  });
});

/** An OfficeArt record: header then body. */
function art(verInst: number, type: number, body: number[]): number[] {
  const length = body.length;
  return [
    verInst & 0xff,
    verInst >> 8,
    type & 0xff,
    type >> 8,
    length & 0xff,
    (length >> 8) & 0xff,
    0,
    0,
    ...body
  ];
}
const u16 = (value: number): number[] => [value & 0xff, value >> 8];
const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16(value >>> 16)];

describe("pictures", () => {
  const png = [0x89, 0x50, 0x4e, 0x47, 1, 2, 3];
  it("reads the BLIP store and a picture shape's anchor", () => {
    const blip = art(0x6e00, 0xf01e, [...new Array(17).fill(0), ...png]);
    const fbse = art(0x0062, 0xf007, [6, 6, ...new Array(34).fill(0), ...blip]);
    const group = Uint8Array.from(art(0x000f, 0xf000, art(0x001f, 0xf001, fbse)));
    expect(readBlipStore(group)).toEqual([{ extension: "png", data: Uint8Array.from(png) }]);

    const opt = art(0x0013, 0xf00b, [...u16(0x4104), 1, 0, 0, 0]);
    const anchor = art(0x0000, 0xf010, [
      ...u16(0x02),
      ...u16(3),
      ...u16(512),
      ...u16(1),
      ...u16(0),
      ...u16(5),
      ...u16(0),
      ...u16(4),
      ...u16(128)
    ]);
    const shape = art(0x000f, 0xf004, [
      ...art(0x4b2, 0xf00a, new Array(8).fill(0)),
      ...opt,
      ...anchor
    ]);
    const drawing = Uint8Array.from(art(0x000f, 0xf002, art(0x000f, 0xf003, shape)));
    expect(readDrawingPictures(drawing)).toEqual([
      {
        blip: 1,
        anchor: { col1: 3, dx1: 512, row1: 1, dy1: 0, col2: 5, dx2: 0, row2: 4, dy2: 128 },
        editAs: "oneCell"
      }
    ]);
  });

  it("reads a metafile BLIP, DEFLATE-compressed or not", () => {
    const emf = [0x01, 0x00, 0x00, 0x00, 0x58, 0x00, 0x00, 0x00, 7, 7, 7, 7];
    // UID, then `OfficeArtMetafileHeader`: the size, the bounds and the point size, the saved size, the compression.
    const header = (saved: number, compression: number): number[] => [
      ...new Array(16).fill(0),
      ...u32(emf.length),
      ...new Array(24).fill(0),
      ...u32(saved),
      compression,
      0xfe
    ];
    const deflated = Array.from(zlibSync(Uint8Array.from(emf)));
    const store = (blip: number[]): Uint8Array =>
      Uint8Array.from(
        art(
          0x000f,
          0xf000,
          art(0x001f, 0xf001, art(0x0022, 0xf007, [2, 2, ...new Array(34).fill(0), ...blip]))
        )
      );
    expect(
      readBlipStore(store(art(0x3d40, 0xf01a, [...header(deflated.length, 0), ...deflated])))
    ).toEqual([{ extension: "emf", data: Uint8Array.from(emf) }]);
    expect(
      readBlipStore(store(art(0x2160, 0xf01b, [...header(emf.length, 0xfe), ...emf])))
    ).toEqual([{ extension: "wmf", data: Uint8Array.from(emf) }]);
  });

  it("reads a linked picture, which names its file instead of a BLIP", () => {
    const url = "http://example.com/a.jpg";
    const name = [...url].flatMap(character => u16(character.charCodeAt(0))).concat([0, 0]);
    // `pibName` (complex, 0x4105 | 0x8000) and `pibFlags` 13: a file, not saved, linked.
    const opt = art(0x0023, 0xf00b, [
      ...u16(0xc105),
      ...u32(name.length),
      ...u16(0x0106),
      ...u32(13),
      ...name
    ]);
    const anchor = art(0x0000, 0xf010, [...u16(0), ...[2, 0, 0, 0, 4, 0, 9, 0].flatMap(u16)]);
    const shape = art(0x000f, 0xf004, [
      ...art(0x4b2, 0xf00a, new Array(8).fill(0)),
      ...opt,
      ...anchor
    ]);
    const drawing = Uint8Array.from(art(0x000f, 0xf002, art(0x000f, 0xf003, shape)));
    expect(readDrawingPictures(drawing)).toEqual([
      {
        blip: 0,
        link: url,
        anchor: { col1: 2, dx1: 0, row1: 0, dy1: 0, col2: 4, dx2: 0, row2: 9, dy2: 0 }
      }
    ]);
  });
});
