import { XlsParseError } from "@excel/errors";
import {
  BiffCursor,
  iterateBiffRecords,
  readRichExtendedString,
  readSharedStringTable
} from "@excel/xls/biff/reader";
import {
  decodeCellFormula,
  decodeFormula,
  transcodeBiff8Rgce,
  type XlsFormulaContext
} from "@excel/xls/formula/ptg-decode";
import { describe, expect, it } from "vitest";

function record(id: number, payload: number[]): number[] {
  return [id & 0xff, id >> 8, payload.length & 0xff, payload.length >> 8, ...payload];
}

const ascii = (text: string): number[] => [...text].map(ch => ch.charCodeAt(0));
const wide = (text: string): number[] =>
  [...text].flatMap(ch => [ch.charCodeAt(0) & 0xff, ch.charCodeAt(0) >> 8]);

describe("BIFF8 records", () => {
  it("gathers Continue records into the record before them", () => {
    const stream = Uint8Array.from([
      ...record(0x00fc, [1, 2]),
      ...record(0x003c, [3]),
      ...record(0x003c, [4, 5]),
      ...record(0x000a, [])
    ]);
    const records = [...iterateBiffRecords(stream, "test")];
    expect(records.map(entry => entry.id)).toEqual([0x00fc, 0x000a]);
    expect(records[0].fragments.map(fragment => [...fragment])).toEqual([[1, 2], [3], [4, 5]]);
  });

  it("refuses a record longer than the stream", () => {
    const stream = Uint8Array.from([0xfc, 0x00, 0x10, 0x00, 1, 2]);
    expect(() => [...iterateBiffRecords(stream, "test")]).toThrow(XlsParseError);
  });

  it("reads numbers that straddle a Continue boundary", () => {
    const cursor = new BiffCursor([Uint8Array.of(0x34, 0x12, 0x78), Uint8Array.of(0x56)], "test");
    expect(cursor.u16()).toBe(0x1234);
    expect(cursor.u16()).toBe(0x5678);
  });
});

describe("strings split across Continue", () => {
  it("re-reads fHighByte at each Continue: compressed, then UTF-16", () => {
    // cch = 6, compressed, "abc" in the record; the Continue switches to UTF-16 for "中文é".
    const cursor = new BiffCursor(
      [Uint8Array.of(6, 0, 0x00, ...ascii("abc")), Uint8Array.of(0x01, ...wide("中文é"))],
      "test"
    );
    expect(readRichExtendedString(cursor)).toEqual({ text: "abc中文é" });
  });

  it("re-reads fHighByte at each Continue: UTF-16, then compressed", () => {
    const cursor = new BiffCursor(
      [Uint8Array.of(4, 0, 0x01, ...wide("中文")), Uint8Array.of(0x00, ...ascii("ab"))],
      "test"
    );
    expect(readRichExtendedString(cursor).text).toBe("中文ab");
  });

  it("reads a split that falls straight after the header", () => {
    const cursor = new BiffCursor(
      [Uint8Array.of(2, 0, 0x00), Uint8Array.of(0x00, ...ascii("hi"))],
      "test"
    );
    expect(readRichExtendedString(cursor).text).toBe("hi");
  });

  it("reads formatting runs and skips the phonetic block", () => {
    // fRichSt | fExtSt: cRun = 1, cbExtRst = 4, "ab", run (1, font 5), 4 bytes of phonetic data.
    const cursor = BiffCursor.of(
      Uint8Array.of(
        2,
        0,
        0x0c,
        1,
        0,
        4,
        0,
        0,
        0,
        ...ascii("ab"),
        1,
        0,
        5,
        0,
        9,
        9,
        9,
        9,
        2,
        0,
        0,
        ...ascii("cd")
      ),
      "test"
    );
    expect(readRichExtendedString(cursor)).toEqual({ text: "ab", runs: [[1, 5]] });
    expect(readRichExtendedString(cursor)).toEqual({ text: "cd" });
  });

  it("reads an SST whose strings cross several Continue records", () => {
    const long = "x".repeat(10);
    const sst = {
      id: 0x00fc,
      offset: 0,
      fragments: [
        Uint8Array.of(
          3,
          0,
          0,
          0,
          3,
          0,
          0,
          0,
          1,
          0,
          0,
          ...ascii("a"),
          long.length,
          0,
          0,
          ...ascii("xxxx")
        ),
        Uint8Array.of(0x00, ...ascii("xxx")),
        Uint8Array.of(0x01, ...wide("xxx"), 2, 0, 1, ...wide("中b"))
      ]
    };
    expect(readSharedStringTable(sst, "test").map(entry => entry.text)).toEqual(["a", long, "中b"]);
  });
});

describe("BIFF8 formula tokens", () => {
  const context: XlsFormulaContext = {
    sheetNames: ["Data", "My Sheet"],
    externSheets: [
      { supBook: 0, firstSheet: 1, lastSheet: 1 },
      { supBook: 0, firstSheet: 0, lastSheet: 1 },
      { supBook: 0, firstSheet: 0xffff, lastSheet: 0xffff }
    ],
    supBooks: [{ kind: "self", externNames: [] }],
    names: [
      { name: "Total" },
      { name: "Local", sheetIndex: 1 },
      { name: "_xlfn.IFERROR", empty: true },
      { name: "_xlfn.CONCAT", empty: true }
    ],
    sheetIndex: 0
  };
  const decode = (bytes: number[], extra: number[] = [], origin?: { row: number; col: number }) =>
    decodeFormula(
      Uint8Array.from(bytes),
      Uint8Array.from(extra),
      { ...context, ...(origin ? { origin } : {}) },
      "test"
    );

  it("decodes references with their absolute markers", () => {
    // PtgRef B3 relative, PtgRef $C$4, PtgAdd.
    expect(decode([0x24, 2, 0, 1, 0xc0, 0x24, 3, 0, 2, 0x00, 0x03])).toBe("B3+$C$4");
  });

  it("names a reference into another workbook as Excel shows it", () => {
    const external: XlsFormulaContext = {
      ...context,
      externSheets: [...context.externSheets, { supBook: 1, firstSheet: 1, lastSheet: 1 }],
      supBooks: [
        { kind: "self", externNames: [] },
        {
          kind: "external",
          ordinal: 1,
          path: "other.xls",
          sheetNames: ["Sheet1", "Rates 2024"],
          externNames: []
        }
      ]
    };
    // PtgRef3d through XTI 3, $B$2; then PtgArea3d A1:B2 relative.
    expect(
      decodeFormula(Uint8Array.of(0x3a, 3, 0, 1, 0, 1, 0x00), new Uint8Array(0), external, "t")
    ).toBe("'[1]Rates 2024'!$B$2");
    expect(
      decodeFormula(
        Uint8Array.of(0x3b, 3, 0, 0, 0, 1, 0, 0, 0xc0, 1, 0xc0),
        new Uint8Array(0),
        external,
        "t"
      )
    ).toBe("'[1]Rates 2024'!A1:B2");
  });

  it("decodes areas, whole columns and whole rows", () => {
    expect(decode([0x25, 0, 0, 9, 0, 0, 0xc0, 1, 0xc0])).toBe("A1:B10");
    // Relative columns, so no `$`.
    expect(decode([0x25, 0, 0, 0xff, 0xff, 0, 0x40, 0, 0x40])).toBe("A:A");
    expect(decode([0x25, 0, 0, 0, 0, 0, 0x00, 0xff, 0x00])).toBe("$1:$1");
  });

  it("decodes 3D references through ExternSheet", () => {
    expect(decode([0x3a, 0, 0, 0, 0, 0, 0xc0])).toBe("'My Sheet'!A1");
    expect(decode([0x3b, 1, 0, 0, 0, 1, 0, 0, 0xc0, 0, 0xc0])).toBe("'Data:My Sheet'!A1:A2");
  });

  it("decodes functions, strings, numbers and attributes", () => {
    // SUM via PtgAttrSum over A1:A2; IF(…) with attr-if / attr-skip; a string; a number.
    expect(decode([0x25, 0, 0, 1, 0, 0, 0xc0, 0, 0xc0, 0x19, 0x10, 0, 0])).toBe("SUM(A1:A2)");
    expect(
      decode([
        0x1d,
        1,
        0x19,
        0x02,
        4,
        0,
        0x17,
        1,
        0,
        ...ascii("y"),
        0x19,
        0x08,
        6,
        0,
        0x17,
        1,
        0,
        ...ascii("n"),
        0x19,
        0x08,
        3,
        0,
        0x42,
        3,
        1,
        0
      ])
    ).toBe('IF(TRUE,"y","n")');
    expect(decode([0x1f, ...new Uint8Array(Float64Array.of(2.5).buffer)])).toBe("2.5");
    expect(decode([0x1e, 7, 0, 0x14])).toBe("7%");
  });

  it("keeps whitespace and parentheses as stored", () => {
    // 1 + (2): PtgInt 1, AttrSpace(1), PtgInt 2, PtgParen, PtgAdd.
    expect(decode([0x1e, 1, 0, 0x1e, 2, 0, 0x15, 0x19, 0x40, 0, 1, 0x03])).toBe("1 +(2)");
  });

  it("decodes names, sheet-scoped names and array constants", () => {
    expect(decode([0x23, 1, 0, 0, 0])).toBe("Total");
    // Another sheet's local name is a `PtgNameX` through this workbook's `SupBook`, qualified by the name's scope.
    expect(decode([0x39, 0, 0, 2, 0, 0, 0])).toBe("'My Sheet'!Local");
    const extra = [
      1,
      1,
      0,
      0x01,
      ...new Uint8Array(Float64Array.of(1).buffer),
      0x02,
      1,
      0,
      0,
      ...ascii("a"),
      0x04,
      1,
      0,
      0,
      0,
      0,
      0,
      0,
      0,
      0x10,
      0x07,
      0,
      0,
      0,
      0,
      0,
      0,
      0
    ];
    expect(decode([0x60, 0, 0, 0, 0, 0, 0, 0], extra)).toBe('{1,"a";TRUE,#DIV/0!}');
  });

  it("resolves relative tokens against the anchor cell", () => {
    // PtgRefN with row offset -1 and column offset +1, measured from C5 → D4.
    expect(decode([0x2c, 0xff, 0xff, 0x01, 0xc0], [], { row: 4, col: 2 })).toBe("D4");
    expect(() => decode([0x2c, 0, 0, 0, 0xc0])).toThrow(XlsParseError);
  });

  it("reports a shared-formula follower as PtgExp", () => {
    expect(
      decodeCellFormula(Uint8Array.of(0x01, 4, 0, 1, 0), new Uint8Array(0), context, "test")
    ).toEqual({
      kind: "exp",
      row: 4,
      col: 1
    });
  });

  it("calls a function BIFF12 has an id for by its name, and keeps a future function's _xlfn.", () => {
    // BIFF8 calls both through a hidden name and `iftab` 0x00FF, the name counted among the arguments.
    expect(decode([0x23, 3, 0, 0, 0, 0x1e, 1, 0, 0x1e, 2, 0, 0x42, 3, 0xff, 0])).toBe(
      "IFERROR(1,2)"
    );
    expect(
      decode([
        0x23,
        4,
        0,
        0,
        0,
        0x17,
        1,
        0,
        ...ascii("a"),
        0x17,
        1,
        0,
        ...ascii("b"),
        0x42,
        3,
        0xff,
        0
      ])
    ).toBe('_xlfn.CONCAT("a","b")');
  });

  it("reads a reference to a deleted sheet as #REF! with its cell, as Excel shows it", () => {
    expect(decode([0x3a, 2, 0, 0, 0, 0, 0xc0])).toBe("#REF!A1");
  });

  it("re-measures a PtgMemFunc's cce for BIFF12's wider tokens", () => {
    const { rgce } = transcodeBiff8Rgce(
      Uint8Array.of(0x29, 5, 0, 0x24, 0, 0, 0, 0xc0),
      new Uint8Array(0),
      context,
      "test"
    );
    expect([...rgce]).toEqual([0x29, 7, 0, 0x24, 0, 0, 0, 0, 0, 0xc0]);
    expect(decode([0x29, 5, 0, 0x24, 0, 0, 0, 0xc0])).toBe("A1");
  });

  it("refuses an unknown token", () => {
    expect(() => decode([0xff])).toThrow(XlsParseError);
  });
});
