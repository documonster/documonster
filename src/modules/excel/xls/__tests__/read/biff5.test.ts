import { writeCfb } from "@archive/cfb/cfb";
import {
  ExcelDecryptionError,
  ExcelEncryptedError,
  ExcelUnsupportedFeatureError
} from "@excel/errors";
import { Cell, Workbook, Worksheet } from "@excel/index";
import { codePageText } from "@excel/xls/biff/code-page";
import { decodeFormula, type XlsFormulaContext } from "@excel/xls/formula/ptg-decode";
import { describe, expect, it } from "vitest";

/**
 * BIFF5 (Excel 5.0/95) records the Excel-saved fixtures (`biff5-fixtures.node.test.ts`) cannot exercise: other code
 * pages, a workbook without a palette, a password, a stream under BIFF8's name, and every formula token form.
 */

const u16 = (value: number): number[] => [value & 0xff, (value >> 8) & 0xff];
const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16(value >>> 16)];
const record = (id: number, payload: number[]): number[] => [
  ...u16(id),
  ...u16(payload.length),
  ...payload
];
const ascii = (text: string): number[] => [...text].map(ch => ch.charCodeAt(0));
/** A BIFF5 byte string with an 8-bit count. */
const short = (bytes: number[]): number[] => [bytes.length, ...bytes];

const bof = (type: number): number[] => record(0x0809, [...u16(0x0500), ...u16(type), 0, 0, 0, 0]);
const eof = record(0x000a, []);
const font = (name: string, color = 0x7fff): number[] =>
  record(0x0031, [
    ...u16(220),
    ...u16(0),
    ...u16(color),
    ...u16(400),
    ...u16(0),
    0,
    0,
    0,
    0,
    ...short(ascii(name))
  ]);

/** A BIFF5 `XF`: a cell format of `font`, a solid fill of `fill` when given, and a thin top border of `top`. */
function xf(
  options: {
    style?: boolean;
    font?: number;
    fill?: number;
    top?: number;
    orientation?: number;
  } = {}
) {
  const flags = options.style === true ? 0xfff5 : 0x0001;
  const fill =
    options.fill === undefined ? (0x41 << 7) | 0x40 : (1 << 16) | (0x41 << 7) | options.fill;
  const edges = options.top === undefined ? 0 : 1 | (options.top << 9);
  return record(0x00e0, [
    ...u16(options.font ?? 0),
    ...u16(0),
    ...u16(flags),
    0x20,
    options.orientation ?? 0,
    ...u32(fill >>> 0),
    ...u32(edges)
  ]);
}

/** A BIFF5 workbook: the globals, then each sheet's substream, in a compound file's `streamName` stream. */
function biff5Workbook(options: {
  globals?: number[][];
  /** Fonts after the default one, which is font 0. */
  fonts?: number[][];
  xfs?: number[][];
  sheets: { name: number[]; records: number[][] }[];
  streamName?: string;
}): Uint8Array {
  const xfs = options.xfs ?? [];
  const head = [
    ...bof(0x0005),
    ...(options.globals ?? []).flat(),
    ...font("Arial"),
    ...(options.fonts ?? []).flat(),
    // Fifteen style formats and the default cell format, at 15 as in every BIFF5 file Excel writes.
    ...Array.from({ length: 15 }, () => xf({ style: true })).flat(),
    ...xf(),
    ...xfs.flat()
  ];
  const sheetStreams = options.sheets.map(sheet => [
    ...bof(0x0010),
    ...sheet.records.flat(),
    ...eof
  ]);
  const boundSheets = (offsets: number[]) =>
    options.sheets.flatMap((sheet, index) =>
      record(0x0085, [...u32(offsets[index]!), 0, 0, ...short(sheet.name)])
    );
  const globalsLength = head.length + boundSheets(options.sheets.map(() => 0)).length + eof.length;
  const offsets: number[] = [];
  let at = globalsLength;
  for (const stream of sheetStreams) {
    offsets.push(at);
    at += stream.length;
  }
  const book = Uint8Array.from([...head, ...boundSheets(offsets), ...eof, ...sheetStreams.flat()]);
  return writeCfb([{ name: options.streamName ?? "Book", data: book }]);
}

const label = (row: number, col: number, bytes: number[], xfIndex = 15): number[] =>
  record(0x0204, [...u16(row), ...u16(col), ...u16(xfIndex), ...u16(bytes.length), ...bytes]);

describe("BIFF5 strings", () => {
  it("reads every string in the workbook's code page", async () => {
    // Windows-1251: the sheet name "Лист" and the cell text "Привет".
    const wb = await Workbook.read(
      biff5Workbook({
        globals: [record(0x0042, u16(1251))],
        sheets: [
          {
            name: [0xcb, 0xe8, 0xf1, 0xf2],
            records: [label(0, 0, [0xcf, 0xf0, 0xe8, 0xe2, 0xe5, 0xf2])]
          }
        ]
      })
    );
    const ws = Workbook.getWorksheet(wb, "Лист")!;
    expect(ws).toBeDefined();
    expect(Cell.getValue(ws, "A1")).toBe("Привет");
  });

  it("reads a double-byte code page, and a rich run's position as a byte offset", async () => {
    // Shift_JIS "日本語"; the run starts at byte 2, after "日".
    const text = [0x93, 0xfa, 0x96, 0x7b, 0x8c, 0xea];
    const wb = await Workbook.read(
      biff5Workbook({
        globals: [record(0x0042, u16(932))],
        sheets: [
          {
            name: ascii("S"),
            records: [
              label(0, 0, text),
              record(0x00d6, [
                ...u16(1),
                ...u16(0),
                ...u16(15),
                ...u16(text.length),
                ...text,
                1,
                2,
                5
              ])
            ]
          }
        ]
      })
    );
    const ws = Workbook.getWorksheet(wb, "S")!;
    expect(Cell.getValue(ws, "A1")).toBe("日本語");
    const rich = Cell.getValue(ws, "A2") as { richText: { text: string }[] };
    expect(rich.richText.map(run => run.text)).toEqual(["日", "本語"]);
  });

  it("reads Windows-1252 when the workbook names no code page", async () => {
    const wb = await Workbook.read(
      biff5Workbook({ sheets: [{ name: ascii("S"), records: [label(0, 0, [0x80, 0x20, 0xe9])] }] })
    );
    expect(Cell.getValue(Workbook.getWorksheet(wb, "S")!, "A1")).toBe("€ é");
  });

  it("reads a DOS code page, which has no WHATWG encoding", async () => {
    const { workbook, lost } = await Workbook.readWithDiagnostics(
      biff5Workbook({
        globals: [record(0x0042, u16(437))],
        sheets: [{ name: ascii("S"), records: [label(0, 0, [0x41, 0xe9, 0x9b])] }]
      })
    );
    expect(Cell.getValue(Workbook.getWorksheet(workbook, "S")!, "A1")).toBe("AΘ¢");
    expect(lost).toEqual([]);
  });

  it("reports a code page it does not know, and reads its text as Windows-1252", async () => {
    const { workbook, lost } = await Workbook.readWithDiagnostics(
      biff5Workbook({
        globals: [record(0x0042, u16(12345))],
        sheets: [{ name: ascii("S"), records: [label(0, 0, [0x41, 0xe9])] }]
      })
    );
    expect(Cell.getValue(Workbook.getWorksheet(workbook, "S")!, "A1")).toBe("Aé");
    expect(lost).toContain(
      "workbook: text in code page 12345, which this reader cannot decode, read as windows-1252"
    );
  });
});

describe("BIFF5 colours", () => {
  const fills = async (globals: number[][]) => {
    const wb = await Workbook.read(
      biff5Workbook({
        globals,
        fonts: [font("Arial", 47)],
        // XF 16: fill 24; 17: fill 47; 18: font 1, of colour 47; 19: a top border of 47.
        xfs: [xf({ fill: 24 }), xf({ fill: 47 }), xf({ font: 1 }), xf({ top: 47 })],
        sheets: [
          {
            name: ascii("S"),
            records: [
              label(0, 0, ascii("a"), 16),
              label(0, 1, ascii("b"), 17),
              label(0, 2, ascii("c"), 18),
              label(0, 3, ascii("d"), 19)
            ]
          }
        ]
      })
    );
    const ws = Workbook.getWorksheet(wb, "S")!;
    return {
      fill24: Cell.getFill(ws, "A1"),
      fill47: Cell.getFill(ws, "B1"),
      font47: Cell.getFont(ws, "C1")?.color,
      border47: Cell.getBorder(ws, "D1")?.top?.color
    };
  };

  it("resolves an index against BIFF5's default palette when the workbook has none", async () => {
    const read = await fills([]);
    // Entry 24 is 8080FF in BIFF5's palette, 9999FF in BIFF8's.
    expect(read.fill24).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF8080FF" }
    });
    // A cell format's 47 is shown as entry 22; a font's is entry 47 itself.
    expect(read.fill47).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFC0C0C0" }
    });
    expect(read.border47).toEqual({ argb: "FFC0C0C0" });
    expect(read.font47).toEqual({ argb: "FFE3E3E3" });
  });

  it("reads a format's 47 as whatever the palette holds at 22", async () => {
    const palette = Array.from({ length: 56 }, (_, index) =>
      index === 22 - 8 ? [0x12, 0x34, 0x56, 0] : [0, 0, 0, 0]
    ).flat();
    const read = await fills([record(0x0092, [...u16(56), ...palette])]);
    expect(read.fill47).toEqual({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF123456" }
    });
  });
});

describe("BIFF5 workbooks", () => {
  it("reports a drawing object it drops on every later write, so the default refuses", async () => {
    // A line (`Obj` type 1): its 34-byte header, then nothing the reader needs.
    const line = record(0x005d, [
      ...u32(1),
      ...u16(0x01),
      ...u16(1),
      ...u16(0x0614),
      ...[1, 0, 1, 0, 3, 0, 4, 0].flatMap(u16),
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u16(0)
    ]);
    const wb = await Workbook.read(
      biff5Workbook({ sheets: [{ name: ascii("S"), records: [line] }] })
    );
    for (const format of ["xls", "xlsx", "xlsb"] as const) {
      const error = await Workbook.toBuffer(wb, { format }).catch(caught => caught);
      expect(error, format).toBeInstanceOf(ExcelUnsupportedFeatureError);
      expect((error as ExcelUnsupportedFeatureError).items, format).toContain(
        "S: 1 drawing object(s) (pictures, shapes or controls) (dropped when read)"
      );
    }
  });

  it("asks for the password to open, which BIFF5 keeps as an XOR key and verifier", async () => {
    const bytes = biff5Workbook({
      globals: [record(0x002f, [...u16(0x1234), ...u16(0x5678)])],
      sheets: [{ name: ascii("S"), records: [] }]
    });
    await expect(Workbook.read(bytes)).rejects.toThrow(ExcelEncryptedError);
    await expect(Workbook.read(bytes, { password: "secret" })).rejects.toThrow(
      ExcelDecryptionError
    );
  });

  it("refuses a BIFF5 password header cut short", async () => {
    const bytes = biff5Workbook({
      globals: [record(0x002f, [...u16(0x1234)])],
      sheets: [{ name: ascii("S"), records: [] }]
    });
    await expect(Workbook.read(bytes, { password: "secret" })).rejects.toThrow(/truncated/);
  });

  it("reads BIFF5 records under BIFF8's stream name, as some writers store them", async () => {
    const wb = await Workbook.read(
      biff5Workbook({
        streamName: "Workbook",
        sheets: [{ name: ascii("S"), records: [label(0, 0, ascii("x"))] }]
      })
    );
    expect(Cell.getValue(Workbook.getWorksheet(wb, "S")!, "A1")).toBe("x");
  });

  it("reads a note continued in further Note records", async () => {
    const first = ascii("a".repeat(2048));
    const rest = ascii("bc");
    const wb = await Workbook.read(
      biff5Workbook({
        sheets: [
          {
            name: ascii("S"),
            records: [
              label(0, 0, ascii("x")),
              record(0x001c, [...u16(0), ...u16(0), ...u16(first.length + rest.length), ...first]),
              record(0x001c, [...u16(0xffff), ...u16(0), ...u16(rest.length), ...rest])
            ]
          }
        ]
      })
    );
    const note = Cell.getNote(Workbook.getWorksheet(wb, "S")!, "A1");
    const text = typeof note === "string" ? note : note?.texts?.map(run => run.text).join("");
    expect(text).toBe(`${"a".repeat(2048)}bc`);
  });

  it("reads page breaks, which BIFF5 gives as rows and columns alone", async () => {
    const wb = await Workbook.read(
      biff5Workbook({
        sheets: [
          {
            name: ascii("S"),
            records: [
              record(0x001b, [...u16(2), ...u16(9), ...u16(24)]),
              record(0x001a, [...u16(1), ...u16(3)])
            ]
          }
        ]
      })
    );
    const model = Worksheet.getModel(Workbook.getWorksheet(wb, "S")!);
    expect(model.rowBreaks).toEqual([
      { id: 9, max: 65535, man: 1 },
      { id: 24, max: 65535, man: 1 }
    ]);
    expect(model.colBreaks).toEqual([{ id: 3, max: 1048575, man: 1 }]);
  });
});

describe("BIFF5 formula tokens", () => {
  const text = codePageText(1251);
  const context: XlsFormulaContext = {
    sheetNames: ["Data", "Other"],
    // The sheet's own entries: `\u0002` (the sheet itself, Data), Other, an add-in, and a sheet of another workbook.
    externSheets: [
      { supBook: 0, firstSheet: 0, lastSheet: 0 },
      { supBook: 0, firstSheet: 1, lastSheet: 1 },
      { supBook: 1, firstSheet: 0xfffe, lastSheet: 0xfffe },
      { supBook: 2, firstSheet: 0, lastSheet: 0 },
      { supBook: 2, firstSheet: 1, lastSheet: 1 }
    ],
    supBooks: [
      { kind: "self", externNames: [] },
      { kind: "addIn", externNames: ["EDATE"] },
      { kind: "external", ordinal: 1, path: "ext.xls", sheetNames: ["Jan", "Feb"], externNames: [] }
    ],
    names: [{ name: "Rate" }],
    sheetIndex: 0,
    biff5: { text }
  };
  const decode = (
    rgce: number[],
    extra: number[] = [],
    extraContext: Partial<XlsFormulaContext> = {}
  ) =>
    decodeFormula(
      Uint8Array.from(rgce),
      Uint8Array.from(extra),
      { ...context, ...extraContext },
      "test"
    );
  /** BIFF5's 3D prefix: `ixals`, eight unused bytes, `itabFirst`, `itabLast`. */
  const sheets = (ixals: number, first: number, last: number) => [
    ...u16(ixals & 0xffff),
    ...new Array(8).fill(0),
    ...u16(first),
    ...u16(last)
  ];

  it("reads a reference's flags from its row field and its 8-bit column", () => {
    expect(decode([0x44, ...u16(0xc001), 1])).toBe("B2");
    expect(decode([0x44, ...u16(0x0001), 1])).toBe("$B$2");
    // Rows 1–16,384 are BIFF5's whole column.
    expect(decode([0x25, ...u16(0x4000), ...u16(0x7fff), 0, 0])).toBe("A:A");
    expect(decode([0x25, ...u16(0x8000), ...u16(0x8000), 0, 0xff])).toBe("1:1");
  });

  it("wraps a shared formula's offsets round BIFF5's 16,384 rows", () => {
    // One row up and one column left of C6.
    expect(decode([0x4c, ...u16(0xffff), 0xff], [], { origin: { row: 5, col: 2 } })).toBe("B5");
  });

  it("names this workbook's sheets in the token, and another workbook's through its entries", () => {
    expect(decode([0x3a, ...sheets(-1, 0, 1), ...u16(0xc000), 0])).toBe("Data:Other!A1");
    expect(decode([0x3a, ...sheets(-2, 1, 1), ...u16(0xc000), 0])).toBe("Other!A1");
    expect(decode([0x3b, ...sheets(4, 0, 5), ...u16(0), ...u16(1), 0, 0])).toBe(
      "[1]Jan:Feb!$A$1:$A$2"
    );
    expect(decode([0x3a, ...sheets(-1, 0xffff, 0xffff), ...u16(0), 0])).toBe("#REF!$A$1");
  });

  it("reads names, add-in functions, strings and array constants", () => {
    expect(decode([0x23, ...u16(1), ...new Array(12).fill(0)])).toBe("Rate");
    // EDATE through the add-in entry, then the call to the user-defined function 255.
    const nameX = [0x39, ...u16(3), ...new Array(8).fill(0), ...u16(1), ...new Array(12).fill(0)];
    expect(decode([...nameX, 0x1e, ...u16(1), 0x42, 2, ...u16(0xff)])).toBe("EDATE(1)");
    // "Да" in Windows-1251.
    expect(decode([0x17, 2, 0xc4, 0xe0])).toBe('"Да"');
    // Two columns, one row — counts as they are, where BIFF8 stores them less one.
    expect(
      decode(
        [0x60, ...new Array(7).fill(0)],
        [2, ...u16(1), 0x01, 0, 0, 0, 0, 0, 0, 0xf0, 0x3f, 0x02, 2, ...ascii("ab")]
      )
    ).toBe('{1,"ab"}');
  });
});
