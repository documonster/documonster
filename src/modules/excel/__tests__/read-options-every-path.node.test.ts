/**
 * One read's options hold whichever container the bytes are and whichever entry point reads them: the `zip` limits,
 * `checkCrc32` and `maxRows` / `maxCols` used to be honoured by the buffered XLSX reader only — an XLSB read, a
 * diagnostic read and a streamed XLSX read accepted them and read the package anyway.
 */
import { readCfb, writeCfb } from "@archive/cfb/cfb";
import { ArchiveLimitExceededError } from "@archive/core/errors";
import { Archive } from "@archive/index";
import { ExcelArgumentError } from "@excel/errors";
import { Cell, ExcelLimitExceededError, Range, Row, Workbook, Worksheet } from "@excel/index";
import { iterateBiffRecords } from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";
import { iterateInterpretableRecords } from "@excel/xlsb/binary";
import { recordSpec } from "@excel/xlsb/spec/records";
import { readXlsxStreamInto as readBrowserStream } from "@excel/xlsx/read/stream.browser";
import { describe, expect, it } from "vitest";

async function sample(
  format: "xlsx" | "xlsb",
  options: { level?: number } = {}
): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Cell.setValue(ws, "A1", "x".repeat(100));
  Cell.setValue(ws, "B1", 3);
  Cell.setValue(ws, "A2", 2);
  return Workbook.toBuffer(wb, {
    format,
    ...(options.level === undefined ? {} : { zip: { level: options.level } })
  });
}

async function failure(run: () => Promise<unknown>): Promise<unknown> {
  try {
    await run();
    return undefined;
  } catch (error) {
    return error;
  }
}

function expectLimit(error: unknown, limit: string, allowed: number): void {
  expect(error).toBeInstanceOf(ExcelLimitExceededError);
  expect(error).toMatchObject({ limit, allowed });
}

/** `bytes` with the first central-directory record's CRC-32 changed, so that part fails its check. */
function withBadCrc(bytes: Uint8Array): Uint8Array {
  const bad = bytes.slice();
  const view = new DataView(bad.buffer, bad.byteOffset, bad.byteLength);
  for (let i = 0; i < bad.length - 20; i++) {
    if (view.getUint32(i, true) === 0x02014b50) {
      view.setUint32(i + 16, (view.getUint32(i + 16, true) + 1) >>> 0, true);
      break;
    }
  }
  return bad;
}

describe("XLSB reads honour the read's options", () => {
  it.each([
    ["read", (bytes: Uint8Array, options: object) => Workbook.read(bytes, options)],
    [
      "readWithDiagnostics",
      (bytes: Uint8Array, options: object) => Workbook.readWithDiagnostics(bytes, options)
    ]
  ])("%s applies zip.maxEntries and zip.maxTotalUncompressedSize", async (_name, read) => {
    const bytes = await sample("xlsb");
    expectLimit(await failure(() => read(bytes, { zip: { maxEntries: 0 } })), "maxEntries", 0);
    const total = await failure(() => read(bytes, { zip: { maxTotalUncompressedSize: 10 } }));
    expectLimit(total, "maxTotalUncompressedSize", 10);
    expect((total as Error).cause).toBeInstanceOf(ArchiveLimitExceededError);
  });

  it("applies maxRows and maxCols as the XLSX reader does", async () => {
    for (const format of ["xlsx", "xlsb"] as const) {
      const bytes = await sample(format);
      expectLimit(await failure(() => Workbook.read(bytes, { maxRows: 1 })), "maxRows", 1);
      expectLimit(await failure(() => Workbook.read(bytes, { maxCols: 1 })), "maxCols", 1);
      await expect(Workbook.read(bytes, { maxRows: 2, maxCols: 2 })).resolves.toBeDefined();
    }
  });

  it("honours checkCrc32: false", async () => {
    const bad = withBadCrc(await sample("xlsb", { level: 0 }));
    await expect(Workbook.read(bad)).rejects.toMatchObject({
      name: "ExcelPackageError",
      reason: "damaged"
    });
    await expect(Workbook.read(bad, { zip: { checkCrc32: false } })).resolves.toBeDefined();
  });
});

describe("maxRows and maxCols count what the read holds, in every container", () => {
  /** Three rows of data in two columns, and formatting below them — on the rows themselves, or on their cells. */
  async function formattedPast(
    format: "xlsx" | "xlsb" | "xls",
    on: "rows" | "cells"
  ): Promise<Uint8Array> {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Row.addMany(ws, [
      ["a", 1],
      ["b", 2],
      ["c", 3]
    ]);
    const fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEEEEE" } } as const;
    for (let row = 4; row <= 20; row++) {
      if (on === "rows") {
        Row.setFill(ws, row, fill);
      } else {
        Range.setStyle(ws, `A${row}:E${row}`, { fill });
      }
    }
    return Workbook.toBuffer(wb, { format });
  }

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: blanks collapsed into rectangles are neither rows nor columns",
    async format => {
      // Issue #305: the rows below the data held nothing once their blanks were collapsed, and still counted.
      const bytes = await formattedPast(format, "cells");
      const read = await Workbook.read(bytes, { blankCells: "collapse", maxRows: 3, maxCols: 2 });
      expect(Worksheet.rowCount(Workbook.listWorksheets(read)[0])).toBe(3);
      expectLimit(await failure(() => Workbook.read(bytes, { maxRows: 3 })), "maxRows", 3);
      expectLimit(await failure(() => Workbook.read(bytes, { maxCols: 2 })), "maxCols", 2);
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: a row formatted as a whole counts against maxEmptyRows, whatever blankCells says",
    async format => {
      // Issue #305 as reported: rows formatted as a whole hold no cell, so `maxRows` does not count them. The sheet
      // still keeps them — their format is what a later write needs — so `maxEmptyRows` bounds them instead.
      const bytes = await formattedPast(format, "rows");
      for (const blankCells of ["keep", "collapse"] as const) {
        const read = await Workbook.read(bytes, { blankCells, maxRows: 3 });
        const ws = Workbook.listWorksheets(read)[0];
        expect(Worksheet.rowCount(ws)).toBe(20);
        expect(Row.getFill(ws, 20)).toMatchObject({ fgColor: { argb: "FFEEEEEE" } });
        expectLimit(
          await failure(() => Workbook.read(bytes, { blankCells, maxRows: 2 })),
          "maxRows",
          2
        );
        expectLimit(
          await failure(() => Workbook.read(bytes, { blankCells, maxRows: 3, maxEmptyRows: 16 })),
          "maxEmptyRows",
          16
        );
        await expect(
          Workbook.read(bytes, { blankCells, maxRows: 3, maxEmptyRows: 17 })
        ).resolves.toBeDefined();
        await expect(
          Workbook.read(bytes, { blankCells, maxRows: 3, maxEmptyRows: Infinity })
        ).resolves.toBeDefined();
        // Without `maxRows`, it is checked once the sheet is read.
        expectLimit(
          await failure(() => Workbook.read(bytes, { blankCells, maxEmptyRows: 16 })),
          "maxEmptyRows",
          16
        );
        await expect(Workbook.read(bytes, { blankCells, maxEmptyRows: 17 })).resolves.toBeDefined();
      }
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: a formatted row a note reaches holds a cell, and counts against maxRows instead",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Row.addMany(ws, [["a"], ["b"], ["c"]]);
      const fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEEEEE" } } as const;
      for (let row = 4; row <= 20; row++) {
        Row.setFill(ws, row, fill);
      }
      Cell.setNote(ws, "B20", "note");
      const bytes = await Workbook.toBuffer(wb, { format });
      await expect(Workbook.read(bytes, { maxRows: 4, maxEmptyRows: 16 })).resolves.toBeDefined();
      expectLimit(
        await failure(() => Workbook.read(bytes, { maxRows: 4, maxEmptyRows: 15 })),
        "maxEmptyRows",
        15
      );
      expectLimit(await failure(() => Workbook.read(bytes, { maxRows: 3 })), "maxRows", 3);
    }
  );

  it("bounds the rows held for a setting by the larger of maxRows and 100,000 when maxEmptyRows is unset", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Row.addMany(ws, [["a"]]);
    for (let row = 2; row <= 100_002; row++) {
      Row.setHeight(ws, row, 20);
    }
    const bytes = await Workbook.toBuffer(wb);
    expectLimit(await failure(() => Workbook.read(bytes, { maxRows: 1 })), "maxEmptyRows", 100_000);
    await expect(
      Workbook.read(bytes, { maxRows: 1, maxEmptyRows: 100_001 })
    ).resolves.toBeDefined();
    for (const maxEmptyRows of [-1, 1.5]) {
      await expect(Workbook.read(bytes, { maxEmptyRows })).rejects.toThrow(ExcelArgumentError);
    }
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: a formatted row a merge reaches holds cells, and counts against maxRows instead",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Row.addMany(ws, [["a"], ["b"], ["c"]]);
      const fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEEEEE" } } as const;
      for (let row = 4; row <= 20; row++) {
        Row.setFill(ws, row, fill);
      }
      Worksheet.merge(ws, "B4:B20");
      const bytes = await Workbook.toBuffer(wb, { format });
      // The rows the merge reaches are counted without a cell as they are parsed, and with one once it is added.
      await expect(Workbook.read(bytes, { maxRows: 20, maxEmptyRows: 0 })).resolves.toBeDefined();
      expectLimit(
        await failure(() => Workbook.read(bytes, { maxRows: 19, maxEmptyRows: 17 })),
        "maxRows",
        19
      );
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: a blank given back for a note counts, though it arrives after the parse",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Row.addMany(ws, [["a"], ["b"], ["c"]]);
      Range.setStyle(ws, "A4:B20", {
        fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEEEEE" } }
      });
      Cell.setNote(ws, "B20", "note");
      const bytes = await Workbook.toBuffer(wb, { format });
      // Row 20 held only collapsed blanks while the sheet was parsed; the note gives B20 its cell back afterwards.
      expectLimit(
        await failure(() => Workbook.read(bytes, { blankCells: "collapse", maxRows: 3 })),
        "maxRows",
        3
      );
      const read = await Workbook.read(bytes, { blankCells: "collapse", maxRows: 4 });
      expect(Cell.getNote(Workbook.listWorksheets(read)[0], "B20")).toBe("note");
    }
  );

  it("counts the slots a merge covers, which no record in the sheet stands for", async () => {
    // One cell and a merge over 50,000 rows: the model holds a cell for every slot, and read 50,000 rows under
    // `maxRows: 10` while the `<row>` elements numbered one.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", 1);
    const parts = await Archive.unpackZip(await Workbook.toBuffer(wb));
    const bytes = Archive.packZipSync(
      [...parts].map(([name, entry]): [string, Uint8Array] => [
        name,
        name === "xl/worksheets/sheet1.xml"
          ? new TextEncoder().encode(
              new TextDecoder()
                .decode(entry.data)
                .replace(
                  "</sheetData>",
                  '</sheetData><mergeCells count="1"><mergeCell ref="A1:B50000"/></mergeCells>'
                )
            )
          : entry.data
      ])
    );
    expectLimit(await failure(() => Workbook.read(bytes, { maxRows: 10 })), "maxRows", 10);
    expectLimit(await failure(() => Workbook.read(bytes, { maxCols: 1 })), "maxCols", 1);
    const read = await Workbook.read(bytes, { maxRows: 50_000, maxCols: 2 });
    expect(Worksheet.rowCount(Workbook.listWorksheets(read)[0])).toBe(50_000);
  });

  it.each(["xlsb", "xls"] as const)(
    "%s: counts a merge over cells the file does not write",
    async format => {
      // Excel writes no record for a covered cell it has no format for; stretched here to 50,000 rows over a file whose
      // records name two, so only the merge says what the sheet will hold.
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 1);
      Worksheet.merge(ws, "A1:A2");
      const bytes = await Workbook.toBuffer(wb, { format });
      const stretched = format === "xlsb" ? await stretchXlsbMerge(bytes) : stretchXlsMerge(bytes);
      expectLimit(await failure(() => Workbook.read(stretched, { maxRows: 10 })), "maxRows", 10);
      const read = await Workbook.read(stretched, { maxRows: 50_000 });
      expect(Worksheet.rowCount(Workbook.listWorksheets(read)[0])).toBe(50_000);
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "%s: a merge's slots are not counted twice where the file has their cells",
    async format => {
      // Excel and this library write a merge's covered cells as well; those are the same cells, not more.
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 1);
      Range.setStyle(ws, "A1:C4", {
        fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEEEEE" } }
      });
      Worksheet.merge(ws, "A1:C4");
      const bytes = await Workbook.toBuffer(wb, { format });
      await expect(Workbook.read(bytes, { maxRows: 4, maxCols: 3 })).resolves.toBeDefined();
      expectLimit(await failure(() => Workbook.read(bytes, { maxCols: 2 })), "maxCols", 2);
    }
  );
});

/** `bytes` with its one merge's last row moved to row 50,000, through the sheet part's `BrtMergeCell`. */
async function stretchXlsbMerge(bytes: Uint8Array): Promise<Uint8Array> {
  const parts = await Archive.unpackZip(bytes);
  return Archive.packZipSync(
    [...parts].map(([name, entry]): [string, Uint8Array] => {
      const data = entry.data.slice();
      if (name === "xl/worksheets/sheet1.bin") {
        for (const record of iterateInterpretableRecords(data, name)) {
          if (recordSpec(record.id)?.name === "BrtMergeCell") {
            // `rwLast`, the second 32-bit field, zero-based.
            new DataView(record.payload.buffer, record.payload.byteOffset).setUint32(
              4,
              49_999,
              true
            );
          }
        }
      }
      return [name, data];
    })
  );
}

/** `bytes` with its one merge's last row moved to row 50,000, through the sheet's `MergeCells` record. */
function stretchXlsMerge(bytes: Uint8Array): Uint8Array {
  const entries = readCfb(bytes).map(entry => ({ ...entry, data: entry.data.slice() }));
  const stream = entries.find(entry => entry.name === "Workbook")!.data;
  for (const record of iterateBiffRecords(stream, "Workbook")) {
    if (record.id === BiffId.MergeCells) {
      // `cmcs`, then the first `Ref8U`: `rwFirst`, `rwLast` — zero-based, 16 bits each.
      const payload = record.fragments[0]!;
      new DataView(payload.buffer, payload.byteOffset).setUint16(4, 49_999, true);
    }
  }
  return writeCfb(entries);
}

describe("a streamed XLSX read holds the container limits", () => {
  it("counts parts and inflated bytes as they arrive", async () => {
    const bytes = await sample("xlsx");
    expectLimit(
      await failure(() => Workbook.readStream([bytes], { zip: { maxEntries: 0 } })),
      "maxEntries",
      0
    );
    expectLimit(
      await failure(() => Workbook.readStream([bytes], { zip: { maxEntrySize: 50 } })),
      "maxEntrySize",
      50
    );
    await expect(Workbook.readStream([bytes])).resolves.toBeDefined();
  });

  it("charges the bytes of a part it skips, as the buffered read does", async () => {
    const { Archive } = await import("@archive/index");
    const parts = await Archive.unpackZip(await sample("xlsx"));
    const entries: [string, Uint8Array][] = [...parts].map(([name, entry]) => [name, entry.data]);
    // A part the reader does not parse: kept as it is, and its bytes still count.
    entries.push(["xl/printerSettings/printerSettings1.bin", new Uint8Array(100_000).fill(32)]);
    const bytes = Archive.packZipSync(entries, { level: 9 });
    expectLimit(
      await failure(() => Workbook.read(bytes, { zip: { maxEntrySize: 20_000 } })),
      "maxEntrySize",
      20_000
    );
    expectLimit(
      await failure(() => Workbook.readStream([bytes], { zip: { maxEntrySize: 20_000 } })),
      "maxEntrySize",
      20_000
    );
    await expect(Workbook.readStream([bytes])).resolves.toBeDefined();
  });
});

describe("the browser stream reader takes every input readStream declares", () => {
  it("reads a Web ReadableStream and an async iterable", async () => {
    const bytes = await sample("xlsx");
    const web = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(bytes);
        controller.close();
      }
    });
    const fromWeb = await readBrowserStream(Workbook.create(), web);
    expect(Cell.getValue(Workbook.getWorksheet(fromWeb, "S")!, "B1")).toBe(3);
    const fromIterable = await readBrowserStream(
      Workbook.create(),
      (async function* () {
        yield bytes;
      })()
    );
    expect(Cell.getValue(Workbook.getWorksheet(fromIterable, "S")!, "B1")).toBe(3);
  });

  it("decrypts with the read's password", async () => {
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", 7);
    const encrypted = await Workbook.toBuffer(wb, { password: "p", encryption: { spinCount: 1 } });
    const read = await readBrowserStream(Workbook.create(), [encrypted], { password: "p" });
    expect(Cell.getValue(Workbook.getWorksheet(read, "S")!, "A1")).toBe(7);
  });
});

describe("an XLSB write honours zip", () => {
  it("applies the compression level, and rebuilds an unchanged package that asks for one", async () => {
    const stored = await sample("xlsb", { level: 0 });
    const compressed = await sample("xlsb", { level: 9 });
    expect(stored.length).toBeGreaterThan(compressed.length);

    const unchanged = await Workbook.read(compressed);
    // Without zip settings an unchanged package comes back as it arrived; with them it is written as asked.
    expect(await Workbook.toBuffer(unchanged, { format: "xlsb" })).toEqual(compressed);
    const rewritten = await Workbook.toBuffer(unchanged, { format: "xlsb", zip: { level: 0 } });
    expect(rewritten.length).toBeGreaterThan(compressed.length);
  });
});
