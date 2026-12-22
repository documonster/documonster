/**
 * A merge on a streaming writer holds a cell in a covered slot only where the writer holds the row — as a merge on a
 * worksheet does (`findMergeMaster` in `core/worksheet-core`) — so it costs what the writer holds, not its area. Every
 * other slot reads, takes edits and comes back as the merged cell it would have been.
 */
import { Cell, ExcelMergeConflictError, Row, Stream, Workbook, Worksheet } from "@excel/index";
import { describe, expect, it } from "vitest";

function writer(): { wb: Stream.WorkbookWriter; ws: Stream.WorksheetWriter } {
  const wb = new Stream.WorkbookWriter({ useStyles: true });
  return { wb, ws: Workbook.addWorksheet(wb, "S") };
}

async function readBack(wb: Stream.WorkbookWriter) {
  return Workbook.listWorksheets(await Workbook.read(await wb.toBuffer()))[0]!;
}

describe("a merge on a streaming writer", () => {
  it("covers the sheet without making its rows", async () => {
    const { wb, ws } = writer();
    ws.addRow(["all"]);
    Worksheet.merge(ws, "A1:XFD1048000");
    expect(Cell.getValue(ws, "XFD1048000")).toBe("all");
    expect(Cell.isMerged(ws, "B900000")).toBe(true);
    expect(ws.findRow(2)).toBeUndefined();
    // A row appended after a merge comes below it, as when the merge made its rows.
    expect(ws.addRow(["next"]).number).toBe(1_048_001);
    const back = await readBack(wb);
    expect(Worksheet.getMergedRegions(back)).toEqual([
      { top: 1, left: 1, bottom: 1_048_000, right: 16_384 }
    ]);
    expect(Cell.getValue(back, "A1048001")).toBe("next");
    expect(Cell.getValue(back, "C5")).toBe("all");
  });

  it("answers for a covered slot with its master after the master's row is written", async () => {
    const { wb, ws } = writer();
    ws.addRow(["m"]);
    Worksheet.merge(ws, "A1:C4");
    Stream.commitRow(ws.getRow(1));
    expect(Cell.getValue(ws, "B3")).toBe("m");
    expect(Cell.getMergeMasterAddress(ws, "B3")).toBe("A1");
    // The handle getter makes the row with its merged cells, as the merge made them when it held the row.
    expect(ws.getRow(3).cells).toHaveLength(3);
    Stream.commitRow(ws.getRow(3));
    expect([1, 2, 3, 4].map(r => ws.isRowCommitted(r))).toEqual([true, true, true, false]);
    expect(ws.addRow(["n"]).number).toBe(5);
    const back = await readBack(wb);
    expect(Cell.getValue(back, "C4")).toBe("m");
    expect(Cell.getValue(back, "A5")).toBe("n");
  });

  it("reads, iterates and hands out rows as when the merge made them", async () => {
    // What a writer answered when a merge gave every covered slot a cell, row by row, before it was written.
    const { wb, ws } = writer();
    ws.addRow(["a", "b", "c"]);
    Worksheet.merge(ws, "A1:B3");
    const slot = (address: string) => [
      Cell.has(ws, address),
      Cell.getValue(ws, address),
      Cell.isMerged(ws, address),
      Cell.getMergeMasterAddress(ws, address)
    ];
    expect(slot("B2")).toEqual([true, "a", true, "A1"]);
    expect(slot("C2")).toEqual([false, null, false, "C2"]);
    expect([1, 2, 3, 4].map(r => Row.has(ws, r))).toEqual([true, true, true, false]);
    expect([1, 2, 3].map(r => Row.getValues(ws, r))).toEqual([
      ["a", "a", "c"],
      ["a", "a"],
      ["a", "a"]
    ]);
    expect([1, 2, 3].map(r => Row.getCellCount(ws, r))).toEqual([3, 2, 2]);
    const rows: number[] = [];
    ws.eachRow((_row, n) => rows.push(n));
    const allRows: number[] = [];
    ws.eachRow({ includeEmpty: true }, (_row, n) => allRows.push(n));
    expect([rows, allRows, ws.lastRow?.number]).toEqual([[1, 2, 3], [1, 2, 3], 3]);
    expect(ws.getRow(2).cells).toHaveLength(2);
    expect(ws.addRow(["n"]).number).toBe(4);
    const back = await readBack(wb);
    expect(Worksheet.rowCount(back)).toBe(4);
    expect(Cell.getValue(back, "B3")).toBe("a");
  });

  it("gives a cell made in a covered slot to the merge", () => {
    const { ws } = writer();
    ws.addRow(["m"]);
    Worksheet.merge(ws, "A1:B3");
    Cell.setValue(ws, "B3", "z");
    expect(Cell.getValue(ws, "A1")).toBe("z");
    Cell.setFont(ws, "A2", { bold: true });
    expect(Cell.getType(ws, "A2")).toBe(Cell.getType(ws, "B2"));
    expect(Row.getValues(ws, 2)).toEqual(["z", "z"]);
  });

  it("checks a new merge against the ones near it, however many there are", () => {
    const { ws } = writer();
    const started = performance.now();
    for (let r = 1; r <= 60_000; r += 2) {
      ws.addRow(["a"]);
      ws.addRow([]);
      Worksheet.merge(ws, { top: r, left: 1, bottom: r + 1, right: 2 });
    }
    // Comparing each merge with every one before it took over ten seconds here.
    expect(performance.now() - started).toBeLessThan(5000);
    expect(() => Worksheet.merge(ws, "B30000:C30000")).toThrow();
  });

  it("appends past merges an edit of the last row takes off and puts back, without measuring them all", () => {
    // `Row.spliceCells` moves the row's merge, which takes the bottom merge off the sheet; the next `addRow` asks how
    // far the merges reach. Measuring every merge to answer made 40,000 rows take over three minutes.
    const { ws } = writer();
    const started = performance.now();
    for (let r = 1; r <= 20_000; r++) {
      const row = ws.addRow([r, r]);
      Worksheet.merge(ws, { top: r, left: 4, bottom: r, right: 6 });
      Row.spliceCells(ws, r, 1, 0, "x");
      if (r % 100 === 0 && r < 20_000) {
        Stream.commitRow(row);
      }
    }
    expect(performance.now() - started).toBeLessThan(5000);
    expect(ws.addRow(["end"]).number).toBe(20_001);
    // The last row's merge moved one column right, to E20000:G20000.
    expect(() => Worksheet.merge(ws, "G20000:H20000")).toThrow(ExcelMergeConflictError);
    expect(() => Worksheet.merge(ws, "C20000:D20000")).not.toThrow();
  });
});
