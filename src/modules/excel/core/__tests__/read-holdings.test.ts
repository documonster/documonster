import {
  finishSheetHoldings,
  holdCells,
  holdNewCell,
  holdRows,
  startSheetHoldings
} from "@excel/core/read-holdings";
import { ExcelLimitExceededError } from "@excel/errors";
import { describe, expect, it } from "vitest";

function limitOf(run: () => void): unknown {
  try {
    run();
  } catch (error) {
    expect(error).toBeInstanceOf(ExcelLimitExceededError);
    return (error as ExcelLimitExceededError).limit;
  }
  return undefined;
}

describe("sheet holdings", () => {
  it("counts nothing when the read sets no limit", () => {
    expect(startSheetHoldings({}, () => false, [[1, 5]])).toBeUndefined();
  });

  it("refuses what the sheet already holds past a limit", () => {
    expect(
      limitOf(() =>
        startSheetHoldings({ maxRows: 1 }, () => false, [
          [1, 1],
          [2, 1]
        ])
      )
    ).toBe("maxRows");
    expect(limitOf(() => startSheetHoldings({ maxCols: 2 }, () => false, [[1, 3]]))).toBe(
      "maxCols"
    );
  });

  it("does not count a slot twice where the sheet holds its cell", () => {
    // Row 1 holds A1 and C1; a range over A1:C2 adds B1 to it and three cells to row 2.
    const held = new Set(["1:1", "1:3"]);
    const holdings = startSheetHoldings(
      { maxRows: 2, maxCols: 3 },
      (row, column) => held.has(`${row}:${column}`),
      [[1, 2]]
    );
    holdCells(holdings, 1, 1, 2, 3);
    expect([...holdings!.rows]).toEqual([
      [1, 3],
      [2, 3]
    ]);
    expect(limitOf(() => holdNewCell(holdings, 2))).toBe("maxCols");
  });

  it("counts a row held for a setting of its own once, however it is reached", () => {
    const holdings = startSheetHoldings({ maxRows: 2, maxEmptyRows: 1 }, () => false);
    holdRows(holdings, 1, 2);
    // Row 2 gains a cell: it moves from `maxEmptyRows` to `maxRows`, and is still one row.
    holdCells(holdings, 2, 1, 3, 1);
    expect(holdings!.tally!.rows.size).toBe(3);
    expect(holdings!.tally!.withCells).toBe(2);
    finishSheetHoldings(holdings);
    expect(limitOf(() => holdCells(holdings, 4, 1, 4, 1))).toBe("maxRows");
  });

  it("counts a row with no cell against maxEmptyRows, not maxRows", () => {
    const holdings = startSheetHoldings({ maxRows: 1, maxEmptyRows: 2 }, () => false);
    holdCells(holdings, 1, 1, 1, 1);
    holdRows(holdings, 2, 3);
    finishSheetHoldings(holdings);
    expect(limitOf(() => holdRows(holdings, 4, 4))).toBe("maxEmptyRows");
  });

  it("refuses rows with no cell once the sheet is counted, since a later cell may move one to maxRows", () => {
    const holdings = startSheetHoldings({ maxRows: 2, maxEmptyRows: 1 }, () => false);
    holdRows(holdings, 1, 3);
    // Three rows without a cell, two more than `maxEmptyRows`, but a merge can still reach them.
    holdCells(holdings, 1, 1, 2, 1);
    finishSheetHoldings(holdings);

    const over = startSheetHoldings({ maxRows: 2, maxEmptyRows: 1 }, () => false);
    holdRows(over, 1, 3);
    expect(limitOf(() => finishSheetHoldings(over))).toBe("maxEmptyRows");
    // More rows than both limits together can never come within them.
    expect(limitOf(() => holdRows(over, 4, 4))).toBe("maxEmptyRows");
  });

  it("bounds rows with no cell when only maxRows is set, by the larger of it and 100,000", () => {
    const small = startSheetHoldings({ maxRows: 3 }, () => false);
    holdRows(small, 1, 100_000);
    finishSheetHoldings(small);
    holdRows(small, 100_001, 100_001);
    expect(limitOf(() => finishSheetHoldings(small))).toBe("maxEmptyRows");

    // Never fewer than `maxRows`, so no sheet `maxRows` accepted when these rows counted against it is refused.
    const large = startSheetHoldings({ maxRows: 200_000 }, () => false);
    holdRows(large, 1, 200_000);
    finishSheetHoldings(large);
    expect(startSheetHoldings({ maxCols: 3 }, () => false)!.tally).toBeUndefined();
  });

  it("keeps cell counts only for maxCols, the one limit that reads them", () => {
    const holdings = startSheetHoldings({ maxRows: 5 }, () => false, [[1, 3]]);
    holdCells(holdings, 2, 1, 3, 4);
    holdNewCell(holdings, 4);
    expect(holdings!.rows.size).toBe(0);
    expect(holdings!.tally!.withCells).toBe(4);
  });

  it("costs what the limit allows, not what a range over the whole sheet names", () => {
    let asked = 0;
    const holdings = startSheetHoldings({ maxRows: 10, maxCols: 16384 }, () => {
      asked++;
      return false;
    });
    expect(limitOf(() => holdCells(holdings, 1, 1, 1048576, 1))).toBe("maxRows");
    // Rows the sheet does not hold yet have nothing to ask about.
    expect(asked).toBe(0);
    // The eleventh row is refused before its cells are counted.
    expect(holdings!.rows.size).toBe(10);

    // Wider than `maxCols`: refused before its first row is looked at.
    const narrow = startSheetHoldings({ maxCols: 10 }, () => {
      asked++;
      return false;
    });
    expect(limitOf(() => holdCells(narrow, 1, 1, 1048576, 16384))).toBe("maxCols");
    expect(narrow!.rows.size).toBe(0);
  });
});
