import { holdCells, holdNewCell, holdRows, startSheetHoldings } from "@excel/core/read-holdings";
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
    const holdings = startSheetHoldings({ maxRows: 3 }, () => false);
    holdRows(holdings, 1, 2);
    holdCells(holdings, 2, 1, 3, 1);
    expect(holdings!.rows.size).toBe(3);
    expect(limitOf(() => holdRows(holdings, 4, 4))).toBe("maxRows");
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
    expect(holdings!.rows.size).toBe(11);

    // Wider than `maxCols`: refused before its first row is looked at.
    const narrow = startSheetHoldings({ maxCols: 10 }, () => {
      asked++;
      return false;
    });
    expect(limitOf(() => holdCells(narrow, 1, 1, 1048576, 16384))).toBe("maxCols");
    expect(narrow!.rows.size).toBe(0);
  });
});
