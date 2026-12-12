import { resolveColumnRanges } from "@excel/utils/column-ranges";
import { describe, expect, it } from "vitest";

describe("resolveColumnRanges", () => {
  it("lets a later range overwrite the columns it shares with an earlier one", () => {
    const wide = { min: 1, max: 4, width: 15 };
    const hidden = { min: 2, max: 3, width: 15, hidden: true };
    expect(resolveColumnRanges([wide, hidden])).toEqual([
      { min: 1, max: 1, width: 15 },
      hidden,
      { min: 4, max: 4, width: 15 }
    ]);
  });

  it("goes by the order of the ranges, not by min", () => {
    const hidden = { min: 2, max: 3, hidden: true };
    const all = { min: 1, max: 4 };
    expect(resolveColumnRanges([hidden, all])).toEqual([all]);
  });

  it("puts ranges listed out of order into column order, gaps kept", () => {
    const right = { min: 5, max: 6 };
    const left = { min: 1, max: 2 };
    expect(resolveColumnRanges([right, left])).toEqual([left, right]);
  });

  it("keeps a range nothing overlaps as the same object", () => {
    const range = { min: 3, max: 3 };
    expect(resolveColumnRanges([range])[0]).toBe(range);
    expect(resolveColumnRanges([])).toEqual([]);
  });

  it("costs what the ranges number, not how wide they are", () => {
    // Ten thousand ranges over every column, and one reaching far past the sheet: column by column, these were
    // 164 million steps and an array of a thousand million slots.
    const wide = Array.from({ length: 10_000 }, (_, index) => ({ min: 1, max: 16_384, index }));
    expect(resolveColumnRanges(wide)).toEqual([{ min: 1, max: 16_384, index: 9_999 }]);
    // Past XFD is not a column.
    expect(resolveColumnRanges([{ min: 1, max: 1e9 }])).toEqual([{ min: 1, max: 16_384 }]);
    expect(resolveColumnRanges([{ min: 20_000, max: 30_000 }])).toEqual([]);
  });
});
