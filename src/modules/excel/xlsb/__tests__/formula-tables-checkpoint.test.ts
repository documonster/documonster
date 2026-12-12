/**
 * A formula refused halfway leaves the workbook's `BrtExternSheet` table as it was, and refuses with its own error even
 * when the table cannot be added to.
 */
import { XlsbParseError } from "@excel/errors";
import { encodeFormula, formulaTablesCheckpoint } from "@excel/xlsb/formula/ptg";
import { describe, expect, it } from "vitest";

const sheetNames = ["One", "Two", "Three"];

describe("formulaTablesCheckpoint", () => {
  it("takes back the entries of a formula refused after it added them", () => {
    const externSheets = [
      { first: 0, last: 0 },
      { first: 1, last: 1 }
    ];
    const context = { sheetNames, externSheets };
    // The span appends an entry before `RANK`'s second argument is refused.
    expect(() => encodeFormula("SUM(One:Two!A1)+RANK(A1,{1,2})", context, "A1")).toThrow();
    expect(externSheets).toHaveLength(2);
    expect(() => encodeFormula("SUM(One:Two!A1)", context, "A1")).not.toThrow();
    expect(externSheets).toHaveLength(3);
  });

  it("restores nothing when nothing was added, so a frozen table refuses with the reference's own error", () => {
    const context = { sheetNames, externSheets: Object.freeze([{ first: 0, last: 0 }]) };
    expect(() => encodeFormula("SUM(One:Two!A1)", context, "A1")).toThrow(XlsbParseError);
    const rollback = formulaTablesCheckpoint(context);
    expect(() => rollback()).not.toThrow();
  });
});
