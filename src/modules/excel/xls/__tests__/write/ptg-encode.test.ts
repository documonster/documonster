import { ExcelUnsupportedFeatureError } from "@excel/errors";
import {
  encodeBiff8Formula,
  parseBiff8Formula,
  transcodeRgce,
  type Biff8FormulaContext
} from "@excel/xls/formula/ptg-encode";
import { describe, expect, it } from "vitest";

/** Two sheets, `Tiers` and a macro name for IFERROR, and EOMONTH as add-in function 1 behind them. */
function context(): Biff8FormulaContext {
  return {
    ptg: {
      sheetNames: ["Form", "Lists"],
      externSheets: [
        { first: 0, last: 0 },
        { first: 1, last: 1 },
        { first: -2, last: -2, supportingLink: 1 }
      ],
      supportingLinks: [{ kind: "self" }, { kind: "addin", names: ["EOMONTH"] }],
      definedNames: ["Tiers", "_xlfn.IFERROR", "_xlfn.EOMONTH"],
      definedNameScopes: [undefined, undefined, undefined],
      sheetIndex: 0
    },
    addins: new Map([[3, { ixti: 2, index: 1 }]])
  };
}

function hex(text: string, role?: "name" | "list"): string {
  const { rgce } = encodeBiff8Formula(text, context(), "test", role);
  return [...rgce].map(byte => byte.toString(16).padStart(2, "0")).join(" ");
}

describe("BIFF8 formula encoding", () => {
  it("narrows references to a 16-bit row and an 8-bit column, keeping the relative flags", () => {
    expect(hex("A1+B1")).toBe("44 00 00 00 c0 44 00 00 01 c0 03");
    expect(hex("$C$5*2")).toBe("44 04 00 02 00 1e 02 00 05");
    expect(hex("IV65536")).toBe("44 ff ff ff c0");
  });

  it("writes a one-argument SUM over an area as PtgAttrSum", () => {
    expect(hex("SUM(A1:B2)")).toBe("25 00 00 01 00 00 c0 01 c0 19 10 00 00");
  });

  it("keeps a whole column whole: rows 0 to 65,535", () => {
    expect(hex("SUM(A:A)")).toBe("25 00 00 ff ff 00 40 00 40 19 10 00 00");
    expect(hex("SUM(1:1)")).toBe("25 00 00 00 00 00 80 ff 80 19 10 00 00");
  });

  it("references another sheet through its ExternSheet entry", () => {
    expect(hex("Lists!$A$1")).toBe("5a 01 00 00 00 00 00");
    expect(hex("SUM(Lists!B1:B3)")).toBe("3b 01 00 00 00 02 00 01 c0 01 c0 19 10 00 00");
  });

  it("stores a string literal with an 8-bit count and an option byte", () => {
    expect(hex('"abc"')).toBe("17 03 00 61 62 63");
    expect(hex('"中"')).toBe("17 01 01 2d 4e");
  });

  it("names a defined name by its one-based index, with two reserved bytes", () => {
    expect(hex("Tiers", "list")).toBe("23 01 00 00 00");
    expect(hex("SUM(Tiers)")).toBe("23 01 00 00 00 19 10 00 00");
  });

  it("re-measures IF's jumps when a branch narrows", () => {
    // `B1` shrinks from seven bytes to five; the jumps must shrink with it.
    const { rgce } = encodeBiff8Formula('IF(A1,B1,"no")', context(), "test");
    const view = new DataView(rgce.buffer);
    // A1, then PtgAttrIf.
    expect([...rgce.subarray(0, 6)]).toEqual([0x44, 0, 0, 0, 0xc0, 0x19]);
    expect(rgce[6]).toBe(0x02);
    const ifEnd = 9;
    const falseBranch = ifEnd + view.getUint16(7, true);
    // The false branch is the string literal.
    expect(rgce[falseBranch]).toBe(0x17);
    // The true branch is B1 followed by PtgAttrGoto.
    expect([...rgce.subarray(ifEnd, ifEnd + 5)]).toEqual([0x24, 0, 0, 1, 0xc0]);
    expect([rgce[ifEnd + 5], rgce[ifEnd + 6]]).toEqual([0x19, 0x08]);
    // Every goto lands one byte before the end of the IF's PtgFuncVar, which ends the stream.
    const gotoEnd = ifEnd + 9;
    expect(gotoEnd + view.getUint16(ifEnd + 7, true)).toBe(rgce.length - 1);
    expect([...rgce.subarray(rgce.length - 4)]).toEqual([0x42, 0x03, 0x01, 0x00]);
  });

  it("re-measures CHOOSE's jump table", () => {
    const { rgce } = encodeBiff8Formula("CHOOSE(A1,B1,C1)", context(), "test");
    const view = new DataView(rgce.buffer);
    expect([rgce[5], rgce[6]]).toEqual([0x19, 0x04]);
    const count = view.getUint16(7, true);
    expect(count).toBe(2);
    const table = 9;
    // Each entry points at its branch: a five-byte reference, then a goto.
    expect(rgce[table + view.getUint16(table, true)]).toBe(0x24);
    expect(rgce[table + view.getUint16(table + 2, true)]).toBe(0x24);
    expect(view.getUint16(table + 2, true) - view.getUint16(table, true)).toBe(5 + 4);
  });

  it("re-measures a PtgMemFunc around a union", () => {
    const { rgce } = encodeBiff8Formula("SUM((A1:B2,Lists!C3:D4))", context(), "test");
    const mem = rgce.indexOf(0x29);
    expect(mem).toBe(0);
    const cce = rgce[1]! | (rgce[2]! << 8);
    // The subexpression: an area, a 3D area and the union operator.
    expect(cce).toBe(9 + 11 + 1);
    expect(rgce[3 + cce - 1]).toBe(0x10);
  });

  it("calls an Analysis ToolPak function through PtgNameX into the add-in book", () => {
    const plan = parseBiff8Formula("EOMONTH(A1,0)");
    expect(plan.addinNames).toEqual(["EOMONTH"]);
    expect(plan.macroNames).toEqual([]);
    // An add-in function's arguments are references: it is handed what it is given, as a user-defined function is.
    expect(hex("EOMONTH(A1,0)")).toBe("39 02 00 01 00 00 00 24 00 00 00 c0 1e 00 00 42 03 ff 00");
  });

  it("calls a function BIFF8 has no id for through a hidden _xlfn. macro name", () => {
    const plan = parseBiff8Formula("IFERROR(1/0,-1)");
    expect(plan.macroNames).toEqual(["_xlfn.IFERROR"]);
    const text = hex("IFERROR(1/0,-1)");
    expect(text.startsWith("23 02 00 00 00")).toBe(true);
    expect(text.endsWith("42 03 ff 00")).toBe(true);
  });

  it("encodes an array constant's values in BIFF8's layout", () => {
    const { rgce, extra } = encodeBiff8Formula("SUM({1,2;3,4})", context(), "test");
    expect(rgce[0]! & 0x1f).toBe(0x00);
    expect(rgce.length).toBe(8 + 4);
    // Columns − 1, rows − 1, then four SerNum.
    expect([...extra.subarray(0, 3)]).toEqual([1, 1, 0]);
    expect(extra.length).toBe(3 + 4 * 9);
    expect(extra[3]).toBe(0x01);
  });

  it("refuses what BIFF8 cannot express, naming it", () => {
    const refusal = (text: string): string => {
      try {
        encodeBiff8Formula(text, context(), "test");
      } catch (error) {
        expect(error).toBeInstanceOf(ExcelUnsupportedFeatureError);
        return (error as ExcelUnsupportedFeatureError).reason ?? "";
      }
      return "accepted";
    };
    expect(refusal("A65537")).toMatch(/row 65537/);
    expect(refusal("IW1")).toMatch(/column 257/);
    expect(refusal(`"${"x".repeat(256)}"`)).toMatch(/255 characters/);
    expect(refusal("XLOOKUP(1,A:A,B:B)")).toMatch(/_xlfn\.XLOOKUP/);
  });

  it("refuses a structured reference token outright", () => {
    expect(() =>
      transcodeRgce(
        Uint8Array.of(0x18, 0x19, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0),
        new Uint8Array(0),
        new Map(),
        "test"
      )
    ).toThrow(/structured reference/);
  });
});
