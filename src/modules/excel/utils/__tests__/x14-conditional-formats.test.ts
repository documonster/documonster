/**
 * Where a conditional-formatting rule is written — the classic element, the `x14` extension, or both — and the GUIDs
 * that pair a data bar's halves. Both containers' writers ask `planX14`, so these answers hold for XLSX and XLSB.
 */
import { withKeptAttributes } from "@excel/core/kept-attributes";
import { namesAnotherSheet } from "@excel/utils/sheet-references";
import {
  decideX14Placement,
  mergeConditionalFormattings,
  parseGuid,
  planX14
} from "@excel/utils/x14-conditional-formats";
import { describe, expect, it } from "vitest";

const ID = "{3F2A0C11-0000-4000-8000-0000000000B1}";

describe("decideX14Placement", () => {
  it.each([
    ["Settings!$B$1=1", "x14"],
    ["'My Sheet'!A1>0", "x14"],
    ["Sheet1:Sheet3!A1>0", "x14"],
    ["[1]Sheet1!A1>0", "x14"],
    ["[1]Sheet1!#REF!>0", "x14"],
    ["Other!#REF!>0", "x14"],
    // A reference into a deleted sheet is still a 3D reference.
    ["#REF!A1>0", "x14"],
    ['A1="a!b"', "classic"],
    ['INDIRECT("S!A1")>0', "classic"],
    ["MyName>0", "classic"],
    ["A1>$B$1", "classic"]
  ])("puts an expression %s in %s", (formula, placement) => {
    expect(decideX14Placement({ type: "expression", formulae: [formula] }, namesAnotherSheet)).toBe(
      placement
    );
  });

  it("puts a threshold naming another sheet in x14", () => {
    expect(
      decideX14Placement(
        {
          type: "colorScale",
          cfvo: [{ type: "num", value: "Other!$A$1" }, { type: "max" }]
        },
        namesAnotherSheet
      )
    ).toBe("x14");
  });

  it("puts an icon set Excel 2007 does not have, or one with icons of its own, in x14", () => {
    expect(decideX14Placement({ type: "iconSet", iconSet: "3Stars" }, namesAnotherSheet)).toBe(
      "x14"
    );
    expect(
      decideX14Placement(
        {
          type: "iconSet",
          iconSet: "3Arrows",
          icons: [{ iconSet: "3Stars", iconId: 0 }]
        },
        namesAnotherSheet
      )
    ).toBe("x14");
    expect(
      decideX14Placement({ type: "iconSet", iconSet: "3Arrows", custom: true }, namesAnotherSheet)
    ).toBe("x14");
    expect(decideX14Placement({ type: "iconSet", iconSet: "3Arrows" }, namesAnotherSheet)).toBe(
      "classic"
    );
  });

  it("gives a data bar an x14 half only when it has one or states what only the half holds", () => {
    expect(decideX14Placement({ type: "dataBar" }, namesAnotherSheet)).toBe("classic");
    expect(
      decideX14Placement({ type: "dataBar", gradient: true, minLength: 5 }, namesAnotherSheet)
    ).toBe("classic");
    expect(decideX14Placement({ type: "dataBar", x14Id: ID }, namesAnotherSheet)).toBe("both");
    expect(decideX14Placement({ type: "dataBar", gradient: false }, namesAnotherSheet)).toBe(
      "both"
    );
    expect(decideX14Placement({ type: "dataBar", axisPosition: "none" }, namesAnotherSheet)).toBe(
      "both"
    );
    expect(
      decideX14Placement({ type: "dataBar", minLength: 0, maxLength: 100 }, namesAnotherSheet)
    ).toBe("both");
    expect(
      decideX14Placement(
        { type: "dataBar", cfvo: [{ type: "autoMin" }, { type: "max" }] },
        namesAnotherSheet
      )
    ).toBe("both");
  });

  it("writes any other rule read from x14 back there", () => {
    expect(decideX14Placement({ type: "cellIs", x14Id: ID }, namesAnotherSheet)).toBe("x14");
  });
});

describe("planX14", () => {
  it("renumbers a data bar whose GUID an earlier bar has, and one that is not a GUID", () => {
    const first = { type: "dataBar", x14Id: ID.toLowerCase() };
    const second = { type: "dataBar", x14Id: ID };
    const malformed = { type: "dataBar", x14Id: "{TEST-UUID-1234}" };
    const plan = planX14([{ rules: [first, second, malformed] }], namesAnotherSheet);
    expect(plan.get(first)!.x14Id).toBe(ID);
    expect(plan.get(second)!.x14Id).toBe("{00000000-0001-0000-0000-000000000001}");
    expect(plan.get(malformed)!.x14Id).toBe("{00000000-0001-0000-0000-000000000002}");
  });

  it("keeps a GUID rules of x14 alone share, as Excel keeps it, but not one a data bar pairs with", () => {
    const bar = { type: "dataBar", x14Id: ID };
    const a = { type: "cellIs", x14Id: ID };
    const b = {
      type: "expression",
      formulae: ["S!A1"],
      x14Id: "{11111111-2222-3333-4444-555555555555}"
    };
    const c = {
      type: "expression",
      formulae: ["S!A2"],
      x14Id: "{11111111-2222-3333-4444-555555555555}"
    };
    const plan = planX14([{ rules: [a, b, c] }, { rules: [bar] }], namesAnotherSheet);
    expect(plan.get(bar)!.x14Id).toBe(ID);
    expect(plan.get(a)!.x14Id).not.toBe(ID);
    expect(plan.get(b)!.x14Id).toBe(plan.get(c)!.x14Id);
  });

  it("gives a classic rule no GUID", () => {
    const rule = { type: "expression", formulae: ["A1>0"] };
    expect(planX14([{ rules: [rule] }], namesAnotherSheet).get(rule)).toEqual({
      placement: "classic"
    });
  });
});

describe("parseGuid", () => {
  it("spells a GUID one way, and refuses what is not one and the nil GUID", () => {
    expect(parseGuid("3f2a0c11-0000-4000-8000-0000000000b1")).toBe(ID);
    expect(parseGuid("x14-id")).toBeUndefined();
    expect(parseGuid("{00000000-0000-0000-0000-000000000000}")).toBeUndefined();
  });
});

describe("mergeConditionalFormattings", () => {
  it("keeps a pivot block and a cell block on the same range apart", () => {
    const merged = mergeConditionalFormattings(
      [{ ref: "A1:A3", rules: [{ type: "expression", formulae: ["A1>0"] } as never] }],
      [
        withKeptAttributes(
          {
            ref: "A1:A3",
            rules: [{ type: "expression", priority: 2, formulae: ["S!A1"] } as never]
          },
          "conditionalFormatting",
          { pivot: "1" }
        )
      ]
    )!;
    expect(merged).toHaveLength(2);
  });

  it("takes a data bar's thresholds from its x14 half, which can say autoMin", () => {
    const [block] = mergeConditionalFormattings(
      [
        {
          ref: "A1:A3",
          rules: [{ type: "dataBar", x14Id: ID, cfvo: [{ type: "min" }, { type: "max" }] } as never]
        }
      ],
      [
        {
          ref: "A1:A3",
          rules: [
            {
              type: "dataBar",
              x14Id: ID,
              cfvo: [{ type: "autoMin" }, { type: "autoMax" }]
            } as never
          ]
        }
      ]
    )!;
    expect((block!.rules[0] as { cfvo: unknown }).cfvo).toEqual([
      { type: "autoMin" },
      { type: "autoMax" }
    ]);
  });

  it("pairs one x14 half with each classic bar, and ignores a half with no bar", () => {
    const first = { type: "dataBar", x14Id: ID } as never;
    const [block] = mergeConditionalFormattings(
      [{ ref: "A1:A3", rules: [first] }],
      [
        { ref: "A1:A3", rules: [{ type: "dataBar", x14Id: ID, border: true } as never] },
        { ref: "A1:A3", rules: [{ type: "dataBar", x14Id: ID, border: false } as never] }
      ]
    )!;
    expect((first as { border?: boolean }).border).toBe(true);
    // The second names a bar already paired and has no priority of its own: "MUST be ignored" (MS-XLSX 2.6.27).
    expect(block!.rules).toHaveLength(1);
  });
});
