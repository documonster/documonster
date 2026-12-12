import { ConditionalFormatting, Workbook } from "@excel";
import { MAX_CF_PRIORITY, resolveCfPriorities } from "@excel/utils/cf-priorities";
import { describe, expect, it } from "vitest";

const numbered = (priorities: readonly (number | undefined)[], claimed?: Set<number>) => {
  const rules = priorities.map(priority => ({ priority }));
  const resolved = resolveCfPriorities(rules, claimed);
  return rules.map(rule => resolved.get(rule));
};

describe("resolveCfPriorities", () => {
  it("keeps stated priorities that are unique", () => {
    expect(numbered([3, 1, 7])).toEqual([3, 1, 7]);
  });

  it("separates tied rules without moving either ahead of a rule that came first", () => {
    // `5, 1, 2` here would put the second rule ahead of the third, whose 1 says it comes first.
    expect(numbered([5, 5, 1])).toEqual([5, 6, 1]);
    expect(numbered([1, 1, 2])).toEqual([1, 2, 3]);
  });

  it("puts a rule with no priority after every rule with one, in the sheet's order", () => {
    expect(numbered([undefined, 3, undefined, 0])).toEqual([4, 3, 5, 6]);
  });

  it("numbers afresh from 1, in the same order, rather than run past the largest priority", () => {
    // A signed 32-bit `iPri`: one past the top was written as -2147483648, which reads as the highest priority.
    expect(numbered([MAX_CF_PRIORITY, undefined])).toEqual([1, 2]);
    expect(numbered([MAX_CF_PRIORITY, 3])).toEqual([MAX_CF_PRIORITY, 3]);
    expect(numbered([MAX_CF_PRIORITY + 1, 1])).toEqual([2, 1]);
  });

  it("skips numbers claimed elsewhere in the workbook, keeping the order", () => {
    expect(numbered([1, 2], new Set([1, 2]))).toEqual([3, 4]);
  });
});

describe("conditional-format priorities through a save", () => {
  it.each(["xlsx", "xlsb"] as const)("evaluate rules in the same order in %s", async format => {
    const workbook = Workbook.create();
    const ws = Workbook.addWorksheet(workbook, "S");
    for (const [ref, priority] of [
      ["A1", 5],
      ["B1", 5],
      ["C1", 1],
      ["D1", undefined]
    ] as const) {
      ConditionalFormatting.add(ws, {
        ref,
        rules: [{ type: "expression", formulae: ["TRUE"], priority } as never]
      });
    }
    const back = await Workbook.read(await Workbook.toBuffer(workbook, { format }));
    const priorities = Object.fromEntries(
      ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!).map(block => [
        block.ref,
        block.rules[0]!.priority
      ])
    );
    expect(priorities).toEqual({ A1: 5, B1: 6, C1: 1, D1: 7 });
  });
});

describe("a priority past the largest the formats hold", () => {
  it("is refused when stated through the API", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    expect(() =>
      ConditionalFormatting.add(ws, {
        ref: "A1",
        rules: [{ type: "expression", formulae: ["TRUE"], priority: MAX_CF_PRIORITY + 1 } as never]
      })
    ).toThrow(/priority/);
  });

  it.each(["xlsx", "xlsb"] as const)(
    "cannot overflow in %s when a rule after it has none",
    async format => {
      const workbook = Workbook.create();
      const ws = Workbook.addWorksheet(workbook, "S");
      ConditionalFormatting.add(ws, {
        ref: "A1:A2",
        rules: [
          { type: "expression", formulae: ["A1>0"], priority: MAX_CF_PRIORITY },
          { type: "expression", formulae: ["A1>1"] }
        ] as never
      });
      const back = await Workbook.read(await Workbook.toBuffer(workbook, { format }));
      expect(
        ConditionalFormatting.list(Workbook.getWorksheet(back, "S")!)[0]!.rules.map(
          rule => rule.priority
        )
      ).toEqual([1, 2]);
    }
  );
});
