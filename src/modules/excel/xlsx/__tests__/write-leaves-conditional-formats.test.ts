/**
 * Writing a workbook leaves its conditional formats as they were. The serialiser stamps working fields onto each rule
 * it writes — a priority, a `dxfId`, an `x14Id`, the block's `ref`, an inline format — and it used to stamp them onto
 * the workbook's own rules, which `ConditionalFormatting.list` hands out: after one write, every rule carried them.
 */
import { Cell, ConditionalFormatting, Stream, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

const RULES = [
  {
    type: "expression" as const,
    formulae: ["A1>1"],
    style: {
      fill: { type: "pattern" as const, pattern: "solid" as const, bgColor: { argb: "FFFF0000" } }
    }
  },
  { type: "dataBar" as const, cfvo: [{ type: "min" as const }, { type: "max" as const }] },
  {
    type: "iconSet" as const,
    iconSet: "3Triangles" as const,
    cfvo: [
      { type: "percent" as const, value: 0 },
      { type: "percent" as const, value: 33 },
      { type: "percent" as const, value: 67 }
    ]
  }
];

function snapshot(value: unknown): unknown {
  return JSON.parse(JSON.stringify(value));
}

describe("writing a workbook", () => {
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "leaves the conditional formats as they were (%s)",
    async format => {
      const workbook = Workbook.create();
      const ws = Workbook.addWorksheet(workbook, "S");
      Cell.setValue(ws, "A1", 2);
      ConditionalFormatting.add(ws, { ref: "A1:A3", rules: structuredClone(RULES) as never });
      const before = snapshot(ConditionalFormatting.list(ws));

      await Workbook.toBuffer(workbook, { format, unsupported: "ignore" });
      expect(snapshot(ConditionalFormatting.list(ws))).toEqual(before);
      // A second write is the same file as the first: nothing the first left behind steers it.
      if (format === "xlsx") {
        const first = await Workbook.toBuffer(workbook);
        const second = await Workbook.toBuffer(workbook);
        expect(second).toEqual(first);
      }
    }
  );

  it("leaves a rule read from a file as it was read", async () => {
    const source = Workbook.create();
    ConditionalFormatting.add(Workbook.addWorksheet(source, "S"), {
      ref: "A1:A3",
      rules: structuredClone(RULES) as never
    });
    const workbook = await Workbook.read(await Workbook.toBuffer(source));
    const ws = Workbook.getWorksheet(workbook, "S")!;
    const before = snapshot(ConditionalFormatting.list(ws));
    await Workbook.toBuffer(workbook);
    expect(snapshot(ConditionalFormatting.list(ws))).toEqual(before);
  });

  it("leaves a streaming writer's rules as they were given", async () => {
    const writer = new Stream.WorkbookWriter({});
    const ws = Workbook.addWorksheet(writer, "S");
    const rules = structuredClone(RULES);
    ConditionalFormatting.add(ws, { ref: "A1:A3", rules: rules as never });
    const before = snapshot(rules);
    await writer.toBuffer();
    expect(snapshot(rules)).toEqual(before);
  });
});
