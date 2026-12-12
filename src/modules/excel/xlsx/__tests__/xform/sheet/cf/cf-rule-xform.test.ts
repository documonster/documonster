import { extractAll } from "@archive/unzip/extract";
import { requireEntryText } from "@excel/__tests__/helpers/zip-text";
import { ConditionalFormatting, Workbook } from "@excel/index";
import { testXformHelper } from "@excel/xlsx/__tests__/xform/test-xform-helper";
import { CfRuleXform } from "@excel/xlsx/xform/sheet/cf/cf-rule-xform";
import { describe, expect, it } from "vitest";

const expectations = [
  {
    title: "Expression",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "expression",
      dxfId: 1,
      priority: 1,
      formulae: ["ROW()"]
    },
    xml: `
      <cfRule type="expression" dxfId="1" priority="1">
        <formula>ROW()</formula>
      </cfRule>
    `,
    parsedModel: {
      type: "expression",
      dxfId: 1,
      priority: 1,
      formulae: ["ROW()"]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Cell Is",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "cellIs",
      dxfId: 1,
      priority: 1,
      operator: "greaterThan",
      formulae: ["1"]
    },
    xml: `
      <cfRule type="cellIs" dxfId="1" priority="1" operator="greaterThan">
        <formula>1</formula>
      </cfRule>
    `,
    parsedModel: {
      type: "cellIs",
      dxfId: 1,
      priority: 1,
      operator: "greaterThan",
      formulae: ["1"]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Top 10",
    create() {
      return new CfRuleXform();
    },
    preparedModel: { type: "top10", dxfId: 1, priority: 1, rank: 10 },
    xml: '<cfRule type="top10" dxfId="1" priority="1" rank="10" />',
    parsedModel: { type: "top10", dxfId: 1, priority: 1, rank: 10 },
    tests: ["render", "parse"]
  },
  {
    title: "Top 10%",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "top10",
      dxfId: 1,
      priority: 1,
      rank: 10,
      percent: true
    },
    xml: '<cfRule type="top10" dxfId="1" priority="1" rank="10" percent="1" />',
    parsedModel: {
      type: "top10",
      dxfId: 1,
      priority: 1,
      rank: 10,
      percent: true
    },
    tests: ["render", "parse"]
  },
  {
    title: "Bottom 10",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "top10",
      dxfId: 1,
      priority: 1,
      rank: 10,
      bottom: true
    },
    xml: '<cfRule type="top10" dxfId="1" priority="1" rank="10" bottom="1" />',
    parsedModel: { type: "top10", dxfId: 1, priority: 1, rank: 10, bottom: true },
    tests: ["render", "parse"]
  },
  {
    title: "Above Average",
    create() {
      return new CfRuleXform();
    },
    preparedModel: { type: "aboveAverage", dxfId: 1, priority: 1 },
    xml: '<cfRule type="aboveAverage" dxfId="1" priority="1" />',
    parsedModel: { type: "aboveAverage", dxfId: 1, priority: 1 },
    tests: ["render", "parse"]
  },
  {
    title: "Below Average",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "aboveAverage",
      dxfId: 1,
      priority: 1,
      aboveAverage: false
    },
    xml: '<cfRule type="aboveAverage" dxfId="1" priority="1" aboveAverage="0" />',
    parsedModel: {
      type: "aboveAverage",
      dxfId: 1,
      priority: 1,
      aboveAverage: false
    },
    tests: ["render", "parse"]
  },
  {
    title: "Colour Scale",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "colorScale",
      priority: 1,
      cfvo: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }],
      color: [{ argb: "FFFF0000" }, { argb: "FF00FF00" }, { argb: "FF0000FF" }]
    },
    xml: `
      <cfRule type="colorScale" priority="1">
        <colorScale>
          <cfvo type="min" />
          <cfvo type="percentile" val="50" />
          <cfvo type="max" />
          <color rgb="FFFF0000" />
          <color rgb="FF00FF00" />
          <color rgb="FF0000FF" />
        </colorScale>
      </cfRule>
    `,
    get parsedModel() {
      return this.preparedModel;
    },
    tests: ["render", "parse"]
  },
  {
    title: "Icon Set",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "iconSet",
      iconSet: "4Arrows",
      priority: 1,
      cfvo: [
        { type: "percent", value: 0 },
        { type: "percent", value: 25 },
        { type: "percent", value: 50 },
        { type: "percent", value: 75 }
      ]
    },
    xml: `
      <cfRule type="iconSet" priority="1">
        <iconSet iconSet="4Arrows">
          <cfvo type="percent" val="0"/>
          <cfvo type="percent" val="25"/>
          <cfvo type="percent" val="50"/>
          <cfvo type="percent" val="75"/>
        </iconSet>
      </cfRule>
    `,
    get parsedModel() {
      return this.preparedModel;
    },
    tests: ["render", "parse"]
  },
  {
    title: "Data Bar",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "dataBar",
      priority: 1,
      x14Id: "{TEST-UUID-1234}",
      cfvo: [{ type: "min" }, { type: "max" }],
      color: { argb: "FF638EC6" }
    },
    xml: `
      <cfRule type="dataBar" priority="1">
        <dataBar>
          <cfvo type="min"/>
          <cfvo type="max"/>
          <color rgb="FF638EC6"/>
        </dataBar>
        <extLst>
          <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
            <x14:id>{TEST-UUID-1234}</x14:id>
          </ext>
        </extLst>
      </cfRule>
    `,
    parsedModel: {
      type: "dataBar",
      priority: 1,
      x14Id: "{TEST-UUID-1234}",
      cfvo: [{ type: "min" }, { type: "max" }],
      color: { argb: "FF638EC6" }
    },
    tests: ["render", "parse"]
  },
  {
    title: "Data Bar with custom values",
    create() {
      return new CfRuleXform();
    },
    preparedModel: {
      type: "dataBar",
      priority: 1,
      x14Id: "{TEST-UUID-5678}",
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ],
      color: { argb: "FFFF0000" }
    },
    xml: `
      <cfRule type="dataBar" priority="1">
        <dataBar>
          <cfvo type="num" val="5"/>
          <cfvo type="num" val="20"/>
          <color rgb="FFFF0000"/>
        </dataBar>
        <extLst>
          <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
            <x14:id>{TEST-UUID-5678}</x14:id>
          </ext>
        </extLst>
      </cfRule>
    `,
    parsedModel: {
      type: "dataBar",
      priority: 1,
      x14Id: "{TEST-UUID-5678}",
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ],
      color: { argb: "FFFF0000" }
    },
    tests: ["render", "parse"]
  }
];

describe("CfRuleXform", () => {
  testXformHelper(expectations);
});

// What Excel 16 writes for a data bar: lengths and `showValue` on the classic element, the lengths repeated in `x14`
// (where a 0–100% bar is stated alone); it ignores any other `x14` lengths when it reads.
describe("data bar lengths and showValue through a workbook", () => {
  it.each([
    [
      { minLength: 5, maxLength: 80, showValue: false },
      '<dataBar minLength="5" maxLength="80" showValue="0">',
      // Nothing only the `x14` half can say: no half.
      undefined,
      [5, 80, false]
    ],
    [{}, "<dataBar>", undefined, [undefined, undefined, undefined]],
    [
      { minLength: 0, maxLength: 100 },
      "<dataBar>",
      '<x14:dataBar minLength="0" maxLength="100">',
      [0, 100, undefined]
    ]
  ])("%j", async (extra, classic, x14, expected) => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    ConditionalFormatting.add(ws, {
      ref: "A1:A5",
      rules: [
        {
          type: "dataBar",
          priority: 1,
          cfvo: [{ type: "min" }, { type: "max" }],
          ...extra
        } as never
      ]
    });
    const bytes = await Workbook.toBuffer(wb);
    const xml = requireEntryText(await extractAll(bytes), "xl/worksheets/sheet1.xml");
    expect(xml.match(/<dataBar[^>]*>/)?.[0]).toBe(classic);
    expect(xml.match(/<x14:dataBar[^>]*>/)?.[0]).toBe(x14);
    const back = Workbook.getWorksheet(await Workbook.read(bytes), "S")!;
    const rule = ConditionalFormatting.list(back)[0]!.rules[0] as unknown as Record<
      string,
      unknown
    >;
    expect([rule.minLength, rule.maxLength, rule.showValue]).toEqual(expected);
  });
});
