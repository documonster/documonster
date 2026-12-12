import { testXformHelper } from "@excel/xlsx/__tests__/xform/test-xform-helper";
import { CfRuleExtXform } from "@excel/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform";
import { describe } from "vitest";

const expectations = [
  {
    title: "Icon Set",
    create() {
      return new CfRuleExtXform();
    },
    preparedModel: {
      type: "iconSet",
      priority: 1,
      x14Id: "x14-id",
      iconSet: "3Triangles",
      cfvo: [
        { type: "percent", value: 0 },
        { type: "percent", value: 33 },
        { type: "percent", value: 67 }
      ]
    },
    xml: `
      <x14:cfRule type="iconSet" priority="1" id="x14-id">
        <x14:iconSet iconSet="3Triangles">
          <x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>
          <x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>
          <x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>
        </x14:iconSet>
      </x14:cfRule>
    `,
    parsedModel: {
      type: "iconSet",
      priority: 1,
      x14Id: "x14-id",
      iconSet: "3Triangles",
      reverse: false,
      showValue: true,
      cfvo: [
        { type: "percent", value: 0 },
        { type: "percent", value: 33 },
        { type: "percent", value: 67 }
      ]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Databar",
    create() {
      return new CfRuleExtXform();
    },
    preparedModel: {
      type: "dataBar",
      x14Id: "x14-id",
      minLength: 0,
      maxLength: 100,
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ]
    },
    xml: `
      <x14:cfRule type="dataBar" id="x14-id">
        <x14:dataBar minLength="0" maxLength="100">
          <x14:cfvo type="num"><xm:f>5</xm:f></x14:cfvo>
          <x14:cfvo type="num"><xm:f>20</xm:f></x14:cfvo>
          <x14:negativeFillColor rgb="FFFF0000"/>
          <x14:axisColor rgb="FF000000"/>
        </x14:dataBar>
      </x14:cfRule>
    `,
    parsedModel: {
      type: "dataBar",
      x14Id: "x14-id",
      minLength: 0,
      maxLength: 100,
      border: false,
      gradient: true,
      negativeFillColor: { argb: "FFFF0000" },
      axisColor: { argb: "FF000000" },
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Data bar of its own",
    create() {
      return new CfRuleExtXform();
    },
    // A rule with a priority here has no classic half: its lengths, its value display and its positive colour are
    // these. The lengths were dropped unless 0% and 100%, and the colour and `showValue` were not read.
    xml: `
      <x14:cfRule type="dataBar" priority="1" id="x14-id">
        <x14:dataBar minLength="5" maxLength="95" showValue="0" negativeBarColorSameAsPositive="1">
          <x14:cfvo type="formula"><xm:f>Sheet2!$A$1</xm:f></x14:cfvo>
          <x14:cfvo type="max"/>
          <x14:fillColor rgb="FF638EC6"/>
          <x14:axisColor rgb="FF000000"/>
        </x14:dataBar>
      </x14:cfRule>
    `,
    parsedModel: {
      type: "dataBar",
      priority: 1,
      x14Id: "x14-id",
      minLength: 5,
      maxLength: 95,
      showValue: false,
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: true,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      color: { argb: "FF638EC6" },
      axisColor: { argb: "FF000000" },
      cfvo: [{ type: "formula", value: "Sheet2!$A$1" }, { type: "max" }]
    },
    tests: ["parse"]
  },
  {
    title: "Expression referring to another sheet",
    create() {
      return new CfRuleExtXform();
    },
    preparedModel: {
      type: "expression",
      priority: 2,
      x14Id: "x14-id",
      formulae: ['Settings!$B$1="Intermodal"'],
      style: { fill: { type: "pattern", bgColor: { argb: "FFFF0000" } } },
      x14Dxf: { fill: { type: "pattern", bgColor: { argb: "FFFF0000" } } }
    },
    xml: `
      <x14:cfRule type="expression" priority="2" id="x14-id">
        <xm:f>Settings!$B$1="Intermodal"</xm:f>
        <x14:dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></x14:dxf>
      </x14:cfRule>
    `,
    parsedModel: {
      type: "expression",
      priority: 2,
      x14Id: "x14-id",
      formulae: ['Settings!$B$1="Intermodal"'],
      style: { fill: { type: "pattern", bgColor: { argb: "FFFF0000" } } }
    },
    tests: ["render", "parse"]
  },
  {
    title: "Text rule",
    create() {
      return new CfRuleExtXform();
    },
    preparedModel: {
      type: "notContainsText",
      operator: "notContains",
      text: "Monday",
      priority: 1,
      x14Id: "x14-id",
      ref: "A2:A4"
    },
    xml: `
      <x14:cfRule type="notContainsText" priority="1" operator="notContains" text="Monday" id="x14-id">
        <xm:f>ISERROR(SEARCH("Monday",A2))</xm:f>
      </x14:cfRule>
    `,
    parsedModel: {
      type: "notContainsText",
      operator: "notContains",
      text: "Monday",
      priority: 1,
      x14Id: "x14-id",
      formulae: ['ISERROR(SEARCH("Monday",A2))']
    },
    tests: ["render", "parse"]
  }
];

describe("CfRuleExtXform", () => {
  testXformHelper(expectations);
});
