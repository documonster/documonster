import { testXformHelper } from "@excel/xlsx/__tests__/xform/test-xform-helper";
import { DatabarExtXform } from "@excel/xlsx/xform/sheet/cf-ext/databar-ext-xform";
import { describe } from "vitest";

const expectations = [
  {
    title: "Default Set",
    create() {
      return new DatabarExtXform();
    },
    preparedModel: {
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ]
    },
    xml: `
      <x14:dataBar>
        <x14:cfvo type="num"><xm:f>5</xm:f></x14:cfvo>
        <x14:cfvo type="num"><xm:f>20</xm:f></x14:cfvo>
      </x14:dataBar>
    `,
    // No lengths: Excel's defaults, 10% and 90%, which it leaves out here as in the classic element.
    parsedModel: {
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: true,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "leftToRight",
      cfvo: [
        { type: "num", value: 5 },
        { type: "num", value: 20 }
      ]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Non Default Set",
    create() {
      return new DatabarExtXform();
    },
    preparedModel: {
      minLength: 5,
      maxLength: 95,
      gradient: false,
      border: true,
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: false,
      axisPosition: "middle",
      borderColor: { argb: "FFFF0000" },
      negativeFillColor: { argb: "FF00FF00" },
      axisColor: { argb: "FF0000FF" },
      direction: "rightToLeft",
      cfvo: [{ type: "autoMin" }, { type: "autoMax" }]
    },
    xml: `
      <x14:dataBar
         minLength="5"
         maxLength="95"
         gradient="0"
         border="1"
         negativeBarColorSameAsPositive="0"
         negativeBarBorderColorSameAsPositive="0"
         axisPosition="middle"
         direction="rightToLeft"
       >
        <x14:cfvo type="autoMin"/>
        <x14:cfvo type="autoMax"/>
        <x14:borderColor rgb="FFFF0000"/>
        <x14:negativeFillColor rgb="FF00FF00"/>
        <x14:axisColor rgb="FF0000FF"/>
      </x14:dataBar>
    `,
    // Excel reads a bar's lengths from the classic element and ignores any here but 0% and 100%.
    get parsedModel() {
      const { minLength: _min, maxLength: _max, ...rest } = this.preparedModel;
      return rest;
    },
    tests: ["render", "parse"]
  },
  {
    title: "Full Length",
    create() {
      return new DatabarExtXform();
    },
    preparedModel: { minLength: 0, maxLength: 100, cfvo: [{ type: "min" }, { type: "max" }] },
    xml: `
      <x14:dataBar minLength="0" maxLength="100">
        <x14:cfvo type="min"/>
        <x14:cfvo type="max"/>
      </x14:dataBar>
    `,
    parsedModel: {
      minLength: 0,
      maxLength: 100,
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: true,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "leftToRight",
      cfvo: [{ type: "min" }, { type: "max" }]
    },
    tests: ["render", "parse"]
  }
];

describe("DatabarExtXform", () => {
  testXformHelper(expectations);
});
