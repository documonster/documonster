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
    // A bar that says nothing is written as Excel creates one: negative bars in red, an automatic axis in black —
    // each colour there exactly when the settings call for it.
    xml: `
      <x14:dataBar>
        <x14:cfvo type="num"><xm:f>5</xm:f></x14:cfvo>
        <x14:cfvo type="num"><xm:f>20</xm:f></x14:cfvo>
        <x14:negativeFillColor rgb="FFFF0000"/>
        <x14:axisColor rgb="FF000000"/>
      </x14:dataBar>
    `,
    // No lengths: Excel's defaults, 10% and 90%, which it leaves out here as in the classic element.
    parsedModel: {
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      negativeFillColor: { argb: "FFFF0000" },
      axisColor: { argb: "FF000000" },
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
         negativeBarBorderColorSameAsPositive="0"
         axisPosition="middle"
         direction="rightToLeft"
       >
        <x14:cfvo type="autoMin"/>
        <x14:cfvo type="autoMax"/>
        <x14:borderColor rgb="FFFF0000"/>
        <x14:negativeFillColor rgb="FF00FF00"/>
        <x14:negativeBorderColor rgb="FFFF0000"/>
        <x14:axisColor rgb="FF0000FF"/>
      </x14:dataBar>
    `,
    // Excel reads a bar's lengths from the classic element and ignores any here but 0% and 100%. The negative border
    // has a colour of its own and none was given: Excel's red.
    get parsedModel() {
      const { minLength: _min, maxLength: _max, ...rest } = this.preparedModel;
      return { ...rest, negativeBorderColor: { argb: "FFFF0000" } };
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
        <x14:negativeFillColor rgb="FFFF0000"/>
        <x14:axisColor rgb="FF000000"/>
      </x14:dataBar>
    `,
    parsedModel: {
      minLength: 0,
      maxLength: 100,
      negativeFillColor: { argb: "FFFF0000" },
      axisColor: { argb: "FF000000" },
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      cfvo: [{ type: "min" }, { type: "max" }]
    },
    tests: ["render", "parse"]
  },
  {
    title: "Schema defaults",
    create() {
      return new DatabarExtXform();
    },
    // What Excel writes for a bar it creates: no attribute for the negative colour, which is then its own, and no
    // direction, which then follows the sheet. Both were read as their opposites.
    xml: `
      <x14:dataBar minLength="0" maxLength="100">
        <x14:cfvo type="min"/>
        <x14:cfvo type="max"/>
        <x14:negativeFillColor rgb="FFFF0000"/>
        <x14:axisColor rgb="FF000000"/>
      </x14:dataBar>
    `,
    parsedModel: {
      minLength: 0,
      maxLength: 100,
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      negativeFillColor: { argb: "FFFF0000" },
      axisColor: { argb: "FF000000" },
      cfvo: [{ type: "min" }, { type: "max" }]
    },
    tests: ["parse"]
  },
  {
    title: "Stated where the schema's defaults differ from the old ones",
    create() {
      return new DatabarExtXform();
    },
    // `true` and `leftToRight` were compared against defaults of `true` and `leftToRight` and left out — so Excel,
    // whose defaults are `false` and `context`, read them as their opposites.
    preparedModel: {
      negativeBarColorSameAsPositive: true,
      direction: "leftToRight",
      axisPosition: "auto",
      cfvo: [{ type: "min" }, { type: "max" }]
    },
    xml: `
      <x14:dataBar negativeBarColorSameAsPositive="1" direction="leftToRight">
        <x14:cfvo type="min"/>
        <x14:cfvo type="max"/>
        <x14:axisColor rgb="FF000000"/>
      </x14:dataBar>
    `,
    tests: ["render"]
  },
  {
    title: "Automatic axis, the file's spelling",
    create() {
      return new DatabarExtXform();
    },
    xml: `
      <x14:dataBar axisPosition="automatic" negativeBarColorSameAsPositive="1">
        <x14:cfvo type="min"/>
        <x14:cfvo type="max"/>
        <x14:fillColor rgb="FF638EC6"/>
      </x14:dataBar>
    `,
    // `fillColor` is the positive colour, which a bar of its own states here.
    parsedModel: {
      border: false,
      gradient: true,
      negativeBarColorSameAsPositive: true,
      negativeBarBorderColorSameAsPositive: true,
      axisPosition: "auto",
      direction: "context",
      color: { argb: "FF638EC6" },
      cfvo: [{ type: "min" }, { type: "max" }]
    },
    tests: ["parse"]
  }
];

describe("DatabarExtXform", () => {
  testXformHelper(expectations);
});
