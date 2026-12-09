import { testXformHelper } from "@excel/xlsx/__tests__/xform/test-xform-helper";
import { ColorsXform } from "@excel/xlsx/xform/style/colors-xform";
import { describe } from "vitest";

const expectations = [
  {
    title: "Palette and recent colours",
    create: () => new ColorsXform(),
    preparedModel: {
      indexed: ["FF000000", "FFFFFFFF", "FF00B050"],
      mru: [{ argb: "FF00B050" }, { theme: 4, tint: 0.5 }, {}]
    },
    xml: '<colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="FFFFFFFF"/><rgbColor rgb="FF00B050"/></indexedColors><mruColors><color rgb="FF00B050"/><color theme="4" tint="0.5"/><color auto="1"/></mruColors></colors>',
    get parsedModel() {
      return this.preparedModel;
    },
    tests: ["render", "renderIn", "parse"]
  },
  {
    title: "Palette only",
    create: () => new ColorsXform(),
    preparedModel: { indexed: ["FF000000"] },
    xml: '<colors><indexedColors><rgbColor rgb="FF000000"/></indexedColors></colors>',
    get parsedModel() {
      return this.preparedModel;
    },
    tests: ["render", "renderIn", "parse"]
  },
  {
    // An entry without `rgb` keeps its place, so the entries after it keep their index.
    title: "Palette entry without a colour",
    create: () => new ColorsXform(),
    preparedModel: { indexed: ["FF000000", "FFFFFFFF", "FFFF0000"] },
    xml: '<colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor/><rgbColor rgb="FFFF0000"/></indexedColors></colors>',
    get parsedModel() {
      return this.preparedModel;
    },
    tests: ["parse"]
  }
];

describe("ColorsXform", () => {
  testXformHelper(expectations);
});
