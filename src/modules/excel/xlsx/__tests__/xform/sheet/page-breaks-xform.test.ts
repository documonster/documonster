import { testXformHelper } from "@excel/xlsx/__tests__/xform/test-xform-helper";
import { PageBreaksXform } from "@excel/xlsx/xform/sheet/page-breaks-xform";
import { describe } from "vitest";

const expectations = [
  {
    title: "one page break",
    create() {
      return new PageBreaksXform();
    },
    initialModel: { id: 2, max: 3, min: 1, man: 1 },
    preparedModel: { id: 2, max: 3, min: 1, man: 1 },
    xml: '<brk id="2" max="3" min="1" man="1"/>',
    parsedModel: { id: 2, max: 3, min: 1, man: 1 },
    tests: ["prepare", "render", "renderIn"]
  },
  {
    // `CT_Break`: `id`, `min` and `max` default to 0, `man` to false (#276).
    title: "page break with absent attributes",
    create() {
      return new PageBreaksXform();
    },
    xml: '<brk id="3" man="1"/>',
    parsedModel: { id: 3, max: 0, man: 1 },
    tests: ["parse"]
  },
  {
    title: "page break with no attributes",
    create() {
      return new PageBreaksXform();
    },
    xml: "<brk/>",
    parsedModel: { id: 0, max: 0, man: 0 },
    tests: ["parse"]
  },
  {
    title: "page break whose man is spelled true",
    create() {
      return new PageBreaksXform();
    },
    xml: '<brk id="3" max="1048575" man="true"/>',
    parsedModel: { id: 3, max: 1048575, man: 1 },
    tests: ["parse"]
  },
  {
    // The text is kept in the field; the worksheet reader sets it aside (`sheet-settings-checks`).
    title: "page break with values outside xsd:unsignedInt and xsd:boolean",
    create() {
      return new PageBreaksXform();
    },
    xml: '<brk id="-2" min="x" max="1.5" man="yes" pt="maybe"/>',
    parsedModel: { id: "-2", min: "x", max: "1.5", man: "yes", pt: "maybe" },
    tests: ["parse"]
  },
  {
    title: "pivot table page break",
    create() {
      return new PageBreaksXform();
    },
    initialModel: { id: 4, max: 16383, man: 1, pt: 1 },
    preparedModel: { id: 4, max: 16383, man: 1, pt: 1 },
    xml: '<brk id="4" max="16383" man="1" pt="1"/>',
    parsedModel: { id: 4, max: 16383, man: 1, pt: 1 },
    tests: ["render", "parse"]
  },
  {
    title: "page break whose pt is false",
    create() {
      return new PageBreaksXform();
    },
    xml: '<brk id="4" max="16383" man="1" pt="0"/>',
    parsedModel: { id: 4, max: 16383, man: 1 },
    tests: ["parse"]
  }
];

describe("PageBreaksXform", () => {
  testXformHelper(expectations);
});
