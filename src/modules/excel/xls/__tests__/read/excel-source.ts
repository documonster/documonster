import { encodePng } from "@archive/png";
/**
 * The workbooks the `excel-*.xls` fixtures were saved from by Microsoft Excel — built here rather than committed, so a
 * test can compare what the XLS reader gives for Excel's file with what this library reads from the source XLSX. See
 * `data/README.md`.
 */
import {
  Cell,
  ConditionalFormatting,
  DataValidation,
  DefinedNames,
  Image,
  Workbook,
  Worksheet
} from "@excel/index";
import { buildFeaturesWorkbook } from "@excel/xls/__tests__/read/features-source";

/** A 1×1 red PNG. */
const TINY_PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=="
  ),
  character => character.charCodeAt(0)
);

/** The features workbook, plus what only Excel writes back: conditional formats, a filter, protection, functions. */
export async function buildExcelWorkbook(): Promise<ReturnType<typeof Workbook.create>> {
  const wb = buildFeaturesWorkbook();
  const ws = Workbook.getWorksheet(wb, "Data")!;
  Cell.setValue(ws, "A24", { formula: "IFERROR(1/0,-1)", result: -1 } as never);
  Cell.setValue(ws, "B24", {
    formula: 'SUMIFS(A5:A10,A5:A10,">6")',
    result: 34
  } as never);
  Cell.setValue(ws, "C24", { formula: "EOMONTH(F1,1)", result: 45351 } as never);
  Cell.setValue(ws, "D24", { formula: "Rate*100", result: 20 } as never);
  Cell.setValue(ws, "E24", { formula: "SUM(Other!A1:A2)", result: 3 } as never);
  Cell.setValue(ws, "A25", {
    richText: [
      { text: "rich ", font: { bold: true, color: { argb: "FF00B050" } } },
      { text: "text", font: { italic: true, color: { theme: 4 } } }
    ]
  } as never);
  Cell.setStyle(ws, "B25", {
    fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FF123456" } },
    font: { color: { theme: 1 } }
  } as never);
  Cell.setValue(ws, "B25", "custom fill");
  Cell.setNote(ws, "C25", { texts: [{ text: "Bold note", font: { bold: true } }] } as never);
  ConditionalFormatting.add(ws, {
    ref: "A5:A10",
    rules: [
      {
        type: "cellIs",
        operator: "greaterThan",
        formulae: ["7"],
        priority: 1,
        style: {
          font: { bold: true, color: { argb: "FFFF0000" } },
          fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFFF00" } }
        }
      },
      {
        type: "expression",
        formulae: ["MOD(A5,2)=0"],
        priority: 2,
        style: { font: { italic: true } }
      }
    ]
  } as never);
  ConditionalFormatting.add(ws, {
    ref: "B5:B10",
    rules: [
      {
        type: "colorScale",
        priority: 3,
        cfvo: [{ type: "min" }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
      }
    ]
  } as never);
  ConditionalFormatting.add(ws, {
    ref: "C5:C10",
    rules: [
      {
        type: "dataBar",
        priority: 4,
        cfvo: [{ type: "min" }, { type: "max" }],
        color: { argb: "FF638EC6" }
      }
    ]
  } as never);
  const filtered = Workbook.addWorksheet(wb, "Filtered");
  Cell.setValue(filtered, "A1", "Name");
  Cell.setValue(filtered, "B1", "Qty");
  ["a", "b", "c"].forEach((name, index) => {
    Cell.setValue(filtered, `A${index + 2}`, name);
    Cell.setValue(filtered, `B${index + 2}`, index * 5);
  });
  Worksheet.setAutoFilter(filtered, "A1:B4");
  await Worksheet.protect(filtered, { password: "pw", formatCells: true } as never);
  DataValidation.add(filtered, "C2", { type: "list", formulae: ["Choices"] } as never);
  DefinedNames.add(Workbook.getDefinedNames(wb), "Filtered!$A$2", "HiddenName");
  filtered.headerFooter = {
    differentFirst: true,
    differentOddEven: true,
    oddHeader: "&COdd",
    evenHeader: "&CEven",
    firstHeader: "&CFirst",
    firstFooter: "&RPage &P"
  } as never;
  const other = Workbook.getWorksheet(wb, "Other")!;
  Image.place(other, Image.add(wb, { buffer: TINY_PNG, extension: "png" }), "D2:E4");
  return wb;
}

/** A small workbook on the 1904 date system. */
export function buildDate1904Workbook(): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  (wb as unknown as { properties: { date1904?: boolean } }).properties.date1904 = true;
  const ws = Workbook.addWorksheet(wb, "Dates");
  Cell.setValue(ws, "A1", new Date(Date.UTC(2024, 0, 15)));
  Cell.setStyle(ws, "A1", { numFmt: "yyyy-mm-dd" } as never);
  Cell.setValue(ws, "A2", 1);
  return wb;
}

/** A noisy 96×96 PNG — about 27 KB, so the BLIP store outgrows one `MsoDrawingGroup` record. Deterministic. */
export function largePng(): Uint8Array {
  const size = 96;
  const rgba = new Uint8Array(size * size * 4);
  let seed = 12345;
  for (let index = 0; index < rgba.length; index++) {
    seed = (seed * 1103515245 + 12345) >>> 0;
    rgba[index] = (index & 3) === 3 ? 255 : seed >>> 24;
  }
  return encodePng(rgba, size, size);
}

/** A note longer than one `Continue` record holds, with a run at each end. */
export const LONG_NOTE = {
  texts: [
    { text: "Bold start ", font: { bold: true } },
    { text: "x".repeat(9000) },
    { text: " italic end", font: { italic: true } }
  ]
};

/**
 * What the reader needs Excel's own bytes for and `excel-features.xls` lacks: a picture past 8 KB, a long formatted
 * note, a validation over two ranges with a relative formula (which cell anchors it), and a colour scale whose
 * threshold is a formula.
 */
export function buildExcelExtrasWorkbook(): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "Extras");
  for (let row = 1; row <= 10; row++) {
    Cell.setValue(ws, `A${row}`, row);
    Cell.setValue(ws, `B${row}`, row * 2);
    Cell.setValue(ws, `C${row}`, row * 3);
  }
  Cell.setNote(ws, "E2", LONG_NOTE as never);
  DataValidation.add(ws, "C5:C9", {
    type: "custom",
    formulae: ["B5>0"],
    allowBlank: true
  } as never);
  ConditionalFormatting.add(ws, {
    ref: "B1:B10",
    rules: [
      {
        type: "colorScale",
        priority: 1,
        cfvo: [{ type: "formula", value: "$A$1" }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FF63BE7B" }]
      }
    ]
  } as never);
  Image.place(ws, Image.add(wb, { buffer: largePng(), extension: "png" }), "G2:J8");
  return wb;
}
