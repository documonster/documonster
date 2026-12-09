/**
 * The workbook and calculation settings `scripts/generate-workbook-settings-fixture.ts` spells into a workbook, and
 * which of them each format's records hold. Shared by the script and by `workbook-settings-excel.node.test.ts`.
 *
 * Only the epoch and the iteration are fields of the model; the rest are `<workbookPr>` and `<calcPr>` attributes an
 * XLSX read keeps as the file spelt them (`@excel/core/kept-attributes`), which XLSB's `BrtWbProp` / `BrtCalcProp` and
 * XLS's globals and calculation records hold too.
 */

export type SettingsFormat = "xlsx" | "xlsb" | "xls";

/** One setting: the element and the attribute as the source spells it. Every format's records hold each. */
export interface Setting {
  readonly part: "xl/workbook.xml" | "xl/worksheets/sheet1.xml";
  readonly element: "workbookPr" | "calcPr" | "sheetPr";
  readonly attribute: string;
  readonly value: string;
  /**
   * The formats Excel does not read it from, its own files included, so its saving of this library's cannot show it
   * was written: an XLS's `Compat12`, which Excel for Mac resets on opening one.
   */
  readonly excelIgnores?: readonly SettingsFormat[];
}

const book = (
  attribute: string,
  value: string,
  excelIgnores?: readonly SettingsFormat[]
): Setting => ({
  part: "xl/workbook.xml",
  element: "workbookPr",
  attribute,
  value,
  ...(excelIgnores === undefined ? {} : { excelIgnores })
});
const calc = (attribute: string, value: string): Setting => ({
  part: "xl/workbook.xml",
  element: "calcPr",
  attribute,
  value
});

/**
 * Each set off its schema default. Not among them: what Excel for Mac drops from its own XLSX as well
 * (`refreshAllConnections`, `defaultThemeVersion`), so its saving cannot say whether it read them.
 */
export const SETTINGS: readonly Setting[] = [
  book("codeName", "BookCode"),
  book("backupFile", "1"),
  book("showObjects", "placeholders"),
  book("saveExternalLinkValues", "0"),
  book("updateLinks", "never"),
  book("showBorderUnselectedTables", "0"),
  book("showInkAnnotation", "0"),
  book("promptedSolutions", "1"),
  book("hidePivotFieldList", "1"),
  book("publishItems", "1"),
  book("checkCompatibility", "1", ["xls"]),
  book("showPivotChartFilter", "1"),
  book("autoCompressPictures", "0"),
  calc("calcMode", "manual"),
  calc("refMode", "R1C1"),
  calc("fullPrecision", "0"),
  calc("calcOnSave", "0"),
  calc("iterate", "1"),
  calc("iterateCount", "7"),
  calc("iterateDelta", "0.5"),
  calc("forceFullCalc", "1"),
  {
    part: "xl/worksheets/sheet1.xml",
    element: "sheetPr",
    attribute: "codeName",
    value: "SheetCode"
  }
];

/** `xml` with each setting of `element` spelt into its element, which replaces the one `xml` has. */
export function withSettings(xml: string, element: Setting["element"]): string {
  const attributes = SETTINGS.filter(setting => setting.element === element)
    .map(setting => `${setting.attribute}="${setting.value}"`)
    .join(" ");
  const existing = new RegExp(`<${element}\\b[^>]*?/>|<${element}\\b[^>]*>`);
  if (element === "sheetPr") {
    return xml.replace(/<dimension /, `<sheetPr ${attributes}/><dimension `);
  }
  if (!existing.test(xml)) {
    throw new Error(`no <${element}> to replace`);
  }
  return xml.replace(existing, `<${element} ${attributes}/>`);
}

/** The cell given a format with `quotePrefix`, an XF flag rather than a setting, which every format holds too. */
export const QUOTED_CELL = "A3";

/** `styles.xml` with a second cell format, the first's with `quotePrefix`. */
export function withQuotePrefixFormat(xml: string): string {
  const edited = xml.replace(
    /<cellXfs count="1">(<xf [^>]*?)\/><\/cellXfs>/,
    '<cellXfs count="2">$1/>$1 quotePrefix="1"/></cellXfs>'
  );
  if (edited === xml) {
    throw new Error("styles.xml does not have one cell format");
  }
  return edited;
}

/** `sheet1.xml` with {@link QUOTED_CELL} given the format {@link withQuotePrefixFormat} adds. */
export function withQuotedCell(xml: string): string {
  const edited = xml.replace(
    new RegExp(`<c r="${QUOTED_CELL}"( s="\\d+")?`),
    `<c r="${QUOTED_CELL}" s="1"`
  );
  if (edited === xml) {
    throw new Error(`no ${QUOTED_CELL} in sheet1.xml`);
  }
  return edited;
}
