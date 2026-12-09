/**
 * The attributes `scripts/generate-kept-attributes-fixture.ts` spells into a workbook — ones the model gives no field,
 * kept as read (`@excel/core/kept-attributes`) — and what Excel's saving of this library's writing of it must hold.
 * Shared by the script and by `kept-attributes-excel.node.test.ts`.
 */

/** Each edit: the part, what it finds, and what it puts there. The test checks each is in Excel's saving. */
export const EDITS: readonly { part: string; find: RegExp; replace: string }[] = [
  {
    part: "xl/workbook.xml",
    find: /<workbookPr/,
    replace: '<workbookPr codeName="ThisWorkbook" backupFile="1" showInkAnnotation="0"'
  },
  { part: "xl/workbook.xml", find: /<calcPr /, replace: '<calcPr fullPrecision="0" ' },
  {
    part: "xl/workbook.xml",
    find: /<\/workbook>/,
    replace:
      '<extLst><ext uri="{79F54976-1DA5-4618-B147-4CDE4B953A38}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:workbookPr defaultImageDpi="150"/></ext></extLst></workbook>'
  },
  {
    part: "xl/worksheets/sheet1.xml",
    find: /<dimension /,
    replace: '<sheetPr codeName="Sheet1"><pageSetUpPr autoPageBreaks="0"/></sheetPr><dimension '
  },
  {
    part: "xl/worksheets/sheet1.xml",
    find: /<sheetFormatPr /,
    replace: '<sheetFormatPr thickBottom="1" '
  },
  { part: "xl/worksheets/sheet1.xml", find: /<row r="1"/, replace: '<row r="1" thickBot="1"' },
  { part: "xl/worksheets/sheet1.xml", find: /<col min="1"/, replace: '<col phonetic="1" min="1"' },
  {
    part: "xl/worksheets/sheet1.xml",
    find: /<pageMargins/,
    replace: '<printOptions gridLines="1" gridLinesSet="0"/><pageMargins'
  },
  {
    part: "xl/worksheets/sheet1.xml",
    find: /<dataValidations count="1">/,
    replace: '<dataValidations count="1" disablePrompts="1">'
  },
  {
    part: "xl/worksheets/sheet1.xml",
    find: /<dataValidation /,
    replace: '<dataValidation showDropDown="1" '
  },
  {
    part: "xl/drawings/drawing1.xml",
    find: /<xdr:cNvPr id="(\d+)" name="([^"]*)"/,
    replace: '<xdr:cNvPr id="$1" name="Logo" descr="The company logo"'
  },
  {
    part: "xl/drawings/drawing1.xml",
    find: /<a:picLocks noChangeAspect="1"\/>/,
    replace: '<a:picLocks noChangeAspect="1" noRot="1" noCrop="1"/>'
  },
  {
    part: "xl/drawings/drawing1.xml",
    find: /<xdr:clientData\/>/,
    replace: '<xdr:clientData fPrintsWithSheet="0"/>'
  },
  // No table flag: Excel for Mac drops `insertRow`, `insertRowShift` and `published` from its own files as well, so
  // its saving cannot say whether it read them.
  {
    part: "xl/styles.xml",
    find: /<dxfs count="0"\/>|<dxfs count="0"><\/dxfs>/,
    replace: '<dxfs count="1"><dxf><font><b/><color rgb="FF0000FF"/></font></dxf></dxfs>'
  },
  {
    part: "xl/styles.xml",
    find: /<tableStyles[^>]*\/>/,
    replace:
      '<tableStyles count="1" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"><tableStyle name="KeptStyle" pivot="0" count="1"><tableStyleElement type="headerRow" dxfId="0"/></tableStyle></tableStyles>'
  }
];

/** What `written.excel.xlsx` must hold, by part: Excel's spelling of what each edit stated. */
export const EXPECTED: readonly { part: string; pattern: RegExp; what: string }[] = [
  {
    part: "xl/workbook.xml",
    pattern: /<workbookPr[^>]*codeName="ThisWorkbook"/,
    what: "the workbook's code name"
  },
  { part: "xl/workbook.xml", pattern: /<workbookPr[^>]*backupFile="1"/, what: "backupFile" },
  {
    part: "xl/workbook.xml",
    pattern: /<workbookPr[^>]*showInkAnnotation="0"/,
    what: "showInkAnnotation"
  },
  {
    part: "xl/workbook.xml",
    pattern: /<calcPr[^>]*fullPrecision="0"/,
    what: "precision as displayed"
  },
  { part: "xl/workbook.xml", pattern: /defaultImageDpi="150"/, what: "the Office 2010 workbookPr" },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<sheetPr[^>]*codeName="Sheet1"/,
    what: "the sheet's code name"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<pageSetUpPr[^>]*autoPageBreaks="0"/,
    what: "autoPageBreaks"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<sheetFormatPr[^>]*thickBottom="1"/,
    what: "thickBottom"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<row r="1"[^>]*thickBot="1"/,
    what: "a row's thickBot"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<col [^>]*phonetic="1"/,
    what: "a column's phonetic"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<printOptions[^>]*gridLinesSet="0"/,
    what: "gridLinesSet"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<dataValidations[^>]*disablePrompts="1"/,
    what: "disablePrompts"
  },
  {
    part: "xl/worksheets/sheet1.xml",
    pattern: /<dataValidation [^>]*showDropDown="1"/,
    what: "showDropDown"
  },
  {
    part: "xl/drawings/drawing1.xml",
    pattern: /<xdr:cNvPr [^>]*descr="The company logo"/,
    what: "a picture's alternative text"
  },
  {
    part: "xl/drawings/drawing1.xml",
    pattern: /<xdr:cNvPr [^>]*name="Logo"/,
    what: "a picture's name"
  },
  {
    part: "xl/drawings/drawing1.xml",
    pattern: /<a:picLocks [^>]*noRot="1"/,
    what: "a picture's locks"
  },
  {
    part: "xl/drawings/drawing1.xml",
    pattern: /<xdr:clientData [^>]*fPrintsWithSheet="0"/,
    what: "fPrintsWithSheet"
  },
  { part: "xl/styles.xml", pattern: /<tableStyle name="KeptStyle"/, what: "a custom table style" }
];
