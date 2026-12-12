/**
 * The schema's defaults for the attributes an XLSX reader keeps (`@excel/core/kept-attributes`), by element, from the
 * ECMA-376 schemas (`CT_WorkbookPr`, `CT_SheetPr`, …). A kept attribute at its default says what leaving it out says,
 * so it is not kept: written back, it would make an element of one that had none.
 */
export const KEPT_ATTRIBUTE_DEFAULTS: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  workbookPr: {
    date1904: "false",
    showObjects: "all",
    showBorderUnselectedTables: "true",
    filterPrivacy: "false",
    promptedSolutions: "false",
    showInkAnnotation: "true",
    backupFile: "false",
    saveExternalLinkValues: "true",
    updateLinks: "userSet",
    hidePivotFieldList: "false",
    showPivotChartFilter: "false",
    allowRefreshQuery: "false",
    publishItems: "false",
    checkCompatibility: "false",
    autoCompressPictures: "true",
    refreshAllConnections: "false"
  },
  calcPr: {
    calcMode: "auto",
    fullCalcOnLoad: "false",
    refMode: "A1",
    iterate: "false",
    iterateCount: "100",
    iterateDelta: "0.001",
    fullPrecision: "true",
    calcCompleted: "true",
    calcOnSave: "true",
    concurrentCalc: "true"
  },
  workbookView: {
    visibility: "visible",
    minimized: "false",
    showHorizontalScroll: "true",
    showVerticalScroll: "true",
    showSheetTabs: "true",
    tabRatio: "600",
    firstSheet: "0",
    activeTab: "0",
    autoFilterDateGrouping: "true"
  },
  definedName: {
    hidden: "false",
    function: "false",
    vbProcedure: "false",
    xlm: "false",
    publishToServer: "false",
    workbookParameter: "false"
  },
  sheetPr: {
    syncHorizontal: "false",
    syncVertical: "false",
    transitionEvaluation: "false",
    transitionEntry: "false",
    published: "true",
    filterMode: "false",
    enableFormatConditionsCalculation: "true"
  },
  outlinePr: {
    applyStyles: "false",
    summaryBelow: "true",
    summaryRight: "true",
    showOutlineSymbols: "true"
  },
  pageSetUpPr: {
    autoPageBreaks: "true",
    fitToPage: "false"
  },
  sheetFormatPr: {
    baseColWidth: "8",
    customHeight: "false",
    zeroHeight: "false",
    thickTop: "false",
    thickBottom: "false",
    outlineLevelRow: "0",
    outlineLevelCol: "0"
  },
  sheetView: {
    windowProtection: "false",
    showFormulas: "false",
    showGridLines: "true",
    showRowColHeaders: "true",
    showZeros: "true",
    rightToLeft: "false",
    tabSelected: "false",
    showRuler: "true",
    showOutlineSymbols: "true",
    defaultGridColor: "true",
    showWhiteSpace: "true",
    view: "normal",
    colorId: "64",
    zoomScale: "100",
    zoomScaleNormal: "0",
    zoomScaleSheetLayoutView: "0",
    zoomScalePageLayoutView: "0"
  },
  printOptions: {
    horizontalCentered: "false",
    verticalCentered: "false",
    headings: "false",
    gridLines: "false",
    gridLinesSet: "true"
  },
  pageSetup: {
    paperSize: "1",
    scale: "100",
    firstPageNumber: "1",
    fitToWidth: "1",
    fitToHeight: "1",
    pageOrder: "downThenOver",
    orientation: "default",
    usePrinterDefaults: "true",
    blackAndWhite: "false",
    draft: "false",
    cellComments: "none",
    useFirstPageNumber: "false",
    errors: "displayed",
    horizontalDpi: "600",
    verticalDpi: "600",
    copies: "1"
  },
  sheetCalcPr: {
    fullCalcOnLoad: "false"
  },
  row: {
    s: "0",
    customFormat: "false",
    hidden: "false",
    customHeight: "false",
    outlineLevel: "0",
    collapsed: "false",
    thickTop: "false",
    thickBot: "false",
    ph: "false"
  },
  col: {
    style: "0",
    hidden: "false",
    bestFit: "false",
    customWidth: "false",
    phonetic: "false",
    outlineLevel: "0",
    collapsed: "false"
  },
  c: {
    s: "0",
    t: "n",
    cm: "0",
    vm: "0",
    ph: "false"
  },
  f: {
    t: "normal",
    aca: "false",
    dt2D: "false",
    dtr: "false",
    del1: "false",
    del2: "false",
    ca: "false",
    bx: "false"
  },
  dataValidation: {
    type: "none",
    errorStyle: "stop",
    imeMode: "noControl",
    operator: "between",
    allowBlank: "false",
    showDropDown: "false",
    showInputMessage: "false",
    showErrorMessage: "false"
  },
  dataValidations: {
    disablePrompts: "false"
  },
  cfvo: {
    gte: "true"
  },
  iconSet: {
    iconSet: "3TrafficLights1",
    showValue: "true",
    percent: "true",
    reverse: "false"
  },
  conditionalFormatting: {
    pivot: "false"
  }
};
