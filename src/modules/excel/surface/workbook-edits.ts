import { sheetToActivate } from "@excel/core/active-sheet";
import type { BuiltInCellStyle } from "@excel/core/builtin-cell-styles";
import type { ChartsheetData } from "@excel/core/chartsheet";
import type { DefinedNamesData } from "@excel/core/defined-names";
import type { NamedStyleEntry, WorkbookData } from "@excel/core/workbook-core";
import {
  addCellStyle as coreAddCellStyle,
  checkWorkbook,
  getCellStyle as coreGetCellStyle,
  getDefinedNames as coreGetDefinedNames,
  getWorksheet as coreGetWorksheet,
  getWorksheets as coreListWorksheets,
  listCellStyles as coreListCellStyles,
  refuseLongSheetName,
  removeCellStyle as coreRemoveCellStyle,
  useBuiltInCellStyle as coreUseBuiltInCellStyle
} from "@excel/core/workbook-core";
import type {
  ExternalLinkCachedSheet,
  ExternalLinkModel,
  WorkbookModel
} from "@excel/core/workbook-model";
/**
 * The `Workbook` operations that take values ending up in the file, checked where they are passed. Shared by the
 * Node and browser `Workbook` surfaces.
 */
import type {
  AddExternalLinkOptions,
  ProtectWorkbookOptions,
  RegisterPersonOptions
} from "@excel/core/workbook.browser";
import {
  addChartsheet as coreAddChartsheet,
  addExternalLink as coreAddExternalLink,
  addPivotChartsheet as coreAddPivotChartsheet,
  addWorksheet as coreAddWorksheet,
  copyChartsheet as coreCopyChartsheet,
  discardUnrecognizedValues as coreDiscardUnrecognizedValues,
  eachWorksheet as coreEachWorksheet,
  getActiveSheet as coreGetActiveSheet,
  getChartsheet as coreGetChartsheet,
  getChartsheets as coreListChartsheets,
  getDefaultFont as coreGetDefaultFont,
  getExternalLink as coreGetExternalLink,
  getWorkbookModel as coreGetWorkbookModel,
  importWorksheet as coreImportWorksheet,
  listExternalLinks as coreListExternalLinks,
  listPersons as coreListPersons,
  listUnrecognizedValues as coreListUnrecognizedValues,
  protectWorkbook,
  registerFunction as coreRegisterFunction,
  registerPerson as coreRegisterPerson,
  removeChartsheet as coreRemoveChartsheet,
  removeWorksheet as coreRemoveWorksheet,
  renameChartsheet as coreRenameChartsheet,
  replaceChartsheetChart as coreReplaceChartsheetChart,
  setActiveSheet as coreSetActiveSheet,
  setDefaultFont as coreSetDefaultFont,
  unprotectWorkbook,
  unregisterFunction as coreUnregisterFunction,
  verifyWorkbookPassword
} from "@excel/core/workbook.browser";
import type { Worksheet } from "@excel/core/worksheet";
import { ExcelStreamStateError } from "@excel/errors";
import { checkAutoFilter } from "@excel/surface/argument-checks";
import type {
  StreamWorkbook,
  StreamWorkbookReader,
  StreamWorksheet
} from "@excel/surface/stream-targets";
import {
  asStreamReader,
  asStreamWorkbook,
  refuseStreamWorkbook,
  workbookOnly
} from "@excel/surface/stream-targets";
import { setModel as surfaceSetModel } from "@excel/surface/workbook-model";
import type {
  AddWorksheetOptions,
  AutoFilter,
  Color,
  Font,
  HeaderFooter,
  NamedStyle,
  PageSetup,
  Style,
  WorkbookProtection,
  WorksheetProperties,
  WorksheetState,
  WorksheetView
} from "@excel/types";
import { argumentChecks, checkProtectCall, checkSchema } from "@excel/utils/arguments";
import { copyPlain } from "@excel/utils/copy-plain";
import { copyStyle, copyStyleFacet } from "@excel/utils/copy-style";
import { splitPasswordOptions } from "@excel/utils/sheet-protection";
import { checkSheetSettings } from "@excel/utils/sheet-settings-checks";
import { checkColor, checkStyleFacet } from "@excel/utils/style-checks";
import { workbookColorResolver } from "@excel/utils/workbook-colors";
import { isRecordArgument } from "@utils/object";
import { s } from "@utils/schema";
import type { SchemaMatches } from "@utils/schema";

// The sheet settings and the auto-filter are checked by `checkSheetSettings` and `checkAutoFilter`, which the
// readers share; the schema pins the option names and checks the rest.
const addWorksheetOptionsSchema = s.object({
  properties: s.unknown<Partial<WorksheetProperties>>().optional(),
  pageSetup: s.unknown<Partial<PageSetup>>().optional(),
  headerFooter: s.unknown<Partial<HeaderFooter>>().optional(),
  views: s.unknown<Array<Partial<WorksheetView>>>().optional(),
  state: s.unknown<WorksheetState>().optional(),
  useSharedStrings: s.boolean().optional(),
  autoFilter: s.unknown<AutoFilter>().optional()
});
const _addWorksheetOptionsMatch: SchemaMatches<
  typeof addWorksheetOptionsSchema,
  AddWorksheetOptions
> = true;

/**
 * Add a worksheet and return it. The options are checked as the writers check the same fields, so a `pageSetup`,
 * `views` or `state` value the format cannot hold is refused here rather than when the workbook is written.
 */
export function addWorksheet(
  wb: WorkbookData,
  name?: string,
  options?: AddWorksheetOptions
): Worksheet;
/** Add a sheet to a streaming workbook writer, and return its `Stream.WorksheetWriter`. */
export function addWorksheet(
  wb: StreamWorkbook,
  name?: string,
  options?: AddWorksheetOptions
): StreamWorksheet;
// The document model's signature again, last: `ReturnType<typeof …>` reads the last overload, and code that names a
// worksheet that way must keep meaning the document model's. (It is also first, which is what an `any` argument picks.)
export function addWorksheet(
  wb: WorkbookData,
  name?: string,
  options?: AddWorksheetOptions
): Worksheet;
export function addWorksheet(
  wb: WorkbookData | StreamWorkbook,
  name?: string,
  options?: AddWorksheetOptions
): Worksheet | StreamWorksheet {
  refuseLongSheetName(name);
  checkSchema("Workbook.addWorksheet", "options", addWorksheetOptionsSchema.optional(), options);
  if (options) {
    checkSheetSettings("Workbook.addWorksheet", options, path => `options.${path}`);
    if (options.autoFilter !== undefined && options.autoFilter !== null) {
      checkAutoFilter("Workbook.addWorksheet", "options.autoFilter", options.autoFilter);
    }
  }
  const writer = asStreamWorkbook(wb);
  if (writer) {
    return writer._addWorksheet(name, options) as unknown as StreamWorksheet;
  }
  return coreAddWorksheet(wb as WorkbookData, name, options);
}

/**
 * The sheet with id `id` or name `name` (compared as Excel compares sheet names), or the first sheet when `id` is
 * omitted; `undefined` when there is none. A streaming workbook writer answers with its `Stream.WorksheetWriter`.
 */
export function getWorksheet(wb: WorkbookData, id?: number | string): Worksheet | undefined;
export function getWorksheet(wb: StreamWorkbook, id?: number | string): StreamWorksheet | undefined;
// The document model's signature again, last: `ReturnType<typeof …>` reads the last overload, and code that names a
// worksheet that way must keep meaning the document model's. (It is also first, which is what an `any` argument picks.)
export function getWorksheet(wb: WorkbookData, id?: number | string): Worksheet | undefined;
export function getWorksheet(
  wb: WorkbookData | StreamWorkbook,
  id?: number | string
): Worksheet | StreamWorksheet | undefined {
  const writer = asStreamWorkbook(wb);
  if (writer) {
    return writer._getWorksheet(id) as unknown as StreamWorksheet | undefined;
  }
  return coreGetWorksheet(wb as WorkbookData, id);
}

/** The workbook's worksheets in tab order — a streaming writer's sheets, in the order they were added. */
export function listWorksheets(wb: WorkbookData): Worksheet[];
export function listWorksheets(wb: StreamWorkbook): StreamWorksheet[];
// The document model's signature again, last: `ReturnType<typeof …>` reads the last overload, and code that names a
// worksheet that way must keep meaning the document model's. (It is also first, which is what an `any` argument picks.)
export function listWorksheets(wb: WorkbookData): Worksheet[];
export function listWorksheets(wb: WorkbookData | StreamWorkbook): Worksheet[] | StreamWorksheet[] {
  const writer = asStreamWorkbook(wb);
  if (writer) {
    return writer._listWorksheets() as unknown as StreamWorksheet[];
  }
  return coreListWorksheets(wb as WorkbookData);
}

/**
 * The sheet the workbook opens on — see the document model's `Workbook.getActiveSheet`. A streaming workbook writer
 * answers with its `Stream.WorksheetWriter`.
 */
export function getActiveSheet(wb: WorkbookData): Worksheet | ChartsheetData | undefined;
export function getActiveSheet(wb: StreamWorkbook): StreamWorksheet | undefined;
// The document model's signature again, last — see `addWorksheet`.
export function getActiveSheet(wb: WorkbookData): Worksheet | ChartsheetData | undefined;
export function getActiveSheet(
  wb: WorkbookData | StreamWorkbook
): Worksheet | ChartsheetData | StreamWorksheet | undefined {
  const writer = asStreamWorkbook(wb);
  if (writer) {
    return writer._getActiveSheet() as unknown as StreamWorksheet | undefined;
  }
  return coreGetActiveSheet(wb as WorkbookData);
}

/**
 * Make `sheet` — a worksheet, a chartsheet, or either's name — the sheet the workbook opens on, and the only selected
 * tab. See the document model's `Workbook.setActiveSheet`.
 *
 * A streaming workbook writer takes one of its `Stream.WorksheetWriter`s or a name, at any time before `commit`: its
 * window is written last. A sheet it has already written with its tab selected cannot be deselected, so choosing
 * another sheet then is refused rather than leaving two selected.
 *
 * @throws {ExcelArgumentError} when `sheet` is not a sheet of `wb` or the name of one, or when it is hidden.
 * @throws {ExcelStreamStateError} when a streaming writer has been committed, or has written another sheet with its tab
 * selected.
 */
export function setActiveSheet(wb: WorkbookData, sheet: string | Worksheet | ChartsheetData): void;
export function setActiveSheet(wb: StreamWorkbook, sheet: string | StreamWorksheet): void;
// The document model's signature again, last — see `addWorksheet`.
export function setActiveSheet(wb: WorkbookData, sheet: string | Worksheet | ChartsheetData): void;
export function setActiveSheet(
  wb: WorkbookData | StreamWorkbook,
  sheet: string | Worksheet | ChartsheetData | StreamWorksheet
): void {
  const writer = asStreamWorkbook(wb);
  if (!writer) {
    coreSetActiveSheet(wb as WorkbookData, sheet as string | Worksheet | ChartsheetData);
    return;
  }
  const index = sheetToActivate(writer._listWorksheets(), sheet, {
    name: candidate => candidate.name,
    state: candidate => (candidate as { state?: string }).state,
    is: (candidate, given) => candidate === given
  });
  writer._setActiveSheet(index);
}

/** Call `callback` with each worksheet and its id, in tab order — a streaming writer's sheets too. */
export function eachWorksheet(
  wb: WorkbookData,
  callback: (sheet: Worksheet, id: number) => void
): void;
export function eachWorksheet(
  wb: StreamWorkbook,
  callback: (sheet: StreamWorksheet, id: number) => void
): void;
// The document model's signature again, last: `ReturnType<typeof …>` reads the last overload, and code that names a
// worksheet that way must keep meaning the document model's. (It is also first, which is what an `any` argument picks.)
export function eachWorksheet(
  wb: WorkbookData,
  callback: (sheet: Worksheet, id: number) => void
): void;
export function eachWorksheet(
  wb: WorkbookData | StreamWorkbook,
  callback:
    | ((sheet: Worksheet, id: number) => void)
    | ((sheet: StreamWorksheet, id: number) => void)
): void {
  const writer = asStreamWorkbook(wb);
  if (!writer) {
    coreEachWorksheet(wb as WorkbookData, callback as (sheet: Worksheet, id: number) => void);
    return;
  }
  if (typeof callback !== "function") {
    argumentChecks("Workbook.eachWorksheet").fail("callback", "a function", callback);
  }
  for (const sheet of writer._listWorksheets() as unknown as StreamWorksheet[]) {
    (callback as (sheet: StreamWorksheet, id: number) => void)(sheet, sheet.id);
  }
}

/** The workbook's defined names — a streaming writer's too, which it writes when it is committed. */
export function getDefinedNames(wb: WorkbookData | StreamWorkbook): DefinedNamesData {
  const writer = asStreamWorkbook(wb);
  return writer ? writer._getDefinedNames() : coreGetDefinedNames(wb as WorkbookData);
}

/**
 * The workbook's default font — the font of the "Normal" style, which every cell without a font of its own is shown
 * in — or `undefined` when the workbook uses Excel's (Calibri 11). A copy: change it with {@link setDefaultFont}.
 */
export function getDefaultFont(wb: WorkbookData | StreamWorkbook): Partial<Font> | undefined {
  const writer = asStreamWorkbook(wb);
  if (!writer) {
    checkWorkbook(wb);
  }
  const font = writer ? writer.defaultFont : coreGetDefaultFont(wb as WorkbookData);
  return copyStyleFacet("font", font);
}

/**
 * Set the workbook's default font (the "Normal" style's font, written as the first font of the styles part), or reset
 * it to Excel's with `undefined`. The font is copied in. A streaming writer takes it until it is committed, and only
 * with `useStyles: true`: without it the writer writes no styles, so there is no default font to set.
 *
 * @throws {ExcelStreamStateError} On a streaming writer that has been committed.
 */
export function setDefaultFont(
  wb: WorkbookData | StreamWorkbook,
  font: Partial<Font> | undefined
): void {
  checkStyleFacet("Workbook.setDefaultFont", "font", font, "font");
  const copy = copyStyleFacet("font", font);
  const writer = asStreamWorkbook(wb);
  if (writer) {
    writer.defaultFont = copy;
    return;
  }
  checkWorkbook(wb);
  coreSetDefaultFont(wb as WorkbookData, copy);
}

/**
 * The workbook's default cell format — what a cell with no style of its own is shown in, `cellXfs[0]` of the file it
 * was read from — as what it sets beyond General in the {@link getDefaultFont | default font}, or `undefined` when it
 * sets nothing, as Excel's own does until the Normal style's number format, alignment or the like is changed. Such a
 * cell reads as having no style (`Cell.findStyle` gives `{}`), as does one added since; this is the format both have,
 * and it is written back. A streaming writer was not read from a file, and has none. A copy.
 */
export function getDefaultStyle(wb: WorkbookData | StreamWorkbook): Partial<Style> | undefined {
  if (asStreamWorkbook(wb)) {
    return undefined;
  }
  checkWorkbook(wb);
  const style = (wb as WorkbookData)._defaultStyle;
  return style === undefined ? undefined : (copyStyle(style) as Partial<Style>);
}

/**
 * The colour Excel shows for `color` — a font, fill or border colour as the workbook stores it — as `RRGGBB`.
 *
 * An `argb` is that colour without its alpha. An `indexed` colour is the workbook's palette entry (its
 * `<indexedColors>`, the default palette where it replaces none). A `theme` colour is that slot of the workbook's
 * theme — the built-in Office theme its `defaultThemeVersion` names, when it names one, whatever its theme part says,
 * as Excel resolves it; otherwise the part the workbook relates to as its theme, or the default Office theme for a
 * workbook that has none, as a streaming writer's does — with its `tint` applied as Excel applies it, to the 16-bit tint Excel stores (checked
 * against Excel for Mac on every theme slot, at 4,800 tints across `-1..1`).
 *
 * A streaming reader (`Stream.WorkbookReader`) answers for the workbook it is reading, with `styles: "cache"`: it reads
 * the theme and the palette before it hands out the first worksheet, so a colour of any cell it hands out resolves.
 *
 * @throws {ExcelStreamStateError} On a streaming reader without `styles: "cache"`, or before it has read them.
 *
 * `undefined` for no colour or an automatic one (`{}`), and for one with no colour of its own: a system colour
 * (`indexed` 64 and up — Excel shows a font in 64 black but a fill in it white) or a theme index past the scheme's
 * twelve.
 *
 * @example
 * ```ts
 * import { Cell, Workbook } from "documonster/excel";
 *
 * const fill = Cell.getFill(ws, "A1");
 * const rgb = fill?.type === "pattern" ? Workbook.resolveColor(wb, fill.fgColor) : undefined; // "8ED973"
 * ```
 */
export function resolveColor(
  wb: WorkbookData | StreamWorkbook | StreamWorkbookReader,
  color: Partial<Color> | undefined
): string | undefined {
  const reader = asStreamReader(wb);
  const writer = reader ? undefined : asStreamWorkbook(wb);
  if (!reader && !writer) {
    checkWorkbook(wb);
  }
  checkColor("Workbook.resolveColor", "color", color);
  if (reader) {
    return reader._resolveColor(color);
  }
  return workbookColorResolver(writer ? undefined : (wb as WorkbookData))(color);
}

/**
 * Add (or replace) a workbook-level named cell style such as "Heading 1", and return a copy of the stored entry. A
 * name equal to an earlier one ignoring case is that style: it is replaced, and keeps the earlier spelling. On a
 * streaming writer, add it before the rows that use it are committed; nothing is registered with `useStyles: false`.
 */
export function addCellStyle(
  wb: WorkbookData | StreamWorkbook,
  name: string,
  style: NamedStyle
): NamedStyleEntry {
  const writer = asStreamWorkbook(wb);
  return writer
    ? structuredClone(writer._addCellStyle("Workbook.addCellStyle", name, style))
    : coreAddCellStyle(wb as WorkbookData, name, style);
}

/**
 * Define one of Excel's built-in cell-style presets (e.g. "Heading1") and return its style name (e.g. "Heading 1")
 * for `Cell.applyStyle` or `Stream.applyCellStyle`.
 */
export function useBuiltInCellStyle(
  wb: WorkbookData | StreamWorkbook,
  id: BuiltInCellStyle
): string {
  const writer = asStreamWorkbook(wb);
  return writer
    ? writer._useBuiltInCellStyle("Workbook.useBuiltInCellStyle", id)
    : coreUseBuiltInCellStyle(wb as WorkbookData, id);
}

/** A copy of the named cell style `name` (in any case), or `undefined`. */
export function getCellStyle(
  wb: WorkbookData | StreamWorkbook,
  name: string
): NamedStyleEntry | undefined {
  const writer = asStreamWorkbook(wb);
  return writer ? writer._getCellStyle(name) : coreGetCellStyle(wb as WorkbookData, name);
}

/** Every workbook-level named cell style in definition order, as copies. */
export function listCellStyles(wb: WorkbookData | StreamWorkbook): NamedStyleEntry[] {
  const writer = asStreamWorkbook(wb);
  return writer ? writer._listCellStyles() : coreListCellStyles(wb as WorkbookData);
}

/** Protect the workbook's structure or windows: `protect(wb, { password: "pw", lockStructure: true })`. */
export function protect(
  wb: WorkbookData | StreamWorkbook,
  options?: ProtectWorkbookOptions
): Promise<void>;
/**
 * @deprecated Pass the password in the options object: `protect(wb, { password, ...options })`.
 * Removed in 1.0.
 */
export function protect(
  wb: WorkbookData | StreamWorkbook,
  password: string | undefined,
  options?: Partial<WorkbookProtection>
): Promise<void>;
export function protect(
  wb: WorkbookData | StreamWorkbook,
  passwordOrOptions?: string | ProtectWorkbookOptions,
  legacyOptions?: Partial<WorkbookProtection>
): Promise<void> {
  const writer = asStreamWorkbook(wb);
  try {
    if (!writer) {
      checkWorkbook(wb);
    }
    checkProtectCall("Workbook.protect", passwordOrOptions, legacyOptions, "workbook");
  } catch (error) {
    return Promise.reject(error);
  }
  if (writer) {
    const [password, options] = splitPasswordOptions(passwordOrOptions, legacyOptions);
    return writer._protect(password, options);
  }
  return protectWorkbook(
    wb as WorkbookData,
    passwordOrOptions as string | undefined,
    legacyOptions
  );
}

/** Remove the workbook's structure and window protection, as {@link protect} set it — a streaming writer's too. */
export function unprotect(wb: WorkbookData | StreamWorkbook): void {
  const writer = asStreamWorkbook(wb);
  if (writer) {
    writer.unprotect();
    return;
  }
  unprotectWorkbook(wb as WorkbookData);
}

/**
 * Check `password` against the workbook's protection, as {@link protect} set it. `false` when the workbook is not
 * protected, or was protected without a password.
 */
export function verifyPassword(
  wb: WorkbookData | StreamWorkbook,
  password: string
): Promise<boolean> {
  // The writer keeps its protection where a workbook does, so the one check serves both.
  return verifyWorkbookPassword(wb as WorkbookData, password);
}

const registerPersonOptionsSchema = s.object({
  userId: s.string().optional(),
  providerId: s.string().optional()
});
const _registerPersonOptionsMatch: SchemaMatches<
  typeof registerPersonOptionsSchema,
  RegisterPersonOptions
> = true;

const addExternalLinkOptionsSchema = s.object({
  target: s.string({ nonEmpty: true }),
  sheetNames: s.readonlyArray(s.string({ nonEmpty: true })).optional(),
  // Each sheet's cached values are kept as given; only the map's shape is checked.
  cachedValues: s.record(s.unknown<ExternalLinkCachedSheet>()).optional(),
  targetMode: s.literal("External", "Internal").optional()
});
const _addExternalLinkOptionsMatch: SchemaMatches<
  typeof addExternalLinkOptionsSchema,
  AddExternalLinkOptions
> = true;

/**
 * Register a threaded-comment author and return their person id. Registering the same display name and user id
 * again returns the existing id.
 */
export function registerPerson(
  wb: WorkbookData,
  displayName: string,
  options?: RegisterPersonOptions
): string;
/**
 * @deprecated Pass the identity in the options object: `registerPerson(wb, name, { userId, providerId })`.
 * Removed in 1.0.
 */
export function registerPerson(
  wb: WorkbookData,
  displayName: string,
  userId?: string,
  providerId?: string
): string;
export function registerPerson(
  wb: WorkbookData,
  displayName: string,
  userIdOrOptions?: string | RegisterPersonOptions,
  legacyProviderId?: string
): string {
  refuseStreamWorkbook(
    wb,
    "Workbook.registerPerson",
    "writes no threaded comments, so it has no people to register"
  );
  const check = argumentChecks("Workbook.registerPerson");
  check.required("displayName", displayName);
  check.string("displayName", displayName);
  // The deprecated positional form stores its identity as given, as it always did.
  if (isRecordArgument(userIdOrOptions)) {
    checkSchema("Workbook.registerPerson", "options", registerPersonOptionsSchema, userIdOrOptions);
  }
  return coreRegisterPerson(
    wb,
    displayName,
    userIdOrOptions as string | undefined,
    legacyProviderId
  );
}

/**
 * Declare a link to another workbook and return it. `target` is the file — a bare name or a path relative to this
 * workbook (`"data/ref.xlsx"`) — and must be a non-empty string: it becomes the relationship's target.
 *
 * The link returned is the workbook's own, as `getExternalLink` and `listExternalLinks` return it: an edit to it —
 * filling in `cachedValues`, say — reaches the file, and is checked when the workbook is written.
 */
export function addExternalLink(
  wb: WorkbookData | StreamWorkbook,
  input: AddExternalLinkOptions
): ExternalLinkModel {
  argumentChecks("Workbook.addExternalLink").required("input", input);
  checkSchema("Workbook.addExternalLink", "input", addExternalLinkOptionsSchema, input);
  const writer = asStreamWorkbook(wb);
  if (writer === undefined) {
    return coreAddExternalLink(wb as WorkbookData, input);
  }
  // A streaming writer writes its links with the workbook part, at commit; a formula into one is written with its
  // row, so the link is declared before the rows that name it.
  if (writer._workbookCommitted) {
    throw new ExcelStreamStateError("Workbook.addExternalLink", "the workbook has been committed");
  }
  const link: ExternalLinkModel = {
    index: writer._externalLinks.length + 1,
    target: input.target,
    targetMode: input.targetMode ?? "External",
    sheetNames: input.sheetNames ? [...input.sheetNames] : [],
    cachedValues: input.cachedValues ? { ...input.cachedValues } : {}
  };
  writer._externalLinks.push(link);
  return link;
}

/**
 * The link to another workbook at a one-based `index`, or the one whose target is `target` (compared case-blind); a
 * streaming writer's are the ones it has been given.
 */
export function getExternalLink(
  wb: WorkbookData | StreamWorkbook,
  indexOrTarget: number | string
): ExternalLinkModel | undefined {
  const writer = asStreamWorkbook(wb);
  if (writer === undefined) {
    return coreGetExternalLink(wb as WorkbookData, indexOrTarget);
  }
  if (typeof indexOrTarget !== "number" && typeof indexOrTarget !== "string") {
    argumentChecks("Workbook.getExternalLink").fail(
      "indexOrTarget",
      "a 1-based index or a target",
      indexOrTarget
    );
  }
  if (typeof indexOrTarget === "number") {
    return writer._externalLinks[indexOrTarget - 1];
  }
  const lower = indexOrTarget.toLowerCase();
  return writer._externalLinks.find(link => link.target.toLowerCase() === lower);
}

/** Every link to another workbook, in the order formulas number them. */
export function listExternalLinks(wb: WorkbookData | StreamWorkbook): ExternalLinkModel[] {
  const writer = asStreamWorkbook(wb);
  return writer === undefined
    ? coreListExternalLinks(wb as WorkbookData)
    : [...writer._externalLinks];
}

// --- what only a workbook in memory can do ---

const KEEPS_NOTHING = "keeps only what it has not written yet, and has no";

/** {@link coreRemoveWorksheet}, refusing a streaming writer: a sheet it has added may already be in the file. */
export const removeWorksheet = /* @__PURE__ */ workbookOnly(
  "Workbook.removeWorksheet",
  "cannot remove a sheet: it may already have been written",
  coreRemoveWorksheet
);
/** A streaming writer has no chartsheets: they draw from cells it has already written. */
export const addChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.addChartsheet",
  "cannot add a chartsheet: its chart reads cells that have already been written",
  coreAddChartsheet
);
/** A streaming writer has no chartsheets: a pivot chart needs a pivot table it cannot hold. */
export const addPivotChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.addPivotChartsheet",
  "cannot add a pivot chartsheet: it holds no pivot tables",
  coreAddPivotChartsheet
);
/** A streaming writer has no chartsheets. */
export const getChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.getChartsheet",
  "has no chartsheets",
  coreGetChartsheet
);
/** A streaming writer has no chartsheets. */
export const listChartsheets = /* @__PURE__ */ workbookOnly(
  "Workbook.listChartsheets",
  "has no chartsheets",
  coreListChartsheets
);
/** A streaming writer has no chartsheets. */
export const removeChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.removeChartsheet",
  "has no chartsheets",
  coreRemoveChartsheet
);
/** A streaming writer has no chartsheets. */
export const copyChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.copyChartsheet",
  "has no chartsheets",
  coreCopyChartsheet
);
/** A streaming writer has no chartsheets. */
export const replaceChartsheetChart = /* @__PURE__ */ workbookOnly(
  "Workbook.replaceChartsheetChart",
  "has no chartsheets",
  coreReplaceChartsheetChart
);
/**
 * @deprecated Look the chartsheet up, then rename it:
 * `const cs = Workbook.getChartsheet(wb, nameOrIndex); if (cs) Chartsheet.setName(cs, name);` — this answered
 * `false` when there is no such chartsheet. Removed in 1.0.
 */
export const renameChartsheet = /* @__PURE__ */ workbookOnly(
  "Workbook.renameChartsheet",
  "has no chartsheets",
  coreRenameChartsheet
);
/** Copying a whole sheet into a streaming writer would write it out of row order; add its rows instead. */
export const importWorksheet = /* @__PURE__ */ workbookOnly(
  "Workbook.importWorksheet",
  "cannot import a sheet: add its rows to a sheet of the writer instead",
  coreImportWorksheet
);
/** A streaming writer was not read from a file, so it holds no unrecognised values. */
export const listUnrecognizedValues = /* @__PURE__ */ workbookOnly(
  "Workbook.listUnrecognizedValues",
  "was not read from a file, so it holds no unrecognized values",
  coreListUnrecognizedValues
);
/** A streaming writer was not read from a file, so it holds no unrecognised values. */
export const discardUnrecognizedValues = /* @__PURE__ */ workbookOnly(
  "Workbook.discardUnrecognizedValues",
  "was not read from a file, so it holds no unrecognized values",
  coreDiscardUnrecognizedValues
);
/** A streaming writer writes no threaded comments, so it has no people to list. */
export const listPersons = /* @__PURE__ */ workbookOnly(
  "Workbook.listPersons",
  "writes no threaded comments, so it has no people",
  coreListPersons
);
/** A streaming writer has no formula engine to register a function with. */
export const registerFunction = /* @__PURE__ */ workbookOnly(
  "Workbook.registerFunction",
  "does not calculate formulas, so it has no functions to register",
  coreRegisterFunction
);
/** A streaming writer has no formula engine to register a function with. */
export const unregisterFunction = /* @__PURE__ */ workbookOnly(
  "Workbook.unregisterFunction",
  "does not calculate formulas, so it has no functions to register",
  coreUnregisterFunction
);
/**
 * A copy of the workbook's model: changing it changes nothing; apply a changed copy with {@link setModel}. The bytes it
 * carries (media, chart parts) are the workbook's own, not copies: read them, do not write into them. A streaming writer cannot describe what it has already written; it has no model.
 *
 * Copied as `Worksheet.getModel` is, and for the same reason: the model is built for the writer and shares the
 * workbook's own records — its properties, protection, views, media and charts — so an edit to it changed the workbook
 * with none of the setters' checks, and `setModel` on a second workbook left the two sharing them.
 */
export const getModel = /* @__PURE__ */ workbookOnly(
  "Workbook.getModel",
  `${KEEPS_NOTHING} model of what it has written`,
  publicWorkbookModel
);

function publicWorkbookModel(wb: WorkbookData): WorkbookModel {
  // The defined-names registry rides along for the writer alone; handed out, its name set was the workbook's own.
  const { definedNamesInstance: _registry, ...model } = coreGetWorkbookModel(wb);
  return copyPlain(model);
}
/** A streaming writer cannot be replaced by a model: what it has written stays written. */
export const setModel = /* @__PURE__ */ workbookOnly(
  "Workbook.setModel",
  "cannot take a model: what it has written stays written",
  surfaceSetModel
);
/** A named style a committed row uses cannot be taken back, so a streaming writer keeps every style it was given. */
export const removeCellStyle = /* @__PURE__ */ workbookOnly(
  "Workbook.removeCellStyle",
  "cannot remove a cell style: rows already written may use it",
  coreRemoveCellStyle
);

/** @deprecated Use {@link listWorksheets}. Removed in 1.0. */
export const getWorksheets = listWorksheets;
/** @deprecated Use {@link listChartsheets}. Removed in 1.0. */
export const getChartsheets = listChartsheets;
/** @deprecated Use {@link eachWorksheet}. Removed in 1.0. */
export const eachSheet = eachWorksheet;
/** @deprecated Use {@link importWorksheet}. Removed in 1.0. */
export const importSheet = importWorksheet;
/** @deprecated Use {@link addCellStyle}, which returns (a copy of) the stored entry. Removed in 1.0. */
export const defineCellStyle = addCellStyle;
/** @deprecated Use {@link useBuiltInCellStyle}. Removed in 1.0. */
export const useBuiltinCellStyle = useBuiltInCellStyle;
