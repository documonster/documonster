/**
 * Read a legacy `.xls` workbook — BIFF8 records in an OLE compound file — into a workbook.
 *
 * The shape follows the XLSB reader deliberately, because the two answer the same question for two encodings: the
 * file is read into a scratch workbook through the public cell, row and column setters (so every invariant they keep
 * holds), the caller's `unsupported` policy is applied to what that read reports, and only then is the caller's
 * workbook given the scratch's contents (`adoptWorkbookContents`), as the XLSB reader's is. A rejected or failed read
 * leaves the target as it was.
 *
 * What the model has no place for is never skipped silently: it is listed in the diagnostics' `lost`, the same list
 * `unsupported: "error"` refuses on.
 */

import { readCfb } from "@archive/cfb/cfb";
import { cellSetComment } from "@excel/core/cell";
import { dataValidationAdd } from "@excel/core/data-validations";
import { normalizeLinkRef } from "@excel/core/hyperlink";
import { loadDefinedNamesModel } from "@excel/core/model-load";
import { noteAsRead } from "@excel/core/note";
import {
  applyPrintName,
  isPrintName,
  splitPrintAreaInput,
  type PrintSetup
} from "@excel/core/print-names";
import { attachHyperlink } from "@excel/core/sheet-hyperlinks";
import { shareCellStyle } from "@excel/core/style-sharing";
import { takeStyledBlanks } from "@excel/core/styled-blanks";
import {
  createReadLosses,
  dropFromSheet,
  dropFromWorkbook,
  reportKept
} from "@excel/core/unsupported";
import type { WorkbookData } from "@excel/core/workbook-core";
import {
  addCellStyle,
  addWorkbookImage,
  findCellStyleEntry,
  getDefinedNames,
  getWorksheets,
  isNormalCellStyleName
} from "@excel/core/workbook-core";
import { addWorksheet, createWorkbook } from "@excel/core/workbook.browser";
import type { Worksheet } from "@excel/core/worksheet";
import {
  addConditionalFormatting,
  addImage,
  mergeCells,
  getColumn as worksheetColumn,
  getRow as worksheetRow
} from "@excel/core/worksheet";
import { findCell, getCell, setStyledBlankRanges } from "@excel/core/worksheet-core";
import {
  ExcelLimitExceededError,
  ExcelPackageError,
  ExcelUnsupportedFeatureError,
  XlsFormulaDecodeError
} from "@excel/errors";
import { setValue } from "@excel/surface/cell";
import { setStyle as setColumnStyle, setWidth as setColumnWidth } from "@excel/surface/column";
import { setHeight as setRowHeight, setStyle as setRowStyle } from "@excel/surface/row";
import type { Font, Style } from "@excel/types";
import { decodeRange, encodeCell } from "@excel/utils/address";
import { type ContainerReadOptions, containerReadLimits } from "@excel/utils/container-errors";
import { statePlainFacets } from "@excel/utils/inherited-format";
import { keepNumFmtId, showsDate } from "@excel/utils/kept-num-fmt";
import { formatLegacyPasswordHash } from "@excel/utils/legacy-password";
import { setAsideInvalidSheetSettings } from "@excel/utils/sheet-settings-checks";
import { markStoredOrdinaryFormula } from "@excel/utils/stored-formulas";
import { slideValidation, validationAnchor } from "@excel/utils/validation-anchor";
import {
  anchorSizePoints,
  columnWidthPixels,
  rowHeightPixels,
  type NoteAnchor,
  type SheetPixels
} from "@excel/xls/biff/note-geometry";
import type { XlsDocumentProperties } from "@excel/xls/biff/property-set";
import { type BiffRecord, iterateBiffRecords } from "@excel/xls/biff/reader";
import { BiffId, BofType } from "@excel/xls/biff/record-ids";
import { DEFAULT_CELL_XF } from "@excel/xls/biff/xf";
import {
  decodeFormula,
  isUndecodable,
  type XlsFormulaContext
} from "@excel/xls/formula/ptg-decode";
import { decryptWorkbookStream } from "@excel/xls/read/crypto";
import { readBlipStore } from "@excel/xls/read/drawing";
import { readGlobals, type XlsGlobals } from "@excel/xls/read/globals";
import { readWorksheet, type XlsReadCell, type XlsReadSheet } from "@excel/xls/read/sheet";
import { buildStyleTable } from "@excel/xls/read/styles";
import { readDocumentProperties } from "@excel/xls/read/summary";
import type { StyleTable } from "@excel/xlsb/styles";
import { appendAll } from "@utils/array";
import { excelNameKey } from "@utils/name-key";
import { excelToDateIfInRange } from "@utils/utils";

/** The options of a workbook read the XLS reader acts on — the subset `XlsbReadInput` has. */
export interface XlsReadInput {
  readonly blankCells?: "keep" | "collapse";
  readonly formulas?: "preserve" | "cached" | "error";
  readonly maxRows?: number;
  readonly maxCols?: number;
  /**
   * The read's `zip` limits, applied to the compound file's streams as the XLSX reader applies them to a package's
   * parts: `maxEntrySize` to each stream, `maxTotalUncompressedSize` to all of them together, `maxEntries` to their
   * number. `checkCrc32` has nothing to check — a compound file records no checksums.
   */
  readonly zip?: ContainerReadOptions;
  /** The password of a workbook encrypted with "password to open". */
  readonly password?: string;
}

/** What a read could not fully recover — the same shape as the XLSB reader's diagnostics. */
export interface XlsReadDiagnostics {
  /** Cell records recognised but not decodable, by record name. Always empty: every BIFF8 cell record is read. */
  readonly unreadRecords: ReadonlyMap<string, number>;
  /** Record ids this reader has no handling for, counted across every sheet — not losses in themselves. */
  readonly unknownRecords: ReadonlyMap<number, number>;
  /** Formula expressions that could not be decoded, as `Sheet!A1`. Their cached values are kept. */
  readonly undecodedFormulas: readonly string[];
  /** Cells whose expression was deliberately not decoded (`formulas: "cached"`), as `Sheet!A1`. */
  readonly cachedOnlyFormulas: readonly string[];
  /** Cells deferring to a shared formula whose master could not be found. */
  readonly sharedFormulaCells: readonly string[];
  /** Everything that is an actual loss, as `Sheet!A1: reason`, `Sheet: reason` or `workbook: reason`. */
  readonly lost: readonly string[];
}

/** A workbook read but not yet applied to anything. */
export interface ParsedXlsWorkbook {
  /** The workbook the file was read into, for `adoptWorkbookContents` to hand its contents to the caller's. */
  readonly workbook: WorkbookData;
  readonly diagnostics: XlsReadDiagnostics;
}

/**
 * Read `.xls` bytes into a workbook of its own, touching no caller's — what `readWorkbookWithDiagnostics`
 * needs, as `parseXlsbPackage` is for XLSB.
 *
 * Async for the same reason the XLSB entry is: it is loaded on demand and called from async paths. The read itself
 * does no I/O.
 */
export async function parseXlsWorkbook(
  bytes: Uint8Array,
  source = "<buffer>",
  options: XlsReadInput = {}
): Promise<ParsedXlsWorkbook> {
  const scratch = createWorkbook();
  const diagnostics = readInto(scratch, bytes, source ?? "<buffer>", options);
  return { workbook: scratch, diagnostics };
}

/**
 * The read's `zip` limits, applied to the compound file's streams — see `XlsReadInput.zip`. Checked once the directory
 * is read rather than while each chain is assembled: the streams are views of `bytes` where they are contiguous, and a
 * scattered one is never longer than the file, so what the limits guard is what the reader goes on to decode.
 */
function checkStreamLimits(
  entries: ReturnType<typeof readCfb>,
  zip: ContainerReadOptions | undefined
): void {
  const limits = containerReadLimits(zip);
  if (entries.length > limits.maxEntries) {
    throw new ExcelLimitExceededError("part", limits.maxEntries, { limit: "maxEntries" });
  }
  let total = 0;
  for (const entry of entries) {
    if (entry.data.length > limits.maxEntrySize) {
      throw new ExcelLimitExceededError(`stream "${entry.name}"`, limits.maxEntrySize, {
        limit: "maxEntrySize"
      });
    }
    total += entry.data.length;
    if (total > limits.maxTotalUncompressedSize) {
      throw new ExcelLimitExceededError("compound file", limits.maxTotalUncompressedSize, {
        limit: "maxTotalUncompressedSize"
      });
    }
  }
}

/** The root `Workbook` stream, refusing a container that does not hold a BIFF8 one. */
function workbookStream(
  bytes: Uint8Array,
  source: string,
  zip: ContainerReadOptions | undefined
): { stream: Uint8Array; hasVba: boolean; properties: XlsDocumentProperties } {
  let entries: ReturnType<typeof readCfb>;
  try {
    entries = readCfb(bytes, { views: true });
  } catch (error) {
    throw new ExcelPackageError(
      source,
      "damaged",
      `the compound file cannot be read: ${(error as Error).message}`,
      { cause: error }
    );
  }
  checkStreamLimits(entries, zip);
  const atRoot = (name: string) =>
    entries.find(entry => (entry.path ?? []).length === 0 && entry.name.toLowerCase() === name);
  const book = atRoot("workbook");
  if (book === undefined) {
    if (atRoot("book") !== undefined) {
      throw new ExcelUnsupportedFeatureError(
        "Read XLS",
        "the workbook is in the Excel 5.0/95 format (BIFF5), which this reader does not read. " +
          "Save it from Excel as an Excel 97-2003 workbook or as .xlsx."
      );
    }
    throw new ExcelPackageError(
      source,
      "not-a-workbook",
      "the compound file holds no Workbook stream, so it is not an Excel workbook"
    );
  }
  return {
    stream: book.data,
    hasVba: entries.some(entry => entry.path?.[0]?.toLowerCase() === "_vba_project_cur"),
    properties: readDocumentProperties(
      atRoot("\u0005summaryinformation")?.data,
      atRoot("\u0005documentsummaryinformation")?.data
    )
  };
}

function readInto(
  workbook: WorkbookData,
  bytes: Uint8Array,
  source: string,
  options: XlsReadInput
): XlsReadDiagnostics {
  const located = workbookStream(bytes, source, options.zip);
  let stream = located.stream;
  const where = `${source}: Workbook stream`;
  let globals = readGlobals(iterateBiffRecords(stream, where), where);
  if (globals.filePass !== undefined) {
    stream = decryptWorkbookStream(stream, globals.filePass, options.password, source);
    // Read again from the start, now that everything after `FilePass` is plaintext.
    const records = iterateBiffRecords(stream, where);
    globals = readGlobals(withoutFilePass(records), where);
  }

  const losses = createReadLosses();
  const lost = losses.lost;
  for (const entry of globals.lost) {
    dropFromWorkbook(losses, entry);
  }
  // Assigned as the XLSX reader assigns `docProps/core.xml` and `app.xml`: onto the workbook, field by field.
  Object.assign(workbook, located.properties);
  if (located.hasVba) {
    dropFromWorkbook(losses, "workbook: VBA project (macros)");
  }
  const unknownRecords = new Map<number, number>();
  const undecodedFormulas: string[] = [];
  const cachedOnlyFormulas: string[] = [];
  const sharedFormulaCells: string[] = [];
  /** The sheet each of `sharedFormulaCells` is on. */
  const sharedFormulaSheets: { id: number; name: string }[] = [];

  workbook.properties = { ...workbook.properties, date1904: globals.date1904 };
  if (globals.window !== undefined) {
    const { hidden, ...view } = globals.window;
    workbook.views = [{ ...view, visibility: hidden ? "hidden" : "visible" }] as never;
  }
  if (globals.structureLocked || globals.windowsLocked) {
    workbook.protection = {
      ...(globals.structureLocked ? { lockStructure: true } : {}),
      ...(globals.windowsLocked ? { lockWindows: true } : {}),
      ...(globals.passwordHash === 0
        ? {}
        : { workbookPassword: formatLegacyPasswordHash(globals.passwordHash) })
    } as never;
  }

  const styles = buildStyleTable({
    fonts: globals.fonts,
    formats: globals.formats,
    xfs: globals.xfs,
    styles: globals.styles,
    palette: globals.palette,
    xfExtensions: globals.xfExtensions
  });
  for (const named of styles.namedStyles) {
    const { name, keptFormatId, ...facets } = named;
    if (isNormalCellStyleName(name) || findCellStyleEntry(workbook, name) !== undefined) {
      continue;
    }
    addCellStyle(workbook, name, facets as never);
    if (keptFormatId !== undefined) {
      keepNumFmtId(findCellStyleEntry(workbook, name)!, keptFormatId);
    }
  }
  // Reported, but not dropped: the format id is kept and written back.
  for (const entry of styles.danglingFormats) {
    reportKept(losses, `workbook: ${entry}`);
  }
  if (styles.defaultFont !== undefined) {
    workbook._defaultFont = styles.defaultFont;
  }
  const formats = new XlsFormats(styles);
  workbook._defaultStyle = formats.defaultFormat();
  workbook._normalStyle = styles.normalFormat;

  const sheetNames = globals.sheets.map(sheet => sheet.name);
  const context: XlsFormulaContext = {
    sheetNames,
    externSheets: globals.externSheets,
    supBooks: globals.supBooks,
    names: globals.names.map(name => ({
      name: name.name,
      ...(name.sheetIndex === undefined ? {} : { sheetIndex: name.sheetIndex }),
      ...(name.rgce.length === 0 ? { empty: true } : {})
    }))
  };

  // Defined names. Decoded against the anchor A1: a name's relative references are offsets from the cell that uses
  // it, and Excel's text for one is written as though that cell were A1.
  const printNames: { name: string; sheetIndex: number; ranges: string[] }[] = [];
  /** Each sheet's `_FilterDatabase` — the range of its autofilter, which `AutoFilterInfo` says it has. */
  const filterRanges = new Map<number, string>();
  const definedNames: {
    name: string;
    ranges: never[];
    rawText: string;
    localSheetId?: number;
    hidden?: true;
  }[] = [];
  for (const name of globals.names) {
    if (name.name.toLowerCase().startsWith("_xlfn.")) {
      // The hidden name a post-2003 function is called through — part of how BIFF8 spells the call, not a name of
      // the workbook's. XLSX has no such name.
      continue;
    }
    if (name.rgce.length === 0) {
      // Reported, not dropped: a name that defines nothing has nothing a write could lose, and a formula naming it
      // keeps the name — every writer gives such a formula the empty name back, as Excel does — as the XLSB reader
      // treats the same record.
      reportKept(losses, `${name.name}: defined name with no definition`);
      continue;
    }
    let text: string;
    try {
      text = decodeFormula(
        name.rgce,
        name.extra,
        {
          ...context,
          origin: { row: 0, col: 0 },
          role: "name",
          ...(name.sheetIndex === undefined ? {} : { sheetIndex: name.sheetIndex })
        },
        `${where} name ${name.name}`
      );
    } catch (error) {
      if (!isUndecodable(error)) {
        throw error;
      }
      dropFromWorkbook(losses, `${name.name}: defined name whose definition could not be decoded`);
      continue;
    }
    if (name.name === "_xlnm._FilterDatabase" && name.sheetIndex !== undefined) {
      filterRanges.set(name.sheetIndex, text.slice(text.lastIndexOf("!") + 1).replaceAll("$", ""));
    }
    if (isPrintName(name.name) && name.sheetIndex !== undefined) {
      printNames.push({
        name: name.name,
        sheetIndex: name.sheetIndex,
        ranges: splitPrintAreaInput(text).map(range =>
          name.name === "_xlnm.Print_Area" ? printAreaRange(range) : range
        )
      });
      continue;
    }
    definedNames.push({
      name: name.name,
      ranges: [],
      rawText: text,
      ...(name.sheetIndex === undefined ? {} : { localSheetId: name.sheetIndex }),
      ...(name.hidden ? { hidden: true as const } : {})
    });
  }
  loadDefinedNamesModel(getDefinedNames(workbook), definedNames);

  const policy = options.formulas === "cached" ? "cached" : "preserve";
  const blips = globals.drawingGroup === undefined ? [] : readBlipStore(globals.drawingGroup);
  /** The model's image id of each BLIP already added, so a picture shown twice is stored once. */
  const imageIds = new Map<number, number>();
  for (const [index, entry] of globals.sheets.entries()) {
    const worksheet = addWorksheet(workbook, entry.name, { state: entry.state });
    const sheet = { id: worksheet.id, name: entry.name };
    const records = iterateBiffRecords(
      stream.subarray(entry.offset),
      `${where} at ${entry.offset}`
    );
    const bof = records.next();
    if (bof.done === true || bof.value.id !== BiffId.Bof) {
      dropFromSheet(
        losses,
        sheet,
        `${entry.name}: the sheet's records could not be found, read as an empty worksheet`
      );
      continue;
    }
    const type = bof.value.fragments[0][2] | (bof.value.fragments[0][3] << 8);
    if (type !== BofType.Worksheet || entry.kind !== "worksheet") {
      const kind =
        entry.kind === "chart" || type === BofType.Chart
          ? "chartsheet"
          : entry.kind === "macro"
            ? "macro sheet"
            : entry.kind === "vbModule"
              ? "VBA module sheet"
              : `substream of type 0x${type.toString(16)}`;
      dropFromSheet(losses, sheet, `${entry.name}: ${kind} read as an empty worksheet`);
      continue;
    }
    const applier = new SheetApplier(worksheet, entry.name, formats, globals, sharedFormulaCells);
    const read = readWorksheet(
      records,
      entry.name,
      globals.sharedStrings,
      { ...context, sheetIndex: index },
      {
        formulas: policy,
        collapseBlanks: options.blankCells === "collapse",
        date1904: globals.date1904,
        palette: globals.palette,
        onCell: (cell, sheet) => applier.cell(cell, sheet),
        ...(options.maxRows === undefined ? {} : { maxRows: options.maxRows }),
        ...(options.maxCols === undefined ? {} : { maxCols: options.maxCols })
      }
    );
    if (options.formulas === "error" && read.undecodedFormulas.length > 0) {
      throw new XlsFormulaDecodeError(entry.name, read.undecodedFormulas, source);
    }
    for (const [id, count] of read.unknownRecords) {
      unknownRecords.set(id, (unknownRecords.get(id) ?? 0) + count);
    }
    appendAll(
      undecodedFormulas,
      read.undecodedFormulas.map(address => `${entry.name}!${address}`)
    );
    appendAll(
      cachedOnlyFormulas,
      read.cachedOnlyFormulas.map(address => `${entry.name}!${address}`)
    );
    for (const address of read.undecodedFormulas) {
      dropFromSheet(losses, sheet, `${entry.name}!${address}: formula expression`);
    }
    for (const item of read.lost) {
      dropFromSheet(losses, sheet, item);
    }
    applier.formats(read);
    applySheet(worksheet, entry.name, read, formats, globals, sharedFormulaCells);
    // As the XLSX and XLSB readers do: a setting the format rules out is read as absent and kept as read, so the
    // next write — which checks every setting — never refuses something the caller did not set.
    for (const item of setAsideInvalidSheetSettings(entry.name, worksheet)) {
      dropFromSheet(losses, sheet, item);
    }
    while (sharedFormulaSheets.length < sharedFormulaCells.length) {
      sharedFormulaSheets.push(sheet);
    }
    for (const picture of read.pictures) {
      const blip = blips[picture.blip - 1];
      if (blip === undefined) {
        dropFromSheet(
          losses,
          sheet,
          `${entry.name}: a picture in a format the model cannot hold (a metafile, DIB or TIFF, or one stored outside the workbook stream)`
        );
        continue;
      }
      let imageId = imageIds.get(picture.blip);
      if (imageId === undefined) {
        imageId = addWorkbookImage(workbook, {
          buffer: blip.data,
          extension: blip.extension
        } as never);
        imageIds.set(picture.blip, imageId);
      }
      addImage(worksheet, imageId, {
        tl: picture.tl,
        br: picture.br,
        ...(picture.editAs === undefined ? {} : { editAs: picture.editAs })
      });
    }
    if (read.autoFilter === true) {
      const range = filterRanges.get(index);
      if (range === undefined) {
        dropFromSheet(
          losses,
          sheet,
          `${entry.name}: autofilter whose range (the sheet's _FilterDatabase name) is missing`
        );
      } else {
        worksheet.autoFilter = range as never;
      }
    }
  }

  const sheets = getWorksheets(workbook);
  for (const named of printNames) {
    const worksheet = sheets[named.sheetIndex];
    if (worksheet === undefined) {
      dropFromWorkbook(losses, `${named.name}: names a sheet the workbook does not have`);
      continue;
    }
    const setup = (worksheet.pageSetup ?? {}) as PrintSetup;
    applyPrintName(setup, named.name, named.ranges);
    worksheet.pageSetup = setup as never;
  }
  sharedFormulaCells.forEach((address, index) => {
    dropFromSheet(
      losses,
      sharedFormulaSheets[index]!,
      `${address}: shared formula whose master is missing`
    );
  });
  // What every later write reports again — see `WorkbookCore._droppedWhenRead`.
  workbook._droppedWhenRead = losses.dropped;
  return {
    unreadRecords: new Map(),
    unknownRecords,
    undecodedFormulas,
    cachedOnlyFormulas,
    sharedFormulaCells,
    lost
  };
}

/**
 * One print-area range as the XLSX reader gives it: no sheet prefix (the name's sheet is the one it applies to), no
 * `$`, and a single cell as a one-cell range.
 */
function printAreaRange(range: string): string {
  const body = range.slice(range.lastIndexOf("!") + 1).replaceAll("$", "");
  return body.includes(":") ? body : `${body}:${body}`;
}

/** The records of a decrypted stream, less its `FilePass`, so the globals read through as though it were plain. */
function* withoutFilePass(records: Iterable<BiffRecord>): Generator<BiffRecord> {
  for (const record of records) {
    if (record.id !== BiffId.FilePass) {
      yield record;
    }
  }
}

/**
 * Puts a sheet's cells into its worksheet as the sheet reader hands them over, so a sheet's cells are never all held
 * at once beside the model.
 *
 * Column and row formatting goes in before the cells it covers: `Column.setStyle` and `Row.setStyle` reach every cell
 * already there, so applying them after would overwrite the format each cell names for itself. Every `ColInfo` and
 * `Row` record precedes the cells of its block, so applying the ones read so far before each cell keeps that order.
 */
class SheetApplier {
  private columnsApplied = 0;
  private rowsApplied = 0;
  /** The shared and array formula masters handed over so far, by `row:col`. */
  private readonly masters = new Map<string, XlsReadCell>();

  constructor(
    private readonly worksheet: Worksheet,
    private readonly sheetName: string,
    private readonly formatTable: XlsFormats,
    private readonly globals: XlsGlobals,
    private readonly sharedFormulaCells: string[]
  ) {}

  cell(cell: XlsReadCell, sheet: XlsReadSheet): void {
    this.formats(sheet);
    if (cell.shareType !== undefined) {
      this.masters.set(`${cell.row}:${cell.col}`, cell);
    }
    applyCell(
      this.worksheet,
      this.sheetName,
      cell,
      this.formatTable,
      this.globals.date1904,
      this.masters,
      this.sharedFormulaCells
    );
  }

  /** Apply the column and row formatting read since the last call. */
  formats(sheet: XlsReadSheet): void {
    const { worksheet, formatTable: formats } = this;
    for (; this.columnsApplied < sheet.columns.length; this.columnsApplied++) {
      applyColumn(worksheet, sheet.columns[this.columnsApplied], formats);
    }
    for (; this.rowsApplied < sheet.rows.length; this.rowsApplied++) {
      const row = sheet.rows[this.rowsApplied];
      if (row.xf === undefined) {
        continue;
      }
      const style = formats.styleAt(row.xf);
      if (style !== undefined) {
        setRowStyle(worksheet, row.row + 1, style);
      }
      const keptId = formats.keptIdAt(row.xf);
      if (keptId !== undefined) {
        keepOwnNumFmtId(worksheetRow(worksheet, row.row + 1).style, keptId);
      }
    }
  }
}

function applyColumn(
  worksheet: Worksheet,
  column: XlsReadSheet["columns"][number],
  formats: XlsFormats
): void {
  for (let index = column.first + 1; index <= column.last + 1; index++) {
    setColumnWidth(worksheet, index, column.width);
    const style = formats.styleAt(column.xf);
    if (style !== undefined) {
      setColumnStyle(worksheet, index, style);
    }
    const keptId = formats.keptIdAt(column.xf);
    if (keptId !== undefined) {
      keepOwnNumFmtId(worksheetColumn(worksheet, index).style, keptId);
    }
    const target = worksheetColumn(worksheet, index) as unknown as Record<string, unknown>;
    if (!column.customWidth) {
      target.customWidth = false;
    }
    if (column.hidden) {
      target.hidden = true;
    }
    if (column.bestFit) {
      target.bestFit = true;
    }
    if (column.outlineLevel > 0) {
      target.outlineLevel = column.outlineLevel;
    }
    if (column.collapsed) {
      target.collapsed = true;
    }
  }
}

/** Put the rest of one sheet's records into its worksheet, once its cells are in. */
function applySheet(
  worksheet: Worksheet,
  sheetName: string,
  read: XlsReadSheet,
  formats: XlsFormats,
  globals: XlsGlobals,
  sharedFormulaCells: string[]
): void {
  // A collapsed blank a note or a hyperlink lands on is not a blank: it is given its cell back, style and all, as
  // `"keep"` would have read it, before the annotation is attached.
  const annotated: { row: number; column: number }[] = [];
  if (read.styledBlanks.length > 0) {
    for (const note of read.notes) {
      annotated.push({ row: note.row, column: note.col });
    }
    for (const link of read.hyperlinks) {
      const range = decodeRange(link.ref);
      for (let row = range.s.r; row <= range.e.r; row++) {
        for (let column = range.s.c; column <= range.e.c; column++) {
          annotated.push({ row, column });
        }
      }
    }
  }
  const { ranges: styledBlanks, taken } = takeStyledBlanks(read.styledBlanks, annotated);
  for (const { cell, range } of taken) {
    formats.apply(worksheet, encodeCell({ r: cell.row, c: cell.column }), range.styleIndex);
  }
  if (styledBlanks.length > 0) {
    setStyledBlankRanges(
      worksheet,
      styledBlanks.map(range => ({
        firstRow: range.firstRow,
        lastRow: range.lastRow,
        firstColumn: range.firstColumn,
        lastColumn: range.lastColumn,
        style: formats.styleWithKeptFormat(range.styleIndex)
      }))
    );
  }

  const pixels = sheetPixels(read);
  for (const note of read.notes) {
    cellSetComment(
      getCell(worksheet, note.row + 1, note.col + 1),
      noteAsRead(
        {
          texts:
            note.runs.length === 0 ? [{ text: note.text }] : formats.richText(note.text, note.runs),
          // The box's size, which is what the model holds of its geometry (VML's `width` / `height`) — unless it is the
          // box Excel gives a new note, two columns by four rows, which a write reproduces without being told.
          ...(note.anchor === undefined || isDefaultNoteBox(note.anchor)
            ? {}
            : anchorSizePoints(note.anchor, pixels))
        } as never,
        note.author === "" ? undefined : note.author
      )
    );
  }

  // A link annotates its range and leaves the values alone — through the rule every reader shares
  // (`core/hyperlink.ts`), so a linked number stays a number and an empty cell is not given the URL as text.
  for (const link of read.hyperlinks) {
    attachHyperlink(worksheet, {
      ref: normalizeLinkRef(link.ref),
      ...(link.target === undefined ? {} : { target: link.target }),
      ...(link.location === undefined ? {} : { location: link.location }),
      ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
      ...(link.display === undefined ? {} : { display: link.display })
    });
  }

  for (const range of read.merges) {
    mergeCells(worksheet, range);
  }

  for (const row of read.rows) {
    if (row.height !== undefined) {
      setRowHeight(worksheet, row.row + 1, row.height);
    }
    const target = worksheetRow(worksheet, row.row + 1) as unknown as Record<string, unknown>;
    if (row.outlineLevel > 0) {
      target.outlineLevel = row.outlineLevel;
    }
    if (row.collapsed) {
      target.collapsed = true;
    }
    if (row.hidden) {
      target.hidden = true;
    }
  }

  // The rule's formulae are relative to the top-left of all its ranges; each entry the model keeps is relative to
  // its own, so a relative reference is slid to every range it is stored under, as the XLSB reader does.
  for (const validation of read.validations) {
    const anchor = validationAnchor(validation.ranges);
    for (const reference of validation.ranges) {
      const corner = validationAnchor([reference]);
      const rule =
        anchor === undefined || corner === undefined
          ? validation.rule
          : (slideValidation(validation.rule, anchor, corner) ?? validation.rule);
      dataValidationAdd(worksheet.dataValidations, reference, rule);
    }
  }

  for (const block of read.conditionalFormats) {
    if (block.rules.length > 0) {
      addConditionalFormatting(worksheet, { ref: block.ref, rules: block.rules });
    }
  }

  if (read.view !== undefined) {
    const { frozen, split, ...settings } = read.view;
    worksheet.views = [
      frozen !== undefined
        ? {
            ...settings,
            state: "frozen",
            xSplit: frozen.columns,
            ySplit: frozen.rows,
            topLeftCell: frozen.topLeft
          }
        : split !== undefined
          ? {
              ...settings,
              state: "split",
              xSplit: split.x,
              ySplit: split.y,
              topLeftCell: split.topLeft
            }
          : { state: "normal", ...settings }
    ] as never;
  }

  if (read.protection !== undefined) {
    worksheet.sheetProtection = sheetProtection(read.protection) as never;
  }

  const properties: Record<string, unknown> = { ...worksheet.properties };
  if (read.tabColor !== undefined) {
    properties.tabColor = read.tabColor;
  }
  if (read.defaultRowHeight !== undefined) {
    properties.defaultRowHeight = read.defaultRowHeight;
  }
  if (read.standardWidth !== undefined) {
    // `StandardWidth` is the default column width with its padding, which is what XLSX's `defaultColWidth` holds.
    properties.defaultColWidth = read.standardWidth;
  }
  if (read.outlineProperties !== undefined && Object.keys(read.outlineProperties).length > 0) {
    properties.outlineProperties = {
      summaryBelow: read.outlineProperties.summaryBelow ?? true,
      summaryRight: read.outlineProperties.summaryRight ?? true
    };
  }
  worksheet.properties = properties as never;

  if (read.pageSetup !== undefined || read.margins !== undefined || read.fitToPage === true) {
    const { firstPageNumber, ...setup } = read.pageSetup ?? {};
    worksheet.pageSetup = {
      ...worksheet.pageSetup,
      ...setup,
      ...(firstPageNumber === undefined ? {} : { firstPageNumber, useFirstPageNumber: true }),
      ...(read.fitToPage === true ? { fitToPage: true } : {}),
      ...(read.margins === undefined
        ? {}
        : { margins: { ...worksheet.pageSetup?.margins, ...read.margins } })
    } as never;
  }
  if (read.header !== undefined || read.footer !== undefined) {
    worksheet.headerFooter = {
      ...worksheet.headerFooter,
      ...(read.header === undefined ? {} : { oddHeader: read.header }),
      ...(read.footer === undefined ? {} : { oddFooter: read.footer })
    } as never;
  }
  const extra = read.extraHeaders;
  if (
    extra !== undefined &&
    (extra.differentOddEven ||
      extra.differentFirst ||
      Object.keys(extra).some(key => key.endsWith("Header") || key.endsWith("Footer")))
  ) {
    worksheet.headerFooter = { ...worksheet.headerFooter, ...extra } as never;
  } else if (extra !== undefined && (!extra.scaleWithDoc || !extra.alignWithMargins)) {
    // Only what differs from the model's default (both on), so a sheet that sets nothing reads as setting nothing.
    worksheet.headerFooter = {
      ...worksheet.headerFooter,
      ...(extra.scaleWithDoc ? {} : { scaleWithDoc: false }),
      ...(extra.alignWithMargins ? {} : { alignWithMargins: false })
    } as never;
  }
  if (read.rowBreaks.length > 0) {
    worksheet.rowBreaks = [...read.rowBreaks] as never;
  }
  if (read.columnBreaks.length > 0) {
    worksheet.colBreaks = [...read.columnBreaks] as never;
  }
}

function applyCell(
  worksheet: Worksheet,
  sheetName: string,
  cell: XlsReadCell,
  formats: XlsFormats,
  date1904: boolean,
  masters: ReadonlyMap<string, XlsReadCell>,
  sharedFormulaCells: string[]
): void {
  const address = encodeCell({ r: cell.row, c: cell.col });
  const value = (): string | number | boolean | Date | null =>
    typeof cell.value === "number" && formats.showsDate(cell.xf)
      ? excelToDateIfInRange(cell.value, date1904)
      : cell.value;
  const result = () => (cell.isError === true ? { error: cell.value } : (value() ?? undefined));

  if (cell.master !== undefined) {
    const master = masters.get(`${cell.master.row}:${cell.master.col}`);
    if (master?.shareType === "shared" && master.formula !== undefined) {
      // A follower of a shared formula: the model's form is the master's address, as the XLSX reader produces.
      setValue(worksheet, address, {
        sharedFormula: encodeCell({ r: master.row, c: master.col }),
        result: result()
      } as never);
      markStoredOrdinaryFormula(getCell(worksheet, address)._value.model);
    } else {
      // One cell of an array formula is a value; the master carries the formula and its range. A follower whose
      // master was not decoded keeps its cached value.
      if (master === undefined) {
        sharedFormulaCells.push(`${sheetName}!${address}`);
      }
      setValue(
        worksheet,
        address,
        (cell.isError === true ? { error: cell.value } : value()) as never
      );
    }
    formats.apply(worksheet, address, cell.xf);
    return;
  }

  if (cell.formula !== undefined) {
    setValue(worksheet, address, {
      formula: cell.formula,
      result: result(),
      ...(cell.shareType === undefined ? {} : { shareType: cell.shareType }),
      ...(cell.ref === undefined ? {} : { ref: cell.ref })
    } as never);
    if (cell.shareType !== "array") {
      markStoredOrdinaryFormula(getCell(worksheet, address)._value.model);
    }
    formats.apply(worksheet, address, cell.xf);
    return;
  }

  if (cell.runs !== undefined && typeof cell.value === "string") {
    setValue(worksheet, address, { richText: formats.richText(cell.value, cell.runs) } as never);
    formats.apply(worksheet, address, cell.xf);
    return;
  }
  if (cell.isError === true) {
    setValue(worksheet, address, { error: cell.value } as never);
    formats.apply(worksheet, address, cell.xf);
    return;
  }
  if (cell.value !== null) {
    setValue(worksheet, address, value());
  }
  formats.apply(worksheet, address, cell.xf);
}

/**
 * The style table seen from a cell: which XF is the default, what a format sets beyond it, and whether it shows a
 * date — the rules the XLSB reader applies to its table, with BIFF8's default XF at 15 rather than 0.
 */
class XlsFormats {
  private readonly cache = new Map<number, Partial<Style> | undefined>();
  private readonly cellCache = new Map<number, Partial<Style> | undefined>();
  private defaultCache: { value: Partial<Style> | undefined } | undefined;

  constructor(private readonly styles: StyleTable) {}

  /** The kept built-in number-format id of a format, when it has no code. */
  keptIdAt(xf: number): number | undefined {
    return xf === DEFAULT_CELL_XF ? undefined : this.styles.keptFormatIds[xf];
  }

  showsDate(xf: number): boolean {
    return showsDate(this.styles.numberFormats[xf], this.styles.keptFormatIds[xf]);
  }

  /** The default cell format as what it sets beyond a cell with no format. */
  defaultFormat(): Partial<Style> | undefined {
    if (this.defaultCache === undefined) {
      const own = this.facets(DEFAULT_CELL_XF);
      const kept = this.styles.keptFormatIds[DEFAULT_CELL_XF];
      const value = kept === undefined ? own : { ...own };
      if (kept !== undefined && value !== undefined) {
        keepNumFmtId(value, kept);
      }
      this.defaultCache = { value };
    }
    return this.defaultCache.value;
  }

  /** The style a cell, row or column naming `xf` has of its own; `undefined` for the default format. */
  styleAt(xf: number): Partial<Style> | undefined {
    if (xf === DEFAULT_CELL_XF) {
      return undefined;
    }
    if (!this.cache.has(xf)) {
      const style = this.facets(xf) ?? {};
      const styleName = this.styles.styleNames[xf];
      statePlainFacets(
        style,
        (styleName === undefined
          ? undefined
          : this.styles.namedFormats.get(excelNameKey(styleName))) ?? this.defaultFormat(),
        {
          font: this.styles.defaultFont ?? {},
          fill: { type: "pattern", pattern: "none" },
          border: {}
        },
        this.styles.keptFormatIds[xf]
      );
      this.cache.set(xf, Object.keys(style).length === 0 ? undefined : style);
    }
    return this.cache.get(xf);
  }

  /** A styled blank range's style: {@link styleAt}, with the kept number-format id beside it. */
  styleWithKeptFormat(xf: number): Partial<Style> {
    const style: Partial<Style> = { ...this.styleAt(xf) };
    const keptId = this.keptIdAt(xf);
    if (keptId !== undefined) {
      keepNumFmtId(style, keptId);
    }
    return style;
  }

  /**
   * Give a cell the format `xf` — all of it, as a BIFF cell record names its whole format — with its kept
   * number-format id where it has no code. Cells naming one format share one style object, as the XLSX reader's do.
   */
  apply(worksheet: Worksheet, address: string, xf: number): void {
    const style = this.cellStyleAt(xf);
    const cell = style === undefined ? findCell(worksheet, address) : getCell(worksheet, address);
    if (cell !== undefined) {
      shareCellStyle(cell, style);
    }
  }

  /** {@link styleAt} with the kept number-format id a format without a code carries; one object per format. */
  private cellStyleAt(xf: number): Partial<Style> | undefined {
    if (!this.cellCache.has(xf)) {
      const style = this.styleAt(xf);
      const keptId = this.keptIdAt(xf);
      if (keptId === undefined || this.styles.numberFormats[xf] !== undefined) {
        this.cellCache.set(xf, style);
      } else {
        const kept: Partial<Style> = { ...style };
        keepNumFmtId(kept, keptId);
        this.cellCache.set(xf, kept);
      }
    }
    return this.cellCache.get(xf);
  }

  /** A rich string's runs as the model's segments; text before the first run takes the cell's own font. */
  richText(
    text: string,
    runs: readonly (readonly [number, number])[]
  ): { text: string; font?: Partial<Font> }[] {
    const segments: { text: string; font?: Partial<Font> }[] = [];
    if (runs[0] !== undefined && runs[0][0] > 0) {
      segments.push({ text: text.slice(0, runs[0][0]) });
    }
    runs.forEach(([at, ifnt], position) => {
      const end = runs[position + 1]?.[0] ?? text.length;
      if (end <= at) {
        return;
      }
      const font = ifnt === 0 ? undefined : this.styles.fontTable[ifnt];
      segments.push({ text: text.slice(at, end), ...(font === undefined ? {} : { font }) });
    });
    return segments;
  }

  private facets(xf: number): Partial<Style> | undefined {
    const { styles } = this;
    const styleName = styles.styleNames[xf];
    const style: Partial<Style> = {
      ...(styles.numberFormats[xf] === undefined ? {} : { numFmt: styles.numberFormats[xf] }),
      ...(styles.fonts[xf] === undefined ? {} : { font: styles.fonts[xf] }),
      ...(styles.fills[xf] === undefined ? {} : { fill: styles.fills[xf] }),
      ...(styles.borders[xf] === undefined ? {} : { border: styles.borders[xf] }),
      ...(styles.alignments[xf] === undefined ? {} : { alignment: styles.alignments[xf] }),
      ...(styles.protections[xf] === undefined ? {} : { protection: styles.protections[xf] }),
      ...(styleName === undefined ? {} : { styleName })
    };
    return Object.keys(style).length === 0 ? undefined : style;
  }
}

/**
 * The model's sheet protection from BIFF8's records. The model follows XLSX: `objects`, `scenarios` and the two
 * selections are allowed unless set `false`; every other action is refused unless set `true`. `EnhancedProtection`
 * ([MS-XLS] 2.5.104) sets a bit for each action it *allows*.
 */
function sheetProtection(
  protection: NonNullable<XlsReadSheet["protection"]>
): Record<string, boolean | string> {
  const model: Record<string, boolean | string> = { sheet: true };
  const legacy = formatLegacyPasswordHash(protection.password);
  if (legacy !== undefined) {
    model.legacyPasswordHash = legacy;
  }
  const allowed = protection.allowed;
  if (protection.objects || (allowed !== undefined && (allowed & 0x0001) === 0)) {
    model.objects = false;
  }
  if (protection.scenarios || (allowed !== undefined && (allowed & 0x0002) === 0)) {
    model.scenarios = false;
  }
  if (allowed === undefined) {
    return model;
  }
  const granted = [
    [0x0004, "formatCells"],
    [0x0008, "formatColumns"],
    [0x0010, "formatRows"],
    [0x0020, "insertColumns"],
    [0x0040, "insertRows"],
    [0x0080, "insertHyperlinks"],
    [0x0100, "deleteColumns"],
    [0x0200, "deleteRows"],
    [0x0800, "sort"],
    [0x1000, "autoFilter"],
    [0x2000, "pivotTables"]
  ] as const;
  for (const [bit, name] of granted) {
    if ((allowed & bit) !== 0) {
      model[name] = true;
    }
  }
  if ((allowed & 0x0400) === 0) {
    model.selectLockedCells = false;
  }
  if ((allowed & 0x4000) === 0) {
    model.selectUnlockedCells = false;
  }
  return model;
}

/** Make the kept `id` a row's or column's number format, in place of any code it had. */
function keepOwnNumFmtId(style: Partial<Style>, id: number): void {
  delete style.numFmt;
  keepNumFmtId(style, id);
}

/** A sheet's column widths and row heights in pixels, as its records state them, for measuring a note's box. */
function sheetPixels(read: XlsReadSheet): SheetPixels {
  // `DefColWidth` counts characters without the padding Excel adds and rounds up to a multiple of 8 pixels.
  const defaultColumn =
    read.standardWidth !== undefined
      ? columnWidthPixels(read.standardWidth)
      : Math.ceil(((read.defaultColWidth ?? 8) * 7 + 5) / 8) * 8;
  return {
    column: index => {
      const column = read.columns.find(entry => entry.first <= index && index <= entry.last);
      return column === undefined
        ? defaultColumn
        : column.hidden
          ? 0
          : columnWidthPixels(column.width);
    },
    row: index => rowHeightPixels(read.rowHeights.get(index) ?? read.defaultRowPoints ?? 15)
  };
}

/** Whether a note's box spans what Excel gives a new note: two columns and four rows. */
function isDefaultNoteBox(anchor: NoteAnchor): boolean {
  return anchor.col2 - anchor.col1 === 2 && anchor.row2 - anchor.row1 === 4;
}
