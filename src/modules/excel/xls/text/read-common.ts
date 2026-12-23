/**
 * What the two text-workbook readers (HTML tables and SpreadsheetML 2003) share: their options and their report.
 *
 * Both follow the XLSB reader's contract: the file is read into a scratch workbook through the same APIs a caller
 * would use and handed back as `{ workbook, diagnostics }`; `readXlsInto` (`core/workbook-format.ts`) decides
 * `unsupported: "error"` against those losses **before** anything is applied, so a rejected or failed read leaves the
 * caller's workbook as it was.
 */

import { ErrorValue } from "@excel/core/enums";
import { dropFromSheet, dropFromWorkbook, type DroppedWhenRead } from "@excel/core/unsupported";
import type { WorkbookData } from "@excel/core/workbook-core";
import { ExcelLimitExceededError } from "@excel/errors";
import { knownErrorTexts } from "@excel/xlsb/error-values";

/** Excel's grid: the last row and column a cell can have. */
export const MAX_SHEET_ROWS = 1048576;
export const MAX_SHEET_COLS = 16384;

/**
 * Every error value a cell can hold, upper case: the eight a binary file can encode and the dynamic-array ones
 * (`#SPILL!`, `#CALC!`) a text file can name.
 */
export const ERROR_TEXTS: ReadonlySet<string> = new Set([
  ...knownErrorTexts(),
  ...Object.values(ErrorValue)
]);

/** The options of a workbook read the text readers act on. */
export interface TextWorkbookReadInput {
  /**
   * Refuse a sheet holding more rows than this (`ExcelLimitExceededError`, `limit: "maxRows"`), counted as every reader
   * counts them — see `core/read-holdings`.
   */
  readonly maxRows?: number;
  /** Refuse a sheet holding more rows with no cell than this (`limit: "maxEmptyRows"`), likewise. */
  readonly maxEmptyRows?: number;
  /** Refuse a sheet with a row of more cells than this (`ExcelLimitExceededError`, `limit: "maxCols"`), likewise. */
  readonly maxCols?: number;
  /**
   * The name of the one sheet an HTML file becomes when the page does not name it. Default `"Sheet1"`. A page that
   * carries Excel's island (`<x:ExcelWorksheet><x:Name>`) is named by it, as Excel names it; its `<title>` is the
   * workbook's title, never the sheet's.
   *
   * Excel names the sheet after the file (`statement.xls` opens as a sheet named `statement`). That is not the
   * default here because a read from bytes has no file name, and the same bytes should not read differently depending
   * on which entry point they came through; a caller who wants Excel's behaviour passes the base name. A name Excel
   * would refuse (too long, or containing `[]:*?/\`) is refused by the workbook as it would be anywhere else.
   * SpreadsheetML names its own sheets and ignores this.
   */
  readonly sheetName?: string;
  /** `"error"` refuses a read that lost content, listing it on the error's `items`. Default `"ignore"`. */
  readonly unsupported?: "error" | "ignore";
}

/** What a text read could not carry into the workbook. */
export interface TextWorkbookReadDiagnostics {
  /** The text encoding the bytes were read in (`"utf-8"`, `"windows-1252"`, `"gbk"`, …). */
  readonly encoding: string;
  /** Content that did not reach the workbook, as `Sheet!A1: reason`, `Sheet: reason` or `reason`. */
  readonly lost: readonly string[];
  /** Elements the reader does not interpret, counted by name — not losses, but what it passed over. */
  readonly unknownElements: ReadonlyMap<string, number>;
}

/** A read's diagnostics while they are collected; {@link finishReport} hands them out. */
export interface TextReadReport {
  encoding: string;
  readonly lost: string[];
  /**
   * The entries of `lost` that are content the workbook no longer has — a conditional format, a sheet's protection, a
   * formula reference turned into `#REF!` — as opposed to what the read reports but keeps: text that did not parse as
   * the number or date it was typed as (kept as the text), an unrecognised encoding label (read in a fallback), a
   * printer preference the model has no field for. Only these are remembered as
   * `WorkbookCore._droppedWhenRead`, so an unedited file of the second kind can still be written.
   */
  readonly dropped: DroppedWhenRead[];
  readonly unknownElements: Map<string, number>;
}

export function createReport(): TextReadReport {
  return { encoding: "utf-8", lost: [], dropped: [], unknownElements: new Map() };
}

/**
 * Report content the read dropped — see {@link TextReadReport.dropped}. `sheet` is the sheet it was on, with the name
 * `entry` is worded under; without one the content belonged to the workbook.
 */
export function reportDropped(
  report: TextReadReport,
  entry: string,
  sheet?: { readonly id: number; readonly name: string }
): void {
  const losses = { lost: report.lost, dropped: report.dropped };
  if (sheet === undefined) {
    dropFromWorkbook(losses, entry);
  } else {
    dropFromSheet(losses, sheet, entry);
  }
}

/** Count an element the reader passed over. */
export function countUnknown(report: TextReadReport, name: string): void {
  report.unknownElements.set(name, (report.unknownElements.get(name) ?? 0) + 1);
}

/**
 * The read's diagnostics, after remembering on `workbook` what it dropped so every later write reports it — see
 * `WorkbookCore._droppedWhenRead`. Call before taking the workbook's model.
 */
export function finishReport(
  report: TextReadReport,
  workbook: WorkbookData
): TextWorkbookReadDiagnostics {
  workbook._droppedWhenRead = report.dropped;
  return { encoding: report.encoding, lost: report.lost, unknownElements: report.unknownElements };
}

/**
 * Refuse a row or column past Excel's grid (1,048,576 × 16,384).
 *
 * A position, not a count, and only the grid's: the read's `maxRows` / `maxCols` count what the sheet holds, as every
 * other reader counts them, through `core/read-holdings`. They used to be compared with the position too, so a
 * SpreadsheetML sheet whose one row was `ss:Index="5000"` was refused under `maxRows: 100` — and the same sheet saved
 * as XLSX was not.
 */
export function checkGrid(row: number, col: number): void {
  if (row > MAX_SHEET_ROWS) {
    throw new ExcelLimitExceededError("row", MAX_SHEET_ROWS);
  }
  if (col > MAX_SHEET_COLS) {
    throw new ExcelLimitExceededError("column", MAX_SHEET_COLS);
  }
}

/**
 * How many cells a sheet's merges may make. A merge holds a cell only for a covered slot with something of its own,
 * but a top-left cell with a format gives every slot its style, and so a cell: a text file can name, in a few bytes, a
 * formatted range that would take more memory than the machine has (`rowspan="0"` down a long table,
 * `ss:MergeAcross="16383" ss:MergeDown="1048575"`); that is refused before the merge past it builds any of it, and an
 * HTML page's before any of its merges does. `mergeCellCount` (`core/worksheet-core`) counts them.
 */
export const MAX_MERGED_CELLS = 1 << 22;

/** Refuse a sheet whose merges would make more than {@link MAX_MERGED_CELLS} cells. */
export function checkMergedCells(cells: number): void {
  if (cells > MAX_MERGED_CELLS) {
    throw new ExcelLimitExceededError("merged cell", MAX_MERGED_CELLS);
  }
}
