/**
 * How a write refuses content it cannot carry — one function, for both containers.
 *
 * **A leaf on purpose.** This used to live in `core/workbook-format.ts`, which statically imports the XLSB writer; the
 * XLSX writer needed the same refusal and importing it from there would have closed a cycle (`xlsx` → `workbook-format`
 * → `xlsb/write/package` → `xlsx`). Splitting the one function out is cheaper than either duplicating it or restructuring
 * two writers, and it depends on nothing but the error class.
 *
 * **Why it has to be shared at all.** `WorkbookWriteOptions.unsupported` is declared for both formats, and until this
 * existed only the XLSB writer consulted it — so `{ format: "xlsx", unsupported: "error" }` was a guarantee that could
 * never fire. Two implementations of the refusal would have been free to differ about the default (`"error"`), about the
 * wording, and about whether an empty list is a refusal.
 */
import { ExcelUnsupportedFeatureError } from "@excel/errors";

/**
 * The shared refusal, so the two entry points cannot disagree about what a loss is.
 *
 * Was inline in `writeXlsbBytes`, and the streamed entry point would have needed a copy — which is how the two
 * would have come to word the same message differently, or to apply the default differently.
 */
export function refuseUnsupported(
  unsupported: readonly string[],
  options: { readonly unsupported?: "error" | "ignore" } | undefined,
  /**
   * Which writer is refusing, for the error's `operation`.
   *
   * Named rather than fixed at `"Write XLSB"`, because the XLSX writer refuses through this too now — it has exactly one
   * loss of its own (a preserved part from the other container) and the option governing it used to be inert.
   */
  container: "XLSB" | "XLSX" | "XLS" = "XLSB"
): void {
  if (unsupported.length === 0 || (options?.unsupported ?? "error") !== "error") {
    return;
  }
  throw new ExcelUnsupportedFeatureError(
    `Write ${container}`,
    // Deliberately not "cell(s) … written as blanks": the report covers sheet features and defined
    // names as well, and what happens to each differs — an unsupported cell becomes a blank, a
    // dropped sheet feature simply does not appear, and a formula whose cached result cannot be
    // expressed keeps its formula. Naming one outcome for all of them was accurate only while cells
    // were all this could report.
    `${unsupported.length} item(s) carry content this writer cannot express: ` +
      `${unsupported.slice(0, 10).join(", ")}` +
      `${unsupported.length > 10 ? ", …" : ""}. ` +
      `Pass { unsupported: "ignore" } to write the workbook without them.`,
    { items: unsupported }
  );
}

/**
 * The read-side refusal: under `unsupported: "error"`, refuse a read that lost content, before anything is applied.
 *
 * One function for every reader that reports losses (XLSB, BIFF8 `.xls`, and the HTML and SpreadsheetML `.xls`
 * readers), which each carried their own copy of the wording. Unlike the write side, the default is `"ignore"`: a
 * read reports what it could not carry rather than refusing the file.
 */
export function refuseReadLosses(
  lost: readonly string[],
  options: { readonly unsupported?: "error" | "ignore" } | undefined,
  container: "XLSB" | "XLS" | "HTML" | "SpreadsheetML"
): void {
  if (lost.length === 0 || options?.unsupported !== "error") {
    return;
  }
  throw new ExcelUnsupportedFeatureError(
    `Read ${container}`,
    `${lost.length} item(s) could not be recovered: ${lost.slice(0, 10).join(", ")}` +
      `${lost.length > 10 ? ", …" : ""}. Omit { unsupported: "error" } to read the workbook without them.`,
    { items: lost }
  );
}

/**
 * One thing a read dropped — a chart, a control, a rule the model has no place for — kept so every later write can
 * report it again.
 *
 * Anchored to the sheet it was on by the sheet's id rather than its name, so the record follows edits: it goes when
 * the sheet is removed (the content is gone either way, and no write can ship it) and is reported under the sheet's
 * current name after a rename. Ids are never reused within a workbook (`getNextId`), so a later sheet cannot inherit
 * another's record. A record with no `sheetId` belongs to the workbook.
 */
export interface DroppedWhenRead {
  /** The id of the sheet the content was on, or absent for workbook-level content. */
  readonly sheetId?: number;
  /**
   * The report's wording after the sheet name — `"!A1: formula expression"`, `": 2 cell(s) in BrtFoo"` — or, with no
   * `sheetId`, the whole entry.
   */
  readonly detail: string;
}

/**
 * A read's losses as it collects them: the report it returns (`lost`, worded as before), and the records of what it
 * dropped, each anchored when it is made — by the reader, which knows which sheet the content was on — rather than
 * recovered afterwards from the report's wording, which cannot tell a sheet named `workbook` from the workbook, or a
 * defined name from a sheet of the same name.
 *
 * A record is not cleared by recreating the content it describes: adding a chart to a sheet whose chart the read
 * dropped still leaves the original reported. It goes only with its sheet (`Workbook.removeWorksheet`), or is let
 * through by writing with `unsupported: "ignore"`.
 */
export interface ReadLosses {
  /** Every entry of the read's report, kept content included, in the order the read met them. */
  readonly lost: string[];
  /** What the read dropped, as every later write reports it — see {@link readLossItems}. */
  readonly dropped: DroppedWhenRead[];
}

export function createReadLosses(): ReadLosses {
  return { lost: [], dropped: [] };
}

/** Content the read dropped that belongs to the workbook rather than to any one sheet. */
export function dropFromWorkbook(losses: ReadLosses, entry: string): void {
  losses.lost.push(entry);
  losses.dropped.push({ detail: entry });
}

/**
 * Content the read dropped from `sheet`. `entry` is the report's wording, which starts with the sheet's name as the
 * reader spelt it (`Sheet!A1: …`, `Sheet: …`); the record keeps what follows the name, so a write words it under the
 * sheet's name at that time.
 */
export function dropFromSheet(
  losses: ReadLosses,
  sheet: { readonly id: number; readonly name: string },
  entry: string
): void {
  if (!entry.startsWith(sheet.name)) {
    throw new Error(`Internal: the loss "${entry}" is not worded under its sheet "${sheet.name}"`);
  }
  losses.lost.push(entry);
  losses.dropped.push({ sheetId: sheet.id, detail: entry.slice(sheet.name.length) });
}

/** Reported, not dropped: what the read could not type but kept, which a write carries and need not report. */
export function reportKept(losses: ReadLosses, entry: string): void {
  losses.lost.push(entry);
}

/**
 * What the read that produced a model dropped, as a write reports it: each record worded under its sheet's current
 * name and suffixed "(dropped when read)", leaving out the records of sheets since removed. Every writer appends these
 * to its own losses, so a workbook read from a file whose chart, controls or password hash the reader could not carry
 * is refused by the default `unsupported: "error"` instead of being shipped without them — the read alone reports
 * them only through `readWithDiagnostics`.
 */
export function readLossItems(model: {
  readonly droppedWhenRead?: readonly DroppedWhenRead[];
  readonly worksheets?: readonly { readonly id: number; readonly name: string }[];
  readonly sheets?: readonly { readonly id: number; readonly name: string }[];
}): string[] {
  const names = new Map<number, string>();
  for (const sheet of [...(model.worksheets ?? []), ...(model.sheets ?? [])]) {
    names.set(sheet.id, sheet.name);
  }
  const items: string[] = [];
  for (const record of model.droppedWhenRead ?? []) {
    if (record.sheetId === undefined) {
      items.push(`${record.detail} (dropped when read)`);
      continue;
    }
    const name = names.get(record.sheetId);
    if (name !== undefined) {
      items.push(`${name}${record.detail} (dropped when read)`);
    }
  }
  return items;
}
