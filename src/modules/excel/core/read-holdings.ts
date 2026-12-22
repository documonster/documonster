/**
 * What a read holds of one sheet, counted against the read's `maxRows` and `maxCols`.
 *
 * Those options guard what a read keeps, so they count what the sheet ends up holding — a row with a cell or a setting
 * of its own, and the cells of each row — and not the records the file spells out (issue #305). Each reader also counts
 * as it parses, which fails a large file early; this is the count of what reaches the sheet by every route, the parse
 * and the ones after it. The one that mattered is a merge: a merged range holds every slot it covers, whether or not the
 * file wrote a cell there, so a single `<mergeCell ref="A1:E50000"/>` takes a sheet of one row past `maxRows: 10` to
 * 50,000 rows. (The sheet holds no cell object for a covered slot with nothing of its own — see `findMergeMaster` in
 * `core/worksheet-core` — so the merge costs nothing to keep; the limit still counts what the sheet holds.) A note given
 * a cell of its own, and a blank `blankCells: "collapse"` hands back for an annotation, come after the parse too.
 *
 * Every range is checked *before* it is added, so a refusal costs nothing the limit did not allow.
 *
 * Rows and columns are one-based here, as the model's are.
 */
import { rowCarriesSettings } from "@excel/core/row";
import type { WorksheetData } from "@excel/core/worksheet-core";
import { ExcelLimitExceededError } from "@excel/errors";

/** The read options a sheet's holdings are held to. */
export interface SheetHoldingLimits {
  readonly maxRows?: number;
  readonly maxCols?: number;
}

/** The count a reader keeps of one sheet; `undefined` from {@link startSheetHoldings} when the read sets no limit. */
export interface SheetHoldings {
  readonly maxRows?: number;
  readonly maxCols?: number;
  /** The cells each held row holds. A row held only for a setting of its own is here with `0`. */
  readonly rows: Map<number, number>;
  /** Whether a cell is held already — a range does not count a slot twice. */
  readonly holds: (row: number, column: number) => boolean;
}

/**
 * Start counting a sheet that already holds `rows` (each row with the number of its cells), refusing it at once if
 * those are past the limits. `holds` answers for a cell already there, and must go on answering for every cell the
 * reader materialises after one of the calls below has counted it.
 */
export function startSheetHoldings(
  limits: SheetHoldingLimits,
  holds: (row: number, column: number) => boolean,
  rows: Iterable<readonly [row: number, cells: number]> = []
): SheetHoldings | undefined {
  const { maxRows, maxCols } = limits;
  if (maxRows === undefined && maxCols === undefined) {
    return undefined;
  }
  const holdings: SheetHoldings = { maxRows, maxCols, rows: new Map(), holds };
  for (const [row, cells] of rows) {
    holdings.rows.set(row, cells);
    checkRows(holdings);
    checkCells(holdings, cells);
  }
  return holdings;
}

/**
 * Count a worksheet as it stands — the rows that hold a cell or a setting, and their cells — and go on counting it.
 *
 * For a reader that writes into the worksheet as it goes, so the worksheet itself says which cells are held already.
 */
export function startWorksheetHoldings(
  ws: WorksheetData,
  limits: SheetHoldingLimits
): SheetHoldings | undefined {
  if (limits.maxRows === undefined && limits.maxCols === undefined) {
    return undefined;
  }
  return startSheetHoldings(limits, (row, column) => holdsCell(ws, row, column), heldRowsOf(ws));
}

/** Whether the worksheet holds a cell at `row`, `column` — without creating one. */
export function holdsCell(ws: WorksheetData, row: number, column: number): boolean {
  return ws._rows[row - 1]?.cells[column - 1] !== undefined;
}

function* heldRowsOf(ws: WorksheetData): Generator<readonly [number, number]> {
  for (const row of ws._rows) {
    if (row === undefined) {
      continue;
    }
    let cells = 0;
    for (const cell of row.cells) {
      if (cell !== undefined) {
        cells++;
      }
    }
    if (cells > 0 || rowCarriesSettings(row)) {
      yield [row.number, cells];
    }
  }
}

/** Count rows `first` to `last` as held for a setting of their own — a height, a format, hidden — before they are set. */
export function holdRows(holdings: SheetHoldings | undefined, first: number, last: number): void {
  // A row held for a setting holds no cell, so only the row count can be passed by it.
  if (holdings === undefined || holdings.maxRows === undefined) {
    return;
  }
  for (let row = first; row <= last; row++) {
    if (!holdings.rows.has(row)) {
      holdings.rows.set(row, 0);
      checkRows(holdings);
    }
  }
}

/**
 * Count the cells of a range, a merged range's every slot among them, before they are materialised; a slot already held
 * is not counted again.
 *
 * Bounded by the limits rather than by the range: a range wider than `maxCols` is refused at its first row, and a row
 * past `maxRows` as soon as it is reached, so a range over the whole sheet costs no more than the limit it breaks.
 */
export function holdCells(
  holdings: SheetHoldings | undefined,
  top: number,
  left: number,
  bottom: number,
  right: number
): void {
  if (holdings === undefined) {
    return;
  }
  const { maxCols } = holdings;
  // Every row of the range holds at least its width, whatever it held before.
  checkCells(holdings, right - left + 1);
  for (let row = top; row <= bottom; row++) {
    const before = holdings.rows.get(row);
    let added = 0;
    if (maxCols !== undefined) {
      for (let column = left; column <= right; column++) {
        if (before === undefined || !holdings.holds(row, column)) {
          added++;
        }
      }
    }
    holdings.rows.set(row, (before ?? 0) + added);
    if (before === undefined) {
      checkRows(holdings);
    }
    checkCells(holdings, (before ?? 0) + added);
  }
}

/** Count one cell a reader has just materialised, which was not held before it. */
export function holdNewCell(holdings: SheetHoldings | undefined, row: number): void {
  if (holdings === undefined) {
    return;
  }
  const before = holdings.rows.get(row);
  holdings.rows.set(row, (before ?? 0) + 1);
  if (before === undefined) {
    checkRows(holdings);
  }
  checkCells(holdings, (before ?? 0) + 1);
}

function checkRows(holdings: SheetHoldings): void {
  if (holdings.maxRows !== undefined && holdings.rows.size > holdings.maxRows) {
    throw new ExcelLimitExceededError("row", holdings.maxRows, { limit: "maxRows" });
  }
}

function checkCells(holdings: SheetHoldings, cells: number): void {
  if (holdings.maxCols !== undefined && cells > holdings.maxCols) {
    throw new ExcelLimitExceededError("column", holdings.maxCols, { limit: "maxCols" });
  }
}
