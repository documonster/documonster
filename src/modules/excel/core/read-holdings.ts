/**
 * What a read holds of one sheet, counted against the read's `maxRows`, `maxEmptyRows` and `maxCols`.
 *
 * Those options guard what a read keeps, so they count what the sheet ends up holding — the rows with a cell, the rows
 * held only for a setting of their own, and the cells of each row — and not the records the file spells out (issue
 * #305). Each reader also counts as it parses, which fails a large file early; this is the count of what reaches the
 * sheet by every route, the parse and the ones after it. The one that mattered is a merge: a merged range holds every
 * slot it covers, whether or not the file wrote a cell there, so a single `<mergeCell ref="A1:E50000"/>` takes a sheet
 * of one row past `maxRows: 10` to 50,000 rows. (The sheet holds no cell object for a covered slot with nothing of its
 * own — see `findMergeMaster` in `core/worksheet-core` — so the merge costs nothing to keep; the limit still counts what
 * the sheet holds.) A note given a cell of its own, and a blank `blankCells: "collapse"` hands back for an annotation,
 * come after the parse too.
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
  readonly maxEmptyRows?: number;
  readonly maxCols?: number;
}

/** The limits a read's options set, without the ones they leave unset — what every reader hands its sheets. */
export function sheetLimits(options: SheetHoldingLimits): SheetHoldingLimits {
  return {
    ...(options.maxRows === undefined ? {} : { maxRows: options.maxRows }),
    ...(options.maxEmptyRows === undefined ? {} : { maxEmptyRows: options.maxEmptyRows }),
    ...(options.maxCols === undefined ? {} : { maxCols: options.maxCols })
  };
}

/**
 * The least `maxEmptyRows` a read setting `maxRows` and not it is held to. A row held only for a setting costs about
 * 250 bytes, so a hundred thousand of them a few tens of megabytes — while a 2.6 MB file can spell out a million.
 */
const DEFAULT_MIN_EMPTY_ROWS = 100_000;

/**
 * The `maxEmptyRows` a read is held to: the one it sets, or — when it sets `maxRows` and not this — the larger of
 * `maxRows` and {@link DEFAULT_MIN_EMPTY_ROWS}, so a read that sets only `maxRows` still bounds them, and accepts
 * every sheet it accepted when they counted against `maxRows`.
 */
function emptyRowLimit(limits: SheetHoldingLimits): number | undefined {
  if (limits.maxEmptyRows !== undefined) {
    return limits.maxEmptyRows;
  }
  return limits.maxRows === undefined
    ? undefined
    : Math.max(limits.maxRows, DEFAULT_MIN_EMPTY_ROWS);
}

/**
 * The rows of one sheet counted against `maxRows` (a row with a cell) and `maxEmptyRows` (a row held only for a
 * setting of its own); `undefined` from {@link startRowTally} when the read bounds neither.
 */
export interface RowTally {
  readonly maxRows?: number;
  readonly maxEmptyRows?: number;
  /** Each row counted, `true` once it holds a cell. */
  readonly rows: Map<number, boolean>;
  withCells: number;
}

export function startRowTally(limits: SheetHoldingLimits): RowTally | undefined {
  const maxEmptyRows = emptyRowLimit(limits);
  if (limits.maxRows === undefined && maxEmptyRows === undefined) {
    return undefined;
  }
  return { maxRows: limits.maxRows, maxEmptyRows, rows: new Map(), withCells: 0 };
}

/**
 * Count `row` as held — with a cell when `withCell`. A row counted without one that gains one later moves from
 * `maxEmptyRows` to `maxRows`: a merge or a note can reach it after the parse.
 *
 * So this refuses only what nothing counted later can undo: more rows with a cell than `maxRows` (they never become
 * fewer), and more rows than both limits together (a row moving between them adds none). Whether the rows without a
 * cell are within `maxEmptyRows` is known once the sheet is counted — {@link finishRowTally}.
 */
export function tallyRow(tally: RowTally | undefined, row: number, withCell: boolean): void {
  if (tally === undefined) {
    return;
  }
  const before = tally.rows.get(row);
  if (before === true || (before === false && !withCell)) {
    return;
  }
  tally.rows.set(row, withCell);
  const { maxRows, maxEmptyRows } = tally;
  if (withCell) {
    tally.withCells++;
    if (maxRows !== undefined && tally.withCells > maxRows) {
      throw new ExcelLimitExceededError("row", maxRows, { limit: "maxRows" });
    }
  }
  // Rows with a cell stay within `maxRows`, so this many rows leave more without one than `maxEmptyRows` allows.
  if (
    before === undefined &&
    maxRows !== undefined &&
    maxEmptyRows !== undefined &&
    tally.rows.size > maxRows + maxEmptyRows
  ) {
    throw emptyRowsError(maxEmptyRows);
  }
}

/** Refuse the sheet if more of its rows are held without a cell than `maxEmptyRows`, now that all are counted. */
export function finishRowTally(tally: RowTally | undefined): void {
  if (tally?.maxEmptyRows !== undefined && tally.rows.size - tally.withCells > tally.maxEmptyRows) {
    throw emptyRowsError(tally.maxEmptyRows);
  }
}

function emptyRowsError(maxEmptyRows: number): ExcelLimitExceededError {
  return new ExcelLimitExceededError("row", maxEmptyRows, { limit: "maxEmptyRows" });
}

/** The count a reader keeps of one sheet; `undefined` from {@link startSheetHoldings} when the read sets no limit. */
export interface SheetHoldings {
  readonly maxCols?: number;
  readonly tally?: RowTally;
  /**
   * The cells each row holds that has been counted with one, or that the sheet held when counting started — kept only
   * under `maxCols`, the one limit a cell count is for.
   */
  readonly rows: Map<number, number>;
  /** Whether a cell is held already — a range does not count a slot twice. */
  readonly holds: (row: number, column: number) => boolean;
}

/**
 * Start counting a sheet that already holds `rows` (each row with the number of its cells), refusing it at once if
 * those are past the limits. `holds` answers for a cell already there, and must go on answering for every cell the
 * reader materialises after one of the calls below has counted it. {@link finishSheetHoldings} ends the count.
 */
export function startSheetHoldings(
  limits: SheetHoldingLimits,
  holds: (row: number, column: number) => boolean,
  rows: Iterable<readonly [row: number, cells: number]> = []
): SheetHoldings | undefined {
  const tally = startRowTally(limits);
  const { maxCols } = limits;
  if (tally === undefined && maxCols === undefined) {
    return undefined;
  }
  const holdings: SheetHoldings = { maxCols, tally, rows: new Map(), holds };
  for (const [row, cells] of rows) {
    tallyRow(tally, row, cells > 0);
    if (maxCols !== undefined) {
      holdings.rows.set(row, cells);
      checkCells(holdings, cells);
    }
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
  return startSheetHoldings(limits, (row, column) => holdsCell(ws, row, column), heldRowsOf(ws));
}

/** End the count of a sheet: refuse it if it holds more rows without a cell than `maxEmptyRows`. */
export function finishSheetHoldings(holdings: SheetHoldings | undefined): void {
  finishRowTally(holdings?.tally);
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
  // A row held for a setting holds no cell, so only the row counts can be passed by it.
  for (let row = first; holdings?.tally !== undefined && row <= last; row++) {
    tallyRow(holdings.tally, row, false);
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
  // Every row of the range holds at least its width, whatever it held before.
  checkCells(holdings, right - left + 1);
  for (let row = top; row <= bottom; row++) {
    tallyRow(holdings.tally, row, true);
    if (holdings.maxCols !== undefined) {
      const before = holdings.rows.get(row);
      let cells = before ?? 0;
      for (let column = left; column <= right; column++) {
        if (before === undefined || !holdings.holds(row, column)) {
          cells++;
        }
      }
      holdings.rows.set(row, cells);
      checkCells(holdings, cells);
    }
  }
}

/** Count one cell a reader has just materialised, which was not held before it. */
export function holdNewCell(holdings: SheetHoldings | undefined, row: number): void {
  if (holdings === undefined) {
    return;
  }
  tallyRow(holdings.tally, row, true);
  if (holdings.maxCols !== undefined) {
    const cells = (holdings.rows.get(row) ?? 0) + 1;
    holdings.rows.set(row, cells);
    checkCells(holdings, cells);
  }
}

function checkCells(holdings: SheetHoldings, cells: number): void {
  if (holdings.maxCols !== undefined && cells > holdings.maxCols) {
    throw new ExcelLimitExceededError("column", holdings.maxCols, { limit: "maxCols" });
  }
}
