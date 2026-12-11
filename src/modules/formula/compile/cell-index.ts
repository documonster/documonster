/**
 * Things placed at cells of one sheet, by column and, within a column, in row order — so that
 * those inside an area are found by the area's columns and a binary search over each, rather than
 * by visiting the area's cells or every thing on the sheet.
 */
export interface CellIndex<T> {
  readonly byColumn: ReadonlyMap<
    number,
    { readonly rows: readonly number[]; readonly items: readonly T[] }
  >;
  /** The columns holding something, ascending. */
  readonly columns: readonly number[];
}

/** `items` indexed by the cell `at` places each at. */
export function indexCells<T>(
  items: Iterable<T>,
  at: (item: T) => { readonly row: number; readonly col: number }
): CellIndex<T> {
  const unsorted = new Map<number, { row: number; item: T }[]>();
  for (const item of items) {
    const { row, col } = at(item);
    let column = unsorted.get(col);
    if (!column) {
      column = [];
      unsorted.set(col, column);
    }
    column.push({ row, item });
  }
  const byColumn = new Map<number, { rows: number[]; items: T[] }>();
  for (const [col, column] of unsorted) {
    column.sort((a, b) => a.row - b.row);
    byColumn.set(col, { rows: column.map(e => e.row), items: column.map(e => e.item) });
  }
  return { byColumn, columns: [...byColumn.keys()].sort((a, b) => a - b) };
}

/** Visit what `index` holds inside an area, column by column. A `false` from `visit` stops. */
export function forEachIndexedIn<T>(
  index: CellIndex<T> | undefined,
  top: number,
  left: number,
  bottom: number,
  right: number,
  visit: (item: T) => boolean | void
): void {
  if (!index) {
    return;
  }
  const visitColumn = (col: number): boolean => {
    const column = index.byColumn.get(col);
    if (!column) {
      return true;
    }
    for (
      let i = lowerBound(column.rows, top);
      i < column.rows.length && column.rows[i] <= bottom;
      i++
    ) {
      if (visit(column.items[i]) === false) {
        return false;
      }
    }
    return true;
  };
  if (right - left + 1 <= index.columns.length) {
    for (let col = left; col <= right; col++) {
      if (!visitColumn(col)) {
        return;
      }
    }
    return;
  }
  const { columns } = index;
  for (let i = lowerBound(columns, left); i < columns.length && columns[i] <= right; i++) {
    if (!visitColumn(columns[i])) {
      return;
    }
  }
}

/** The first index of `sorted` holding a value at least `value`. */
function lowerBound(sorted: readonly number[], value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (sorted[mid] < value) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  return lo;
}
