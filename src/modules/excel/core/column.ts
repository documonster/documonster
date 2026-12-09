import { KEPT_ATTRIBUTES_KEY, type KeptAttributesByTag } from "@excel/core/kept-attributes";
import type { Worksheet } from "@excel/core/worksheet";
import type { Style, Font, Alignment, CellValue, ColBreak } from "@excel/types";
import { colCache } from "@excel/utils/col-cache";
import { numFmtIdOf } from "@excel/utils/num-fmt-id";
import { deepEqual } from "@utils/object";
import type { DeepReadonly } from "@utils/types";

/** Header value type - can be a single value or array for multi-row headers */
export type ColumnHeaderValue = CellValue | CellValue[];

const DEFAULT_COLUMN_WIDTH = 9;

export interface ColumnDefn {
  header?: ColumnHeaderValue;
  key?: string;
  width?: number;
  outlineLevel?: number;
  hidden?: boolean;
  style?: Partial<Style>;
  bestFit?: boolean;
}

export interface ColumnModel {
  min: number;
  max: number;
  width?: number;
  style?: Partial<Style>;
  isCustomWidth?: boolean;
  /** `customWidth` as a file stated it; absent for a column a caller made or resized. */
  customWidth?: boolean;
  hidden?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
  bestFit?: boolean;
}

/**
 * Plain-data column record. The entire state of a column — no class.
 * All operations are free functions in the {@link Column} namespace.
 */
export interface ColumnData {
  worksheet: Worksheet;
  number: number;
  header?: ColumnHeaderValue;
  key?: string;
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  bestFit?: boolean;
  /**
   * Whether the file this column was read from called its width the author's (`customWidth`). Cleared when a caller
   * sets a width, which is then theirs; absent, the width alone decides.
   */
  customWidth?: boolean;
  style: Partial<Style>;
  /**
   * The column's `collapsed` as the file stated it; absent for a column a caller made (see {@link columnCollapsed}).
   * @internal
   */
  _collapsed?: boolean;
  /**
   * What the column's `<col>` had that nothing here models (`@excel/core/kept-attributes`).
   * @internal
   */
  _keptAttributes?: KeptAttributesByTag;
}

/**
 * A **read-only view** of a column record, as handed out by the deprecated
 * `Worksheet.columns` / `Worksheet.lastColumn`.
 *
 * The same live object as the {@link ColumnData} handle, minus the `worksheet`
 * back-reference and with every field (including the nested `style`) readonly:
 * columns are declared through `Column.setDefinitions` and changed through the
 * `Column` namespace, both of which keep the column numbering, the key registry
 * and the cells' styles in sync. Writing to the object directly does not.
 *
 * `worksheet` is omitted rather than made readonly on purpose — recursing into
 * it would drag the whole worksheet → workbook graph into the type.
 */
export type ColumnView = Omit<DeepReadonly<ColumnData>, "worksheet">;

/**
 * Column namespace — free functions over the plain-data {@link ColumnData}.
 * Replaces the former `Column` class.
 */
export function columnLetter(c: ColumnData): string {
  return colCache.n2l(c.number);
}

export function columnIsCustomWidth(c: ColumnData): boolean {
  return c.width !== undefined && c.width !== DEFAULT_COLUMN_WIDTH;
}

export function columnDefn(c: ColumnData): ColumnDefn {
  return {
    header: c.header,
    key: c.key,
    width: c.width,
    style: c.style,
    hidden: columnHidden(c),
    outlineLevel: columnOutlineLevel(c),
    bestFit: c.bestFit
  };
}

export function columnHeaders(c: ColumnData): CellValue[] {
  if (Array.isArray(c.header)) {
    return c.header;
  }
  if (c.header !== undefined) {
    return [c.header];
  }
  return [];
}

export function columnHidden(c: ColumnData): boolean {
  return !!c.hidden;
}

export function columnSetHidden(c: ColumnData, value: boolean): void {
  c.hidden = value;
}

export function columnOutlineLevel(c: ColumnData): number {
  return c.outlineLevel ?? 0;
}

export function columnSetOutlineLevel(c: ColumnData, value: number | undefined): void {
  c.outlineLevel = value;
}

export function columnCollapsed(c: ColumnData): boolean {
  // What the file said, where it said anything — see `rowCollapsed`.
  if (c._collapsed !== undefined) {
    return c._collapsed;
  }
  return !!(c.outlineLevel && c.outlineLevel >= (c.worksheet.properties.outlineLevelCol ?? 0));
}

/**
 * Whether two column styles are equal. Columns read or styled together share their facet objects, so comparing the
 * facets by identity settles almost every pair; `deepEqual` is the fallback. Writing a sheet compares every column with
 * its neighbour, and comparing each pair deeply was a large part of writing a wide sheet.
 */
function sameStyle(a: Partial<Style> | undefined, b: Partial<Style> | undefined): boolean {
  if (a === b) {
    return true;
  }
  if (a !== undefined && b !== undefined) {
    const keys = Object.keys(a) as (keyof Style)[];
    if (
      keys.length === Object.keys(b).length &&
      keys.every(key => Object.hasOwn(b, key) && a[key] === b[key])
    ) {
      return true;
    }
  }
  return deepEqual(a, b);
}

export function columnEquivalentTo(c: ColumnData, other: ColumnData): boolean {
  return (
    c.width === other.width &&
    columnHidden(c) === columnHidden(other) &&
    columnOutlineLevel(c) === columnOutlineLevel(other) &&
    sameStyle(c.style, other.style)
  );
}

export function columnEquivalentToModel(c: ColumnData, model: ColumnModel): boolean {
  return (
    c.width === model.width &&
    columnHidden(c) === model.hidden &&
    columnOutlineLevel(c) === model.outlineLevel &&
    c.bestFit === model.bestFit &&
    c.customWidth === model.customWidth &&
    columnCollapsed(c) === model.collapsed &&
    c._keptAttributes === (model as { [KEPT_ATTRIBUTES_KEY]?: unknown })[KEPT_ATTRIBUTES_KEY] &&
    sameStyle(c.style, model.style)
  );
}

export function columnIsDefault(c: ColumnData): boolean {
  if (columnIsCustomWidth(c)) {
    return false;
  }
  if (columnHidden(c)) {
    return false;
  }
  if (columnOutlineLevel(c)) {
    return false;
  }
  if (c.bestFit || c._collapsed === true || c._keptAttributes !== undefined) {
    return false;
  }
  const s = c.style;
  if (
    s &&
    (s.font ||
      s.numFmt ||
      numFmtIdOf(s) !== undefined ||
      s.alignment ||
      s.border ||
      s.fill ||
      s.protection ||
      s.styleName)
  ) {
    return false;
  }
  return true;
}

export function columnHeaderCount(c: ColumnData): number {
  return columnHeaders(c).length;
}

/**
 * The last row index a column break spans, **0-based** — `brk/@max` in
 * `SpreadsheetML` counts from zero, so Excel's last row (1-based 1048576) is
 * 1048575 here. Mirrors `LAST_COLUMN_INDEX` in `core/row.ts`.
 */
const LAST_ROW_INDEX = 1048575;

/**
 * Add a manual vertical page break to the **right** of this column, spanning the
 * full sheet height.
 *
 * No band parameters, for the reason given on `rowAddPageBreak`: Excel cannot
 * author a partial break, never writes one, and the PDF exporter reads only
 * `brk/@id`.
 */
export function columnAddPageBreak(c: ColumnData): void {
  c.worksheet.colBreaks.push({ id: c.number, max: LAST_ROW_INDEX, man: 1 } satisfies ColBreak);
}

export function columnFont(c: ColumnData): Partial<Font> | undefined {
  return c.style.font;
}

export function columnAlignment(c: ColumnData): Partial<Alignment> | undefined {
  return c.style.alignment;
}

export function columnToModel(columns: readonly ColumnData[]): ColumnModel[] | undefined {
  const cols: ColumnModel[] = [];
  let col: ColumnModel | null = null;
  columns.forEach((column, index) => {
    if (columnIsDefault(column)) {
      if (col) {
        col = null;
      }
    } else if (!col || !columnEquivalentToModel(column, col)) {
      col = {
        min: index + 1,
        max: index + 1,
        // A column with no width of its own keeps none: filling in the default wrote `width="9"` for a column the
        // file had left to `defaultColWidth`, which the next read took as a width the author had chosen.
        width: column.width,
        style: column.style,
        isCustomWidth: column.customWidth ?? columnIsCustomWidth(column),
        hidden: columnHidden(column),
        outlineLevel: columnOutlineLevel(column),
        collapsed: columnCollapsed(column),
        bestFit: column.bestFit,
        ...(column.customWidth === undefined ? {} : { customWidth: column.customWidth }),
        ...(column._keptAttributes === undefined
          ? {}
          : { [KEPT_ATTRIBUTES_KEY]: column._keptAttributes })
      };
      cols.push(col);
    } else {
      col.max = index + 1;
    }
  });
  return cols.length ? cols : undefined;
}
