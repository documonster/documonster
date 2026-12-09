import type { CellData, CellModel } from "@excel/core/cell";
import {
  cellCol,
  cellGetModel,
  cellReadValue,
  cellType,
  ownerSetStyle,
  setFacet,
  setFacetShared
} from "@excel/core/cell";
import { Enums } from "@excel/core/enums";
import { KEPT_ATTRIBUTES_KEY, type KeptAttributesByTag } from "@excel/core/kept-attributes";
import { isStoredSpillCell } from "@excel/core/stored-spills";
import { invalidateSharedCellStyle, sharedCellFacet } from "@excel/core/style-sharing";
import type { Worksheet } from "@excel/core/worksheet";
import type {
  Style,
  NumFmt,
  Font,
  Alignment,
  Protection,
  Borders,
  Fill,
  CellValue,
  RowBreak
} from "@excel/types";

/** The first and last column of a row that hold a value. */
export interface RowDimensions {
  min: number;
  max: number;
}

export interface RowModel {
  cells: CellModel[];
  number: number;
  min: number;
  max: number;
  height?: number;
  customHeight?: boolean;
  style: Partial<Style>;
  hidden: boolean;
  outlineLevel: number;
  collapsed: boolean;
  dyDescent?: number;
}

/**
 * Plain-data row record. The entire state of a row — no class.
 * All operations are free functions in the {@link Row} namespace.
 */
export interface RowData {
  worksheet: Worksheet;
  number: number;
  cells: CellData[];
  style: Partial<Style>;
  hidden?: boolean;
  outlineLevel?: number;
  height?: number;
  customHeight?: boolean;
  dyDescent?: number;
  /**
   * The row's `collapsed` as the file stated it; absent for a row a caller made, whose state is derived from its
   * outline level (see {@link rowCollapsed}).
   * @internal
   */
  _collapsed?: boolean;
  /**
   * What the row's `<row>` had that nothing here models (`@excel/core/kept-attributes`).
   * @internal
   */
  _keptAttributes?: KeptAttributesByTag;
}

/**
 * Assign one style facet to the row and to every cell it already holds.
 *
 * `undefined` is a value here, not a no-op: it clears the facet, which is what
 * the `| undefined` in every `rowSet*` signature promises and what the matching
 * `Cell.set*` calls already did. Each setter used to guard with
 * `if (value !== undefined)`, so `Row.setFont(ws, 1, undefined)` silently kept
 * the old font — the signature said one thing and the body did another, and no
 * test covered it.
 */
function applyStyle<K extends keyof Style>(r: RowData, name: K, value: Style[K] | undefined): void {
  setFacet(r.style, name, value);
  invalidateSharedCellStyle(r.style);
  // One snapshot for the whole row, shared by every cell — see `style-sharing.ts`.
  const shared = sharedCellFacet(r.style, name);
  r.cells.forEach(cell => {
    if (cell) {
      setFacetShared(cell, name, shared);
    }
  });
}

/**
 * Row namespace — free functions over the plain-data {@link RowData}.
 * Replaces the former `Row` class.
 */
export function rowCreate(worksheet: Worksheet, number: number): RowData {
  return { worksheet, number, cells: [], style: {}, outlineLevel: 0 };
}

export function rowFindCell(r: RowData, colNumber: number): CellData | undefined {
  return r.cells[colNumber - 1];
}

/**
 * The last column index a row break spans, **0-based** — `brk/@max` in
 * `SpreadsheetML` counts from zero, so Excel's last column XFD (1-based 16384)
 * is 16383 here. Mirrors `LAST_ROW_INDEX` in `core/column.ts`.
 *
 * This was 16838 for a long time, a value past XFD that only looked plausible
 * because nothing asserted it; a file Excel itself wrote carries
 * `<brk id="106" max="16383" man="1"/>`.
 */
const LAST_COLUMN_INDEX = 16383;

/**
 * Add a manual horizontal page break **below** this row, spanning the full sheet
 * width.
 *
 * `CT_Break` has `min`/`max` attributes that could in principle narrow a break to
 * a band of columns, and they are deliberately not exposed: Excel's UI cannot
 * create such a break, every file Excel writes spans the full width
 * (`max="16383"`, no `min`), and this library's own PDF export reads only
 * `brk/@id`. A band would therefore be a value nothing on either side of the
 * format can observe.
 */
export function rowAddPageBreak(r: RowData): void {
  r.worksheet.rowBreaks.push({ id: r.number, max: LAST_COLUMN_INDEX, man: 1 } satisfies RowBreak);
}

export function rowValues(r: RowData): CellValue[] {
  const values: CellValue[] = [];
  r.cells.forEach(cell => {
    if (cell && cellType(cell) !== Enums.ValueType.Null) {
      values[cellCol(cell)] = cellReadValue(cell);
    }
  });
  return values;
}

export function rowGetValues(r: RowData): CellValue[] {
  const values: CellValue[] = [];
  r.cells.forEach(cell => {
    if (cell && cellType(cell) !== Enums.ValueType.Null) {
      values[cellCol(cell) - 1] = cellReadValue(cell);
    }
  });
  return values;
}

export function rowValuesToString(r: RowData, separator = ","): string {
  return rowGetValues(r).join(separator);
}

export function rowHasValues(r: RowData): boolean {
  return r.cells.some(cell => cell && cellType(cell) !== Enums.ValueType.Null);
}

export function rowCellCount(r: RowData): number {
  return r.cells.length;
}

export function rowActualCellCount(r: RowData): number {
  let count = 0;
  r.cells.forEach(cell => {
    if (cell && cellType(cell) !== Enums.ValueType.Null) {
      count++;
    }
  });
  return count;
}

export function rowDimensions(r: RowData): RowDimensions | null {
  let min = 0;
  let max = 0;
  r.cells.forEach(cell => {
    if (cell && cellType(cell) !== Enums.ValueType.Null) {
      if (!min || min > cellCol(cell)) {
        min = cellCol(cell);
      }
      if (max < cellCol(cell)) {
        max = cellCol(cell);
      }
    }
  });
  return min > 0 ? { min, max } : null;
}

export function rowNumFmt(r: RowData): string | NumFmt | undefined {
  return r.style.numFmt;
}

export function rowSetNumFmt(r: RowData, value: string | NumFmt | undefined): void {
  applyStyle(r, "numFmt", value);
}

export function rowFont(r: RowData): Partial<Font> | undefined {
  return r.style.font;
}

export function rowSetFont(r: RowData, value: Partial<Font> | undefined): void {
  applyStyle(r, "font", value);
}

export function rowSetAlignment(r: RowData, value: Partial<Alignment> | undefined): void {
  applyStyle(r, "alignment", value);
}

export function rowSetProtection(r: RowData, value: Partial<Protection> | undefined): void {
  applyStyle(r, "protection", value);
}

export function rowSetBorder(r: RowData, value: Partial<Borders> | undefined): void {
  applyStyle(r, "border", value);
}

export function rowSetFill(r: RowData, value: Fill | undefined): void {
  applyStyle(r, "fill", value);
}

/** Read the row's style record. */
export function rowGetStyle(r: RowData): Partial<Style> {
  return r.style;
}

/** Merge a partial style into the row (propagates to existing cells) — see {@link ownerSetStyle}. */
export function rowSetStyle(r: RowData, style: Partial<Style>): void {
  ownerSetStyle(r.style, style, visit =>
    r.cells.forEach(cell => {
      if (cell) {
        visit(cell);
      }
    })
  );
}

export function rowHidden(r: RowData): boolean {
  return !!r.hidden;
}

export function rowSetHidden(r: RowData, value: boolean): void {
  r.hidden = value;
}

export function rowOutlineLevel(r: RowData): number {
  return r.outlineLevel ?? 0;
}

export function rowSetOutlineLevel(r: RowData, value: number): void {
  r.outlineLevel = value;
}

/**
 * Give `r` what `value` says of the row itself — its height, visibility, outline, format and the attributes kept as
 * read — and nothing of its cells. Shared by {@link rowSetModel} and the streaming reader, which reads the cells one at
 * a time, so a row reads the same whichever way it is read.
 */
export function rowSetSettings(
  r: RowData,
  value: Partial<Omit<RowModel, "cells" | "number">>
): void {
  r.height = value.height != null ? value.height : undefined;
  r.customHeight = value.customHeight != null ? value.customHeight : undefined;
  r.hidden = value.hidden;
  r.outlineLevel = value.outlineLevel ?? 0;
  r.dyDescent = value.dyDescent;
  r._collapsed = value.collapsed;
  r._keptAttributes = (value as { [KEPT_ATTRIBUTES_KEY]?: KeptAttributesByTag })[
    KEPT_ATTRIBUTES_KEY
  ];
  r.style = value.style ? structuredClone(value.style) : {};
}

export function rowCollapsed(r: RowData): boolean {
  // What the file said, where it said anything: Excel marks the row its collapsed group folds into — the summary row,
  // which is usually not at the group's own level — so the level alone cannot say.
  if (r._collapsed !== undefined) {
    return r._collapsed;
  }
  return !!(r.outlineLevel && r.outlineLevel >= (r.worksheet.properties.outlineLevelRow ?? 0));
}

/**
 * Whether a row says something with no cells in it: a height, a style for its empty cells, hidden, or an outline level.
 *
 * Only the height used to count, so a row formatted as a whole — `<row s="150" customFormat="1"/>`, which is how Excel
 * stores a row whose every empty cell is shaded — was dropped on write and its cells took the column's look instead.
 */
export function rowCarriesSettings(r: {
  readonly height?: number | null;
  readonly style?: Partial<Style>;
  readonly hidden?: boolean;
  readonly outlineLevel?: number;
  readonly _collapsed?: boolean;
  readonly _keptAttributes?: KeptAttributesByTag;
}): boolean {
  return (
    r.height != null ||
    r.hidden === true ||
    (r.outlineLevel ?? 0) > 0 ||
    r._collapsed === true ||
    r._keptAttributes !== undefined ||
    (r.style !== undefined && Object.values(r.style).some(facet => facet !== undefined))
  );
}

export function rowGetModel(r: RowData): RowModel | null {
  const cells: CellModel[] = [];
  let min = 0;
  let max = 0;
  r.cells.forEach(cell => {
    // Spill ghosts are derived values, not independent worksheet cells. Do
    // not persist their derived value; the dynamic-array master reconstructs
    // it after load. Preserve style/comment metadata as an empty cell model.
    // The exception is a ghost inside its master's stored `ref` — the spill a file carried, which Excel stores as
    // plain cached values beside a master whose range covers them (see `stored-spills.ts`).
    if (cell) {
      const original = cellGetModel(cell);
      const cellModel =
        cell._formulaGhostOwner === undefined || isStoredSpillCell(cell)
          ? original
          : ({
              address: original.address,
              type: Enums.ValueType.Null,
              style: original.style,
              comment: original.comment
            } satisfies CellModel);
      if (cellModel) {
        if (!min || min > cellCol(cell)) {
          min = cellCol(cell);
        }
        if (max < cellCol(cell)) {
          max = cellCol(cell);
        }
        cells.push(cellModel);
      }
    }
  });

  return cells.length || rowCarriesSettings(r)
    ? {
        cells,
        number: r.number,
        min,
        max,
        height: r.height,
        customHeight: r.customHeight,
        style: r.style,
        hidden: rowHidden(r),
        outlineLevel: rowOutlineLevel(r),
        collapsed: rowCollapsed(r),
        dyDescent: r.dyDescent,
        ...(r._keptAttributes === undefined ? {} : { [KEPT_ATTRIBUTES_KEY]: r._keptAttributes })
      }
    : null;
}

export function resolveColumnKeyValue(obj: Record<string, unknown>, key: string): unknown {
  const direct = obj[key];
  if (direct !== undefined || !key.includes(".")) {
    return direct;
  }
  let current: unknown = obj;
  for (const segment of key.split(".")) {
    if (current === null || typeof current !== "object") {
      return undefined;
    }
    current = (current as Record<string, unknown>)[segment];
  }
  return current;
}
