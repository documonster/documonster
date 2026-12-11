import type { CellData, CellModel, FormulaResult } from "@excel/core/cell";
import {
  cellGetModel,
  cellGetValue,
  cellSetModel,
  cellSetResult,
  cellSetValue,
  cellType
} from "@excel/core/cell";
import { Enums } from "@excel/core/enums";
import type { WorkbookData } from "@excel/core/workbook-core";
import { getWorksheet } from "@excel/core/workbook.browser";
import type { WorksheetData } from "@excel/core/worksheet";
import { findCell, findRow, getCell } from "@excel/core/worksheet";
import {
  findRows,
  getRow,
  hasStyledBlankInRow,
  settleStyledBlankRow
} from "@excel/core/worksheet-core";
import type { CellErrorValue } from "@excel/types";
import type {
  CellSnapshot,
  SnapshotCellValue,
  SnapshotErrorValue,
  WorkbookSnapshot,
  WorksheetSnapshot
} from "@formula/integration/workbook-snapshot";
import { spillCellKeyFromId } from "@formula/integration/workbook-snapshot";
import type {
  CleanupWrite,
  CSEWrite,
  ScalarWrite,
  SpillErrorWrite,
  SpillWrite,
  WriteOperation,
  WritebackPlan
} from "@formula/materialize/writeback-plan";

/** Apply an engine writeback plan to an Excel workbook. */
export function applyFormulaWriteback(
  wb: WorkbookData,
  plan: WritebackPlan,
  captured: WorkbookSnapshot,
  current: WorkbookSnapshot,
  hooks?: { afterOperation?: (operation: WriteOperation, index: number) => void }
): void {
  validateWriteback(wb, plan, captured, current);
  const journal = captureWritebackJournal(wb, plan);
  try {
    for (let index = 0; index < plan.operations.length; index++) {
      const operation = plan.operations[index];
      applyOperation(wb, operation);
      hooks?.afterOperation?.(operation, index);
    }
  } catch (error) {
    rollbackWriteback(journal);
    throw error;
  }
}

interface JournalEntry {
  readonly ws: WorksheetData;
  readonly row: number;
  readonly col: number;
  readonly model: CellModel;
  readonly ghostOwner?: string;
}

/** An area of a worksheet the plan writes to. */
interface JournalTarget {
  readonly ws: WorksheetData;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
  /** The spill writing the target, and its owner's key. */
  readonly spill?: { readonly write: SpillWrite; readonly owner: string };
}

/**
 * What the plan is about to write over, so that a failed apply can put it back: the areas it
 * writes, and a copy of every cell that already exists inside them. A target with no cell is not
 * listed — the rollback removes whatever the apply created in the areas instead — so a spill down
 * an empty column records one area, not a million positions.
 */
interface WritebackJournal {
  readonly targets: readonly JournalTarget[];
  readonly entries: readonly JournalEntry[];
  /**
   * Per worksheet, the cells that existed in the areas when the journal was taken, by
   * `cellIndex` — those `entries` copies, and those the apply leaves as they are.
   */
  readonly recorded: ReadonlyMap<WorksheetData, ReadonlySet<number>>;
}

/** Whether `target` holds `row`:`col` of its sheet. */
function contains(target: JournalTarget, row: number, col: number): boolean {
  return row >= target.top && row <= target.bottom && col >= target.left && col <= target.right;
}

/** Whether two targets share a cell. */
function overlaps(a: JournalTarget, b: JournalTarget): boolean {
  return (
    a.ws === b.ws &&
    a.top <= b.bottom &&
    a.bottom >= b.top &&
    a.left <= b.right &&
    a.right >= b.left
  );
}

function captureWritebackJournal(wb: WorkbookData, plan: WritebackPlan): WritebackJournal {
  const targets: JournalTarget[] = [];
  for (const operation of plan.operations) {
    const ws =
      "sheetId" in operation
        ? worksheetById(wb, operation.sheetId)
        : worksheetByName(wb, operation.sheetName);
    if (!ws) {
      continue;
    }
    if (operation.type === "cse") {
      targets.push({
        ws,
        top: operation.top,
        left: operation.left,
        bottom: operation.bottom,
        right: operation.right
      });
    } else if (operation.type === "spill") {
      const width = operation.results[0]?.length ?? 0;
      if (operation.results.length > 0 && width > 0) {
        targets.push({
          ws,
          top: operation.row,
          left: operation.col,
          bottom: operation.row + operation.results.length - 1,
          right: operation.col + width - 1,
          spill: {
            write: operation,
            owner: spillCellKeyFromId(operation.sheetId, operation.row, operation.col)
          }
        });
      }
    } else if (operation.type === "cleanup") {
      for (const { row, col } of operation.cells) {
        targets.push({ ws, top: row, left: col, bottom: row, right: col });
      }
    } else {
      targets.push({
        ws,
        top: operation.row,
        left: operation.col,
        bottom: operation.row,
        right: operation.col
      });
    }
  }
  // A ghost the spill leaves alone is still copied if another operation writes over it: the single
  // cells other operations write, per sheet, and their areas.
  const singleCells = new Map<WorksheetData, Set<number>>();
  const areas: JournalTarget[] = [];
  if (targets.some(target => target.spill)) {
    for (const target of targets) {
      if (target.top === target.bottom && target.left === target.right) {
        let cells = singleCells.get(target.ws);
        if (!cells) {
          cells = new Set();
          singleCells.set(target.ws, cells);
        }
        cells.add(cellIndex(target.top, target.left));
      } else {
        areas.push(target);
      }
    }
  }
  const entries: JournalEntry[] = [];
  const recorded = new Map<WorksheetData, Set<number>>();
  for (const target of targets) {
    const { ws, spill } = target;
    const cellsElsewhere = singleCells.get(ws);
    const areasElsewhere = spill
      ? areas.filter(other => other !== target && overlaps(other, target))
      : [];
    let seen = recorded.get(ws);
    if (!seen) {
      seen = new Set();
      recorded.set(ws, seen);
    }
    for (let row = target.top; row <= target.bottom; row++) {
      // A target inside a collapsed styled blank is a cell with a format, which the write gives an object: settled
      // here, so the journal records it and a rollback puts the format back rather than deleting the cell.
      if (hasStyledBlankInRow(ws, row, target.left, target.right)) {
        settleStyledBlankRow(getRow(ws, row));
      }
    }
    forEachCellIn(target, (cell, row, col) => {
      const key = cellIndex(row, col);
      if (!seen.has(key)) {
        seen.add(key);
        // A ghost already holding what the spill writes there is left as it is (`writeSpill`), so it
        // needs no copy — unless another operation writes over it.
        if (
          spill &&
          holdsSpilledValue(cell, spill.write, spill.owner, row, col) &&
          cellsElsewhere?.has(key) !== true &&
          !areasElsewhere.some(other => contains(other, row, col))
        ) {
          return;
        }
        entries.push({
          ws,
          row,
          col,
          model: structuredClone(cellGetModel(cell)),
          ghostOwner: cell._formulaGhostOwner
        });
      }
    });
  }
  return { targets, entries, recorded };
}

/** A cell's position as one number, unique within a worksheet. */
function cellIndex(row: number, col: number): number {
  return (row - 1) * 16384 + (col - 1);
}

/** Visit the cells that exist in `target`, by row. */
function forEachCellIn(
  target: JournalTarget,
  visit: (cell: CellData, row: number, col: number) => void
): void {
  const rows = findRows(target.ws, target.top, target.bottom - target.top + 1);
  for (let i = 0; i < rows.length; i++) {
    const cells = rows[i]?.cells;
    if (!cells) {
      continue;
    }
    const last = Math.min(target.right, cells.length);
    for (let col = target.left; col <= last; col++) {
      const cell = cells[col - 1];
      if (cell !== undefined) {
        visit(cell, target.top + i, col);
      }
    }
  }
}

function rollbackWriteback(journal: WritebackJournal): void {
  // What the apply created where there was no cell goes; what was there comes back.
  for (const target of journal.targets) {
    const seen = journal.recorded.get(target.ws);
    forEachCellIn(target, (_cell, row, col) => {
      if (!seen?.has(cellIndex(row, col))) {
        findRow(target.ws, row)!.cells[col - 1] = undefined!;
      }
    });
  }
  for (const entry of journal.entries) {
    const cell = getCell(entry.ws, entry.row, entry.col);
    cellSetModel(cell, structuredClone(entry.model));
    cell._formulaGhostOwner = entry.ghostOwner;
  }
}

function validateWriteback(
  wb: WorkbookData,
  plan: WritebackPlan,
  captured: WorkbookSnapshot,
  current: WorkbookSnapshot
): void {
  // A single workbook-wide comparison subsumes per-target checks: if every
  // captured cell still matches, no plan target can have drifted.
  if (!snapshotsEqual(captured, current)) {
    throw new Error("Workbook changed during formula calculation");
  }
  for (const operation of plan.operations) {
    switch (operation.type) {
      case "scalar": {
        const ws = worksheetByName(wb, operation.sheetName);
        if (!ws || !findCell(ws, operation.row, operation.col)) {
          throw new Error(`Formula writeback target disappeared: ${operation.sheetName}`);
        }
        break;
      }
      case "cse": {
        const ws = worksheetByName(wb, operation.sheetName);
        if (!ws) {
          throw new Error(`Formula writeback worksheet disappeared: ${operation.sheetName}`);
        }
        if (
          operation.top < 1 ||
          operation.left < 1 ||
          operation.bottom > 1048576 ||
          operation.right > 16384 ||
          operation.top > operation.bottom ||
          operation.left > operation.right
        ) {
          throw new Error(`Formula CSE target is outside worksheet bounds: ${operation.sheetName}`);
        }
        break;
      }
      case "spill":
      case "spill-error": {
        const ws = worksheetById(wb, operation.sheetId);
        if (!ws || !findCell(ws, operation.row, operation.col)) {
          throw new Error(`Formula spill source disappeared: ${operation.sheetName}`);
        }
        if (
          operation.type === "spill" &&
          (operation.row + operation.results.length - 1 > 1048576 ||
            operation.col + (operation.results[0]?.length ?? 0) - 1 > 16384)
        ) {
          throw new Error(
            `Formula spill target is outside worksheet bounds: ${operation.sheetName}`
          );
        }
        break;
      }
      case "cleanup": {
        if (!worksheetById(wb, operation.sheetId)) {
          throw new Error(`Formula cleanup worksheet disappeared: ${operation.sheetName}`);
        }
        if (
          operation.cells.some(({ row, col }) => row < 1 || row > 1048576 || col < 1 || col > 16384)
        ) {
          throw new Error(
            `Formula cleanup target is outside worksheet bounds: ${operation.sheetName}`
          );
        }
        break;
      }
    }
  }
}

function snapshotsEqual(a: WorkbookSnapshot, b: WorkbookSnapshot): boolean {
  if (a === b) {
    // The host passed the same capture twice, meaning it already proved the
    // workbook could not have changed during calculation.
    return true;
  }
  if (
    a.worksheets.length !== b.worksheets.length ||
    a.properties.date1904 !== b.properties.date1904 ||
    a.calcProperties.fullCalcOnLoad !== b.calcProperties.fullCalcOnLoad ||
    a.calcProperties.iterate !== b.calcProperties.iterate ||
    a.calcProperties.iterateCount !== b.calcProperties.iterateCount ||
    a.calcProperties.iterateDelta !== b.calcProperties.iterateDelta ||
    a.definedNames.size !== b.definedNames.size
  ) {
    return false;
  }
  for (let index = 0; index < a.worksheets.length; index++) {
    const left = a.worksheets[index];
    const right = b.worksheets[index];
    if (!right || !worksheetsEqual(left, right)) {
      return false;
    }
  }
  for (const [key, left] of a.definedNames) {
    const right = b.definedNames.get(key);
    if (
      !right ||
      left.name !== right.name ||
      left.scope !== right.scope ||
      left.ranges.length !== right.ranges.length ||
      left.ranges.some((range, index) => range !== right.ranges[index])
    ) {
      return false;
    }
  }
  return true;
}

function worksheetsEqual(a: WorksheetSnapshot, b: WorksheetSnapshot): boolean {
  if (
    a.id !== b.id ||
    a.name !== b.name ||
    a.cells.size !== b.cells.size ||
    a.hiddenRows.size !== b.hiddenRows.size ||
    a.tables.length !== b.tables.length ||
    !regionsEqual(a, b) ||
    !dimensionsEqual(a.dimensions, b.dimensions)
  ) {
    return false;
  }
  for (const row of a.hiddenRows) {
    if (!b.hiddenRows.has(row)) {
      return false;
    }
  }
  for (const [key, left] of a.cells) {
    if (!cellsEqual(left, b.cells.get(key))) {
      return false;
    }
  }
  for (let index = 0; index < a.tables.length; index++) {
    const left = a.tables[index];
    const right = b.tables[index];
    if (
      !right ||
      left.name !== right.name ||
      left.topLeft.row !== right.topLeft.row ||
      left.topLeft.col !== right.topLeft.col ||
      left.dataRowCount !== right.dataRowCount ||
      left.hasHeaderRow !== right.hasHeaderRow ||
      left.hasTotalsRow !== right.hasTotalsRow ||
      left.columns.length !== right.columns.length ||
      left.columns.some((column, columnIndex) => column.name !== right.columns[columnIndex]?.name)
    ) {
      return false;
    }
  }
  return true;
}

function dimensionsEqual(
  a: WorksheetSnapshot["dimensions"],
  b: WorksheetSnapshot["dimensions"]
): boolean {
  if (!a || !b) {
    return a === b;
  }
  return a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;
}

function cellsEqual(a: CellSnapshot | undefined, b: CellSnapshot | undefined): boolean {
  if (a === undefined || b === undefined) {
    return a === b;
  }
  return (
    a.row === b.row &&
    a.col === b.col &&
    a.formulaKind === b.formulaKind &&
    a.formula === b.formula &&
    a.ref === b.ref &&
    a.isDynamicArray === b.isDynamicArray &&
    a.ghostOwner === b.ghostOwner &&
    valuesEqual(a.value, b.value)
  );
}

function valuesEqual(a: SnapshotCellValue, b: SnapshotCellValue): boolean {
  if (typeof a === "object" && a !== null && typeof b === "object" && b !== null) {
    return a.error === b.error;
  }
  return Object.is(a, b);
}

function regionsEqual(a: WorksheetSnapshot, b: WorksheetSnapshot): boolean {
  if (a.name !== b.name || a.mergedRegions.length !== b.mergedRegions.length) {
    return false;
  }
  return a.mergedRegions.every((region, index) => {
    const other = b.mergedRegions[index];
    return (
      other !== undefined &&
      region.top === other.top &&
      region.left === other.left &&
      region.bottom === other.bottom &&
      region.right === other.right
    );
  });
}

function applyOperation(wb: WorkbookData, operation: WriteOperation): void {
  switch (operation.type) {
    case "scalar":
      applyScalar(wb, operation);
      break;
    case "cse":
      applyCSE(wb, operation);
      break;
    case "spill":
      applySpill(wb, operation);
      break;
    case "spill-error":
      applySpillError(wb, operation);
      break;
    case "cleanup":
      applyCleanup(wb, operation);
      break;
  }
}

function worksheetByName(wb: WorkbookData, name: string): WorksheetData | undefined {
  return getWorksheet(wb, name);
}

function worksheetById(wb: WorkbookData, id: number): WorksheetData | undefined {
  return getWorksheet(wb, id);
}

function requireWorksheetByName(wb: WorkbookData, name: string): WorksheetData {
  const ws = worksheetByName(wb, name);
  if (!ws) {
    throw new Error(`Formula writeback worksheet disappeared: ${name}`);
  }
  return ws;
}

function requireWorksheetById(wb: WorkbookData, id: number, name: string): WorksheetData {
  const ws = worksheetById(wb, id);
  if (!ws) {
    throw new Error(`Formula writeback worksheet disappeared: ${name}`);
  }
  return ws;
}

function requireCell(ws: WorksheetData, row: number, col: number, name: string) {
  const cell = findCell(ws, row, col);
  if (!cell) {
    throw new Error(`Formula writeback target disappeared: ${name}!${row}:${col}`);
  }
  return cell;
}

function applyScalar(wb: WorkbookData, operation: ScalarWrite): void {
  const ws = requireWorksheetByName(wb, operation.sheetName);
  const cell = requireCell(ws, operation.row, operation.col, operation.sheetName);
  cellSetResult(cell, snapshotToResult(operation.value));
}

/**
 * Every cell of a legacy array formula's range gets its element. The master holds the formula and takes the result;
 * every other cell of the range is a plain cached value, which is how Excel stores one (`<c r="B2"><v>0</v></c>`) and
 * what both writers write and both readers read back. Writing only cells that already held a formula left the rest of
 * a range set with `{ shareType: "array", ref }`, or read from a file, without its values.
 */
function applyCSE(wb: WorkbookData, operation: CSEWrite): void {
  const ws = requireWorksheetByName(wb, operation.sheetName);
  writeCSE(ws, operation);
}

function writeCSE(ws: WorksheetData, operation: CSEWrite): void {
  for (let r = operation.top; r <= operation.bottom; r++) {
    for (let c = operation.left; c <= operation.right; c++) {
      const value =
        operation.scalarFill !== undefined
          ? operation.scalarFill
          : (operation.results[r - operation.top]?.[c - operation.left] ?? null);
      const cell = findCell(ws, r, c);
      if (cell && cellType(cell) === Enums.ValueType.Formula) {
        cellSetResult(cell, snapshotToResult(value));
        continue;
      }
      const target = cell ?? getCell(ws, r, c);
      if (cellType(target) !== Enums.ValueType.Merge) {
        cellSetValue(target, snapshotToCellValue(value));
      }
    }
  }
}

function applySpill(wb: WorkbookData, operation: SpillWrite): void {
  const ws = requireWorksheetById(wb, operation.sheetId, operation.sheetName);
  writeSpill(ws, operation);
}

function writeSpill(ws: WorksheetData, operation: SpillWrite): void {
  const owner = spillCellKeyFromId(operation.sheetId, operation.row, operation.col);
  for (let r = 0; r < operation.results.length; r++) {
    for (let c = 0; c < (operation.results[0]?.length ?? 0); c++) {
      const value = operation.results[r]?.[c] ?? null;
      if (r === 0 && c === 0) {
        const source = requireCell(ws, operation.row, operation.col, operation.sheetName);
        cellSetResult(source, snapshotToResult(value));
      } else {
        const target = getCell(ws, operation.row + r, operation.col + c);
        if (
          cellType(target) !== Enums.ValueType.Merge &&
          !holdsSpilledValue(target, operation, owner, operation.row + r, operation.col + c)
        ) {
          cellSetValue(target, snapshotToCellValue(value));
          target._formulaGhostOwner = owner;
        }
      }
    }
  }
}

/**
 * Whether `cell`, at `row`:`col`, is already a ghost of `spill`'s master holding the value the
 * spill writes there — as every cell of a spill does when it is calculated again unchanged.
 * Writing it again would change nothing.
 */
function holdsSpilledValue(
  cell: CellData,
  spill: SpillWrite,
  owner: string,
  row: number,
  col: number
): boolean {
  if (cell._formulaGhostOwner !== owner) {
    return false;
  }
  if (row === spill.row && col === spill.col) {
    return false;
  }
  const value = spill.results[row - spill.row]?.[col - spill.col] ?? null;
  const type = cellType(cell);
  const held = cellGetValue(cell);
  if (value === null) {
    return type === Enums.ValueType.Null;
  }
  if (typeof value === "object") {
    return (
      type === Enums.ValueType.Error &&
      typeof held === "object" &&
      held !== null &&
      "error" in held &&
      held.error === value.error
    );
  }
  return (
    (type === Enums.ValueType.Number ||
      type === Enums.ValueType.String ||
      type === Enums.ValueType.Boolean) &&
    Object.is(held, value)
  );
}

function applySpillError(wb: WorkbookData, operation: SpillErrorWrite): void {
  const ws = requireWorksheetById(wb, operation.sheetId, operation.sheetName);
  const cell = requireCell(ws, operation.row, operation.col, operation.sheetName);
  cellSetResult(cell, { error: "#SPILL!" });
}

function applyCleanup(wb: WorkbookData, operation: CleanupWrite): void {
  const ws = requireWorksheetById(wb, operation.sheetId, operation.sheetName);
  for (const { row, col } of operation.cells) {
    const cell = findCell(ws, row, col);
    if (cell && cellType(cell) !== Enums.ValueType.Merge) {
      cellSetValue(cell, null);
    }
  }
}

function snapshotToResult(value: SnapshotCellValue): FormulaResult | undefined {
  return value === null ? undefined : value;
}

function snapshotToCellValue(
  value: SnapshotCellValue
): number | string | boolean | CellErrorValue | null {
  return value === null ? null : value;
}

// Compile-time proof that the engine and Excel agree on the error value shape.
const _errorShape: SnapshotErrorValue = { error: "#VALUE!" } satisfies CellErrorValue;
