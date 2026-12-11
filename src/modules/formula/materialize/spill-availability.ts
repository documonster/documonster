import type { CellIndex } from "@formula/compile/cell-index";
import { forEachIndexedIn, indexCells } from "@formula/compile/cell-index";
import type {
  CellSnapshot,
  WorkbookSnapshot,
  WorksheetSnapshot
} from "@formula/integration/workbook-snapshot";
import type { SpillRegion } from "@formula/materialize/writeback-plan";
import { sheetNameKey } from "@utils/name-key";

/**
 * An area another spill already fills: its master is its top-left cell, which that spill does not
 * claim — the master holds its own formula.
 */
export interface SpillClaim {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface SpillAvailabilityOptions {
  readonly snapshot: WorkbookSnapshot;
  readonly sheetName: string;
  readonly sourceRow: number;
  readonly sourceCol: number;
  readonly rows: number;
  readonly cols: number;
  readonly sheetId: number;
  /** The previous calculation's spills, whose ghosts (`previousGhostOwner`) the spill may take over. */
  readonly previousSpills: ReadonlyMap<string, SpillRegion>;
  /** The areas other spills of this calculation fill — at least those reaching into this one. */
  readonly claims: Iterable<SpillClaim>;
}

/**
 * Whether a dynamic array anchored at `sourceRow`:`sourceCol` can spill `rows` × `cols` cells:
 * inside the sheet, clear of merged cells, of every other spill, and of every cell holding
 * something — a ghost of the previous calculation aside. Only the cells that exist are looked at,
 * so the cost is that of what lies in the way, not of the area: a spill down a whole empty column
 * checks nothing.
 */
export function isSpillAvailable(options: SpillAvailabilityOptions): boolean {
  const { snapshot, sheetName, sourceRow, sourceCol, rows, cols } = options;
  const ws = snapshot.worksheetsByName.get(sheetNameKey(sheetName));
  if (!ws || sourceRow + rows - 1 > 1048576 || sourceCol + cols - 1 > 16384) {
    return false;
  }
  const bottom = sourceRow + rows - 1;
  const right = sourceCol + cols - 1;
  if (
    ws.mergedRegions.some(
      region =>
        sourceRow <= region.bottom &&
        bottom >= region.top &&
        sourceCol <= region.right &&
        right >= region.left
    )
  ) {
    return false;
  }
  for (const claim of options.claims) {
    if (claimsCellOf(claim, sourceRow, sourceCol, bottom, right)) {
      return false;
    }
  }
  let available = true;
  forEachSnapshotCellIn(ws, sourceRow, sourceCol, bottom, right, cell => {
    if (cell.row === sourceRow && cell.col === sourceCol) {
      return true;
    }
    if (
      previousGhostOwner(options.previousSpills, options.sheetId, cell.row, cell.col, cell) !==
      undefined
    ) {
      return true;
    }
    if (cell.formulaKind !== "none" || cell.value !== null) {
      available = false;
      return false;
    }
    return true;
  });
  return available;
}

/**
 * Whether `claim` fills a cell of the area `top`:`left`–`bottom`:`right` other than that area's
 * own top-left cell, the source of the spill being placed.
 */
function claimsCellOf(
  claim: SpillClaim,
  top: number,
  left: number,
  bottom: number,
  right: number
): boolean {
  const t = Math.max(top, claim.top);
  const l = Math.max(left, claim.left);
  const b = Math.min(bottom, claim.bottom);
  const r = Math.min(right, claim.right);
  if (t > b || l > r) {
    return false;
  }
  // Two cells of the overlap are not claimed: the claim's master and the new spill's source.
  const inside = (row: number, col: number) => row >= t && row <= b && col >= l && col <= r;
  const sameCell = claim.top === top && claim.left === left;
  const excluded =
    (inside(claim.top, claim.left) ? 1 : 0) + (!sameCell && inside(top, left) ? 1 : 0);
  return (b - t + 1) * (r - l + 1) > excluded;
}

/** Per worksheet snapshot, its cells (`indexCells`). */
const CELLS_BY_COLUMN = new WeakMap<WorksheetSnapshot, CellIndex<CellSnapshot>>();

/**
 * Visit the cells `ws` holds inside an area, column by column — not every position of the area.
 * A `false` from `visit` stops the walk.
 */
export function forEachSnapshotCellIn(
  ws: WorksheetSnapshot,
  top: number,
  left: number,
  bottom: number,
  right: number,
  visit: (cell: CellSnapshot) => boolean | void
): void {
  let index = CELLS_BY_COLUMN.get(ws);
  if (!index) {
    index = indexCells(ws.cells.values(), cell => cell);
    CELLS_BY_COLUMN.set(ws, index);
  }
  forEachIndexedIn(index, top, left, bottom, right, visit);
}

/**
 * Whether `cell`, at `row`:`col` of worksheet `worksheetId`, is a ghost of the previous
 * calculation that still holds what was spilled there: its owner spilled there last time, and
 * nothing has been written over it since. The owner's key, or `undefined`.
 */
export function previousGhostOwner(
  previousSpills: ReadonlyMap<string, SpillRegion>,
  worksheetId: number,
  row: number,
  col: number,
  cell: CellSnapshot | undefined
): string | undefined {
  const owner = cell?.ghostOwner;
  if (owner === undefined || cell?.formulaKind !== "none") {
    return undefined;
  }
  const region = previousSpills.get(owner);
  if (
    !region ||
    region.worksheetId !== worksheetId ||
    row < region.sourceRow ||
    row >= region.sourceRow + region.rows ||
    col < region.sourceCol ||
    col >= region.sourceCol + region.cols ||
    (row === region.sourceRow && col === region.sourceCol)
  ) {
    return undefined;
  }
  return owner;
}
