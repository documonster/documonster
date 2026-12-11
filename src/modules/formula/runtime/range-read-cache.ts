/**
 * The ranges a calculation has read, kept for the next formula that reads the same one — ten
 * thousand `VLOOKUP`s over one table read it once. A kept read is handed out until a change to a
 * value inside it is noted. A range is kept from its second read on: most are read by one formula
 * (`A1:A10` beside row 10, `A2:A11` beside row 11), and keeping each would copy the sheet.
 */
import type { ArrayValue } from "@formula/runtime/values";

/** A change to the values of rows `top`…`bottom` of a column, last at `generation`. */
interface Change {
  generation: number;
  top: number;
  bottom: number;
}

interface KeptRead {
  readonly array: ArrayValue;
  /** The generation it is known to be current at: a change after it may have made it stale. */
  generation: number;
  readonly sheet: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
  readonly cells: number;
}

/** How many ranges read once are remembered, waiting for a second read. */
const MAX_READ_ONCE = 100_000;

/** How many stored cells the kept reads may hold together; the least recently used go first. */
const MAX_KEPT_CELLS = 4_000_000;

export class RangeReadCache {
  private generation = 0;
  /** The latest generation a kept read is known to be current at. */
  private keptAt = 0;
  /** Per sheet, per column, its changes in generation order. */
  private readonly changes = new Map<string, Map<number, Change[]>>();
  private readonly kept = new Map<string, KeptRead>();
  private readonly readOnce = new Set<string>();
  private keptCells = 0;
  /** Changes noted since the record was last compacted. */
  private changesSinceCompaction = 0;

  /** Note that the value of `row`:`col` of `sheet` may have changed. */
  noteCell(sheet: string, row: number, col: number): void {
    this.noteArea(sheet, row, col, row, col);
  }

  /** Note that the values of an area of `sheet` may have changed. */
  noteArea(sheet: string, top: number, left: number, bottom: number, right: number): void {
    const generation = ++this.generation;
    let columns = this.changes.get(sheet);
    if (!columns) {
      columns = new Map();
      this.changes.set(sheet, columns);
    }
    for (let col = left; col <= right; col++) {
      let list = columns.get(col);
      if (!list) {
        list = [];
        columns.set(col, list);
      }
      // A change next to the column's last one extends it, so that a column evaluated top to bottom
      // is one record — unless a read was kept since, which would then see the rows it read as
      // changed after it.
      const last = list[list.length - 1];
      if (
        last !== undefined &&
        last.generation > this.keptAt &&
        last.top <= bottom + 1 &&
        last.bottom >= top - 1
      ) {
        last.generation = generation;
        last.top = Math.min(last.top, top);
        last.bottom = Math.max(last.bottom, bottom);
      } else {
        list.push({ generation, top, bottom });
      }
    }
    this.changesSinceCompaction += right - left + 1;
    if (this.changesSinceCompaction > 100_000) {
      this.compact();
    }
  }

  /** Note a change that cannot be placed: every read made before it is stale. */
  flush(): void {
    this.generation++;
    this.kept.clear();
    this.changes.clear();
    this.keptCells = 0;
  }

  /** The read of the area `key` names, if it is kept and nothing inside it has changed since. */
  get(key: string): ArrayValue | undefined {
    const read = this.kept.get(key);
    if (!read) {
      return undefined;
    }
    if (this.changedSince(read)) {
      this.drop(key, read);
      return undefined;
    }
    // Most recently used last, for eviction.
    this.kept.delete(key);
    this.kept.set(key, read);
    return read.array;
  }

  /** Where the record of changes stands: taken at the start of a read, to offer it with. */
  stamp(): number {
    return this.generation;
  }

  /**
   * Offer a read of an area, begun at `stamp`; it is kept from the second read of the same area
   * on. One during which a change was noted — a formula inside it evaluated by the read itself,
   * or a `flush` — is not kept: it may hold values from before the change.
   */
  offer(
    key: string,
    array: ArrayValue,
    stamp: number,
    sheet: string,
    top: number,
    left: number,
    bottom: number,
    right: number
  ): void {
    if (!this.readOnce.has(key)) {
      // Forgetting which ranges were read once only delays keeping one: a read beyond the limit
      // starts the count again.
      if (this.readOnce.size >= MAX_READ_ONCE) {
        this.readOnce.clear();
      }
      this.readOnce.add(key);
      return;
    }
    if (stamp !== this.generation) {
      return;
    }
    // Kept already when a read inside this one, through a formula it evaluated, read it too.
    const old = this.kept.get(key);
    if (old) {
      this.drop(key, old);
    }
    const cells = array.rows.length * (array.rows[0]?.length ?? 0);
    if (cells > MAX_KEPT_CELLS) {
      return;
    }
    this.kept.set(key, {
      array,
      generation: stamp,
      sheet,
      top,
      left,
      bottom,
      right,
      cells
    });
    this.keptCells += cells;
    this.keptAt = stamp;
    for (const [oldest, read] of this.kept) {
      if (this.keptCells <= MAX_KEPT_CELLS) {
        break;
      }
      this.drop(oldest, read);
    }
  }

  /**
   * Forget every change so far, after checking each kept read against them: one a change touches
   * is dropped, the rest are current now. Without this the record grows with every formula
   * evaluated.
   */
  private compact(): void {
    for (const [key, read] of this.kept) {
      if (this.changedSince(read)) {
        this.drop(key, read);
      } else {
        read.generation = this.generation;
      }
    }
    this.keptAt = this.generation;
    this.changes.clear();
    this.changesSinceCompaction = 0;
  }

  private drop(key: string, read: KeptRead): void {
    this.kept.delete(key);
    this.keptCells -= read.cells;
  }

  private changedSince(read: KeptRead): boolean {
    const columns = this.changes.get(read.sheet);
    if (!columns) {
      return false;
    }
    const touches = (list: readonly Change[] | undefined): boolean => {
      if (!list) {
        return false;
      }
      // Changes are in generation order: only those after the read can touch it.
      for (let i = list.length - 1; i >= 0 && list[i].generation > read.generation; i--) {
        if (list[i].top <= read.bottom && list[i].bottom >= read.top) {
          return true;
        }
      }
      return false;
    };
    if (read.right - read.left + 1 <= columns.size) {
      for (let col = read.left; col <= read.right; col++) {
        if (touches(columns.get(col))) {
          return true;
        }
      }
      return false;
    }
    for (const [col, list] of columns) {
      if (col >= read.left && col <= read.right && touches(list)) {
        return true;
      }
    }
    return false;
  }
}
