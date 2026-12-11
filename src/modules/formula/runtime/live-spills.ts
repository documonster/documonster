/** The dynamic arrays spilled so far, one rectangle per master, indexed by column. */
export interface SpillFootprint {
  readonly masterKey: string;
  readonly sheet: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export class LiveSpills {
  private readonly byMaster = new Map<string, SpillFootprint>();
  /** Per sheet, per column, the spills covering that column. */
  private readonly byColumn = new Map<string, Map<number, SpillFootprint[]>>();

  /** Record that `masterKey`, at `top`:`left` of `sheet`, spills `height` × `width` cells. */
  add(
    masterKey: string,
    sheet: string,
    top: number,
    left: number,
    height: number,
    width: number
  ): SpillFootprint {
    this.remove(masterKey);
    const footprint: SpillFootprint = {
      masterKey,
      sheet,
      top,
      left,
      bottom: top + height - 1,
      right: left + width - 1
    };
    this.byMaster.set(masterKey, footprint);
    let columns = this.byColumn.get(sheet);
    if (!columns) {
      columns = new Map();
      this.byColumn.set(sheet, columns);
    }
    for (let col = footprint.left; col <= footprint.right; col++) {
      let list = columns.get(col);
      if (!list) {
        list = [];
        columns.set(col, list);
      }
      list.push(footprint);
    }
    return footprint;
  }

  /** Forget `masterKey`'s spill; the footprint it had, if any. */
  remove(masterKey: string): SpillFootprint | undefined {
    const footprint = this.byMaster.get(masterKey);
    if (!footprint) {
      return undefined;
    }
    this.byMaster.delete(masterKey);
    const columns = this.byColumn.get(footprint.sheet)!;
    for (let col = footprint.left; col <= footprint.right; col++) {
      const list = columns.get(col)!;
      list.splice(list.indexOf(footprint), 1);
      if (list.length === 0) {
        columns.delete(col);
      }
    }
    return footprint;
  }

  /** The spill footprint of `masterKey`, if it spills. */
  footprintOf(masterKey: string): SpillFootprint | undefined {
    return this.byMaster.get(masterKey);
  }

  /** The spills on `sheet` that reach into the area `top`:`left`–`bottom`:`right`. */
  overlapping(
    sheet: string,
    top: number,
    left: number,
    bottom: number,
    right: number
  ): Set<SpillFootprint> {
    const found = new Set<SpillFootprint>();
    const columns = this.byColumn.get(sheet);
    if (!columns) {
      return found;
    }
    const visit = (list: readonly SpillFootprint[]) => {
      for (const footprint of list) {
        if (footprint.top <= bottom && footprint.bottom >= top) {
          found.add(footprint);
        }
      }
    };
    if (right - left + 1 <= columns.size) {
      for (let col = left; col <= right; col++) {
        visit(columns.get(col) ?? []);
      }
    } else {
      for (const [col, list] of columns) {
        if (col >= left && col <= right) {
          visit(list);
        }
      }
    }
    return found;
  }

  /** Whether anything has spilled on `sheet`. */
  hasSheet(sheet: string): boolean {
    return (this.byColumn.get(sheet)?.size ?? 0) > 0;
  }

  /** The spill that fills `row`:`col` of `sheet` — its master's own cell excluded. */
  find(sheet: string, row: number, col: number): SpillFootprint | undefined {
    const list = this.byColumn.get(sheet)?.get(col);
    if (!list) {
      return undefined;
    }
    for (const footprint of list) {
      if (
        row >= footprint.top &&
        row <= footprint.bottom &&
        (row !== footprint.top || col !== footprint.left)
      ) {
        return footprint;
      }
    }
    return undefined;
  }
}
