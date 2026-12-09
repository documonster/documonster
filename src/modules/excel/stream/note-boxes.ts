/**
 * The boxes of a streamed sheet's notes, placed once the rows they span are known.
 *
 * A note's VML `x:Anchor` names the cell its box ends in, which depends on the heights of the rows the box runs
 * through — rows after the note's own, which a streaming writer has not been given yet when the note arrives. So a
 * note's box waits here until every row it reaches is written (a row never written has the default height, so a box
 * is settled once the last row written is at or past its end), and is settled with the defaults when the sheet is
 * committed. A box can also start any distance above its note (`NoteConfig.top`), so the height of every row written
 * with one of its own is kept — two bytes a row, at most two megabytes for a sheet of Excel's 1,048,576 rows.
 */

import {
  type NotePosition,
  OOXML_SHEET_LIMITS,
  type SheetPixels,
  type SheetSizes,
  modelSheetPixels,
  noteBoxSize,
  notePosition,
  noteVmlAnchor,
  rowHeightPixels
} from "@excel/utils/note-geometry";

/** A note waiting for its box: its cell (one-based), the size it asks for, and what to do with the anchor. */
interface PendingBox {
  readonly row: number;
  readonly col: number;
  readonly size: { readonly width: number; readonly height: number } | undefined;
  readonly position: NotePosition | undefined;
  readonly settle: (anchor: number[]) => void;
}

export class NoteBoxes {
  private readonly pending: PendingBox[] = [];
  /** By zero-based row, its height in pixels plus one; 0 for a row of the default height. */
  private rowPixels = new Uint16Array(0);
  private lastRow = 0;
  private columns: SheetSizes["cols"] = [];
  private properties: SheetSizes["properties"] = {};

  /** The sheet's columns and defaults, which a streamed sheet fixes with its first row. */
  setSheet(columns: SheetSizes["cols"], properties: SheetSizes["properties"]): void {
    this.columns = columns;
    this.properties = properties;
  }

  /** A note on `ref`'s cell, whose box `settle` is given once it can be placed. */
  add(
    cell: { readonly row: number; readonly col: number },
    note:
      | {
          readonly width?: number;
          readonly height?: number;
          readonly left?: number;
          readonly top?: number;
        }
      | undefined,
    settle: (anchor: number[]) => void
  ): void {
    this.pending.push({
      row: cell.row,
      col: cell.col,
      size: noteBoxSize(note),
      position: notePosition(note),
      settle
    });
    this.settle(false);
  }

  /** A row written, in order; its height in points, if it has one of its own. */
  rowWritten(number: number, height: number | undefined): void {
    this.lastRow = Math.max(this.lastRow, number);
    if (typeof height === "number") {
      if (number > this.rowPixels.length) {
        const grown = new Uint16Array(
          Math.min(OOXML_SHEET_LIMITS.rows, Math.max(number, this.rowPixels.length * 2, 1024))
        );
        grown.set(this.rowPixels);
        this.rowPixels = grown;
      }
      this.rowPixels[number - 1] = Math.min(0xfffe, rowHeightPixels(height)) + 1;
    }
    this.settle(false);
  }

  /** Every box still waiting, placed over the rows known: the sheet is complete. */
  flush(): void {
    this.settle(true);
  }

  private settle(all: boolean): void {
    if (this.pending.length === 0) {
      return;
    }
    const sheet = modelSheetPixels({ cols: this.columns, properties: this.properties });
    const pixels: SheetPixels = {
      column: index => sheet.column(index),
      row: index => {
        const stored = this.rowPixels[index] ?? 0;
        return stored === 0 ? sheet.row(index) : stored - 1;
      }
    };
    const waiting: PendingBox[] = [];
    for (const box of this.pending) {
      const anchor = noteVmlAnchor(
        { row: box.row - 1, col: box.col - 1 },
        box.size,
        pixels,
        OOXML_SHEET_LIMITS,
        box.position
      );
      // `anchor[6]` is the zero-based row the box ends in: settled once that row and every one before it is known.
      if (all || anchor[6]! + 1 <= this.lastRow) {
        box.settle(anchor);
      } else {
        waiting.push(box);
      }
    }
    this.pending.splice(0, this.pending.length, ...waiting);
  }
}
