/**
 * What a note's VML shape adds to the note its comments part holds, shared by the XLSX and XLSB readers so a workbook
 * reads to the same notes from either container: the text box's margins, the shape's protection and `editAs`, the
 * `x:Anchor` text as read, and the box's size and position — which are what the anchor spans and where it starts,
 * because Excel places and sizes a note by the anchor alone (see `vmlAnchorSizePoints` and `vmlAnchorPosition`).
 */

import type { NoteConfig } from "@excel/core/cell";
import {
  noteBoxSize,
  type SheetPixels,
  vmlAnchorPosition,
  vmlAnchorSizePoints
} from "@excel/utils/note-geometry";

/** A note's shape as `VmlShapeXform` parses it. */
export interface VmlNoteShape {
  readonly margins?: NoteConfig["margins"];
  readonly protection?: NoteConfig["protection"];
  readonly editAs?: string;
  readonly anchor?: string;
  readonly width?: number;
  readonly height?: number;
  /** The note's cell, one-based, from `x:Row` / `x:Column` (which are zero-based). */
  readonly row?: number;
  readonly col?: number;
}

/** `note` with what its shape says, the cell's position (zero-based) and the sheet's pixels measuring its anchor. */
export function withVmlNote<Note extends NoteConfig>(
  note: Note,
  shape: VmlNoteShape,
  cell: { readonly row: number; readonly col: number },
  pixels: SheetPixels
): Note {
  const { width: _width, height: _height, ...rest } = note;
  const anchor = typeof shape.anchor === "string" ? shape.anchor : "";
  const size =
    anchor === ""
      ? noteBoxSize(shape)
      : vmlAnchorSizePoints(anchor, cell, noteBoxSize(shape), pixels);
  const position = anchor === "" ? undefined : vmlAnchorPosition(anchor, cell, pixels);
  return {
    ...rest,
    ...(shape.margins === undefined ? {} : { margins: shape.margins }),
    ...(shape.protection === undefined ? {} : { protection: shape.protection }),
    ...(shape.editAs === undefined ? {} : { editAs: shape.editAs }),
    ...(anchor === "" ? {} : { anchor }),
    ...size,
    ...position
  } as Note;
}
