/**
 * Cell notes (classic comments): a text-box shape in the sheet's drawing, its `Obj` (`FtCmo` of type note, then
 * `FtNts`), a `TxO` with the text and formatting runs in `Continue` records, and a `Note` record naming the cell, the
 * object and the author ([MS-XLS] 2.4.179, 2.4.181, 2.4.329).
 *
 * The model keeps a note's box size (`width` / `height`, in points) but not its position or visibility (the XLSX
 * writer draws every note hidden, at Excel's default offset from its cell), so the same is done here: hidden, its
 * top-left one column right of the cell where Excel puts a new note, and its anchor's far corner wherever the box's
 * size reaches over the sheet's column widths and row heights — Excel's default box, 2 columns by 4 rows of the
 * default size, when the note has none.
 */
import type { WorksheetModel } from "@excel/core/worksheet";
import { decodeCell } from "@excel/utils/address";
import {
  anchorForSize,
  columnWidthPixels,
  rowHeightPixels,
  type SheetPixels
} from "@excel/xls/biff/note-geometry";
import { MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { isCompressible, stringCharacters, xlUnicodeString } from "@excel/xls/biff/writer";
import { BIFF8_MAX_COLUMNS, BIFF8_MAX_ROWS } from "@excel/xls/formula/ptg-encode";
import { escherProperties, ftCmo, type DrawingShape } from "@excel/xls/write/drawing";
import type { WrittenStyles } from "@excel/xls/write/styles";
import type { CellFormatTable } from "@excel/xlsb/styles";
import { commentsFromModel } from "@excel/xlsb/write/model-adapter";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

const MAX_NOTE_TEXT = 32_767;
/** Characters per `Continue` of text: 8,224 bytes less the high-byte flag. */
const COMPRESSED_CHUNK = 8223;
const WIDE_CHUNK = 4111;
/**
 * Formatting runs per `Continue` of `TxORuns` ([MS-XLS] 2.5.272): a run is eight bytes and never split, so as many
 * as fit whole; the rest go on in the next `Continue`.
 */
const RUNS_PER_RECORD = Math.floor(MAX_RECORD_DATA / 8);
/** `TxO.cbRuns` is sixteen bits and counts the closing run too: (8,190 + 1) × 8 is the last that fits. */
const MAX_RUNS = 8190;

/** One note, visited. */
interface PreparedNote {
  readonly row: number;
  readonly column: number;
  readonly author: string;
  readonly text: string;
  /** Formatting runs: the character each starts at and its `CellFormatTable` font index. */
  readonly runs: readonly { readonly at: number; readonly font: number }[];
  /** The box's size in points, when the model gives one. */
  readonly size?: { readonly width: number; readonly height: number };
}

/** A sheet's notes, visited: their count now, their shapes and `Note` records once the fonts are laid out. */
export interface PreparedNotes {
  readonly count: number;
  /** The drawing shapes, in the order whose object ids (1-based) the `Note` records name. */
  shapes(styles: WrittenStyles): DrawingShape[];
  /** The `Note` payloads, for notes placed as the first `count` shapes of the drawing. */
  records(): Uint8Array[];
}

export function prepareNotes(
  worksheet: WorksheetModel,
  formats: CellFormatTable,
  lose: (what: string) => void
): PreparedNotes {
  const notes: PreparedNote[] = [];
  // Gathered as the XLSB writer gathers them, so a streamed sheet's retained notes are reached too and an author the
  // model leaves out is named as both other writers name it.
  for (const comment of commentsFromModel(worksheet)) {
    const address = comment.ref;
    const position = decodeCell(address);
    if (position.r >= BIFF8_MAX_ROWS || position.c >= BIFF8_MAX_COLUMNS) {
      lose(`${address}: note beyond the edge of an .xls sheet`);
      continue;
    }
    let text = "";
    const runs: { at: number; font: number }[] = [];
    for (const piece of comment.texts) {
      const font = formats.internFont(piece.font);
      if (runs.length === 0 || runs[runs.length - 1]!.font !== font) {
        runs.push({ at: text.length, font });
      }
      text += piece.text ?? "";
    }
    if (text.length > MAX_NOTE_TEXT) {
      lose(`${address}: note text longer than ${MAX_NOTE_TEXT} characters, cut to fit`);
      text = text.slice(0, MAX_NOTE_TEXT);
    }
    const kept = runs.filter((run, index) => index === 0 || run.at < text.length);
    if (kept.length > MAX_RUNS) {
      lose(
        `${address}: note formatting past its ${MAX_RUNS}th run (the rest takes that run's font)`
      );
    }
    const width = comment.note?.width;
    const height = comment.note?.height;
    notes.push({
      row: position.r,
      column: position.c,
      ...(typeof width === "number" && typeof height === "number"
        ? { size: { width, height } }
        : {}),
      author: comment.author.slice(0, 54),
      text,
      runs: kept.slice(0, MAX_RUNS)
    });
  }
  return {
    count: notes.length,
    shapes: styles => {
      const pixels = sheetPixels(worksheet);
      return notes.map(note => noteShape(note, styles, pixels));
    },
    records: () =>
      notes.map((note, index) =>
        concatUint8Arrays([
          new BinaryWriter()
            .writeUint16(note.row)
            .writeUint16(note.column)
            .writeUint16(0) // grbit: hidden
            .writeUint16(index + 1)
            .toUint8Array(),
          xlUnicodeString(note.author),
          Uint8Array.of(0)
        ])
      )
  };
}

/** The sheet's column widths and row heights in pixels, from the model, for placing a note's far corner. */
function sheetPixels(worksheet: WorksheetModel): SheetPixels {
  const columns = (worksheet.cols ?? []) as readonly {
    readonly min: number;
    readonly max: number;
    readonly width?: number;
    readonly hidden?: boolean;
  }[];
  const defaultWidth = worksheet.properties?.defaultColWidth;
  const defaultColumn =
    typeof defaultWidth === "number" && defaultWidth > 0 ? columnWidthPixels(defaultWidth) : 64;
  const heights = new Map<number, number>();
  for (const row of (worksheet.rows ?? []) as readonly { number: number; height?: number }[]) {
    if (typeof row.height === "number") {
      heights.set(row.number - 1, row.height);
    }
  }
  const defaultRow = worksheet.properties?.defaultRowHeight ?? 15;
  return {
    column: index => {
      const column = columns.find(entry => entry.min <= index + 1 && index + 1 <= entry.max);
      return column === undefined || typeof column.width !== "number"
        ? defaultColumn
        : column.hidden
          ? 0
          : columnWidthPixels(column.width);
    },
    row: index => rowHeightPixels(heights.get(index) ?? defaultRow)
  };
}

function noteShape(note: PreparedNote, styles: WrittenStyles, pixels: SheetPixels): DrawingShape {
  const row1 = Math.max(0, note.row - 1);
  const start = {
    col1: Math.min(BIFF8_MAX_COLUMNS - 1, note.column + 1),
    dx1: 15,
    row1,
    dy1: 10
  };
  const anchor =
    note.size === undefined
      ? {
          ...start,
          col2: Math.min(BIFF8_MAX_COLUMNS - 1, note.column + 3),
          dx2: 15,
          row2: Math.min(BIFF8_MAX_ROWS - 1, row1 + 4),
          dy2: 4
        }
      : anchorForSize(start, note.size, pixels, {
          columns: BIFF8_MAX_COLUMNS,
          rows: BIFF8_MAX_ROWS
        });
  return {
    shapeType: 202,
    properties: escherProperties([
      [0x0080, 0], // lTxid
      [0x00bf, 0x00080000], // fFitTextToShape (use bit)
      [0x0158, 0], // cxk: connection sites
      [0x0181, 0x08000050], // fillColor: tooltip background
      [0x0183, 0x08000050], // fillBackColor
      [0x01bf, 0x00100010], // fNoFillHitTest
      [0x0201, 0x00000000], // shadowColor
      [0x023f, 0x00030003], // fShadow, fShadowObscured
      [0x03bf, 0x00020002] // fHidden
    ]),
    anchor: { flags: 0x0003, ...anchor },
    obj: id =>
      concatUint8Arrays([
        ftCmo(0x19, id, 0x4011), // fLocked | fPrint, and bit 14, as Excel writes a note
        // `FtNts`: a GUID identifying the note, not shared.
        new BinaryWriter().writeUint16(0x000d).writeUint16(0x0016).toUint8Array(),
        noteGuid(note),
        new BinaryWriter().writeUint16(0).writeUint32(0).toUint8Array(),
        new Uint8Array(4) // FtEnd
      ]),
    text: {
      txo: new BinaryWriter()
        .writeUint16(0x0212) // left, top, fLockText
        .writeUint16(0)
        .writeZeros(6)
        .writeUint16(note.text.length)
        .writeUint16(note.text.length === 0 ? 0 : (note.runs.length + 1) * 8)
        .writeUint16(0)
        .writeZeros(4)
        .toUint8Array(),
      continues:
        note.text.length === 0 ? [] : [...textChunks(note.text), ...runChunks(note, styles)]
    }
  };
}

/** The text, split so no `Continue` exceeds a record and none starts inside a surrogate pair. */
function textChunks(text: string): Uint8Array[] {
  const wide = !isCompressible(text);
  const size = wide ? WIDE_CHUNK : COMPRESSED_CHUNK;
  const out: Uint8Array[] = [];
  for (let at = 0; at < text.length;) {
    let end = Math.min(text.length, at + size);
    const last = text.charCodeAt(end - 1);
    if (end < text.length && last >= 0xd800 && last <= 0xdbff) {
      end--;
    }
    const piece = text.slice(at, end);
    out.push(concatUint8Arrays([Uint8Array.of(wide ? 1 : 0), stringCharacters(piece, wide)]));
    at = end;
  }
  return out;
}

/** The formatting runs and the closing run, {@link RUNS_PER_RECORD} to a `Continue`. */
function runChunks(note: PreparedNote, styles: WrittenStyles): Uint8Array[] {
  const runs = [
    ...note.runs.map(run => ({ at: run.at, font: styles.fontIndexOf(run.font) })),
    { at: note.text.length, font: 0 }
  ];
  const out: Uint8Array[] = [];
  for (let start = 0; start < runs.length; start += RUNS_PER_RECORD) {
    const writer = new BinaryWriter();
    for (const run of runs.slice(start, start + RUNS_PER_RECORD)) {
      writer.writeUint16(run.at).writeUint16(run.font).writeUint32(0);
    }
    out.push(writer.toUint8Array());
  }
  return out;
}

/** A stable GUID per note, from its position — Excel only needs it unique within the sheet. */
function noteGuid(note: PreparedNote): Uint8Array {
  return new BinaryWriter()
    .writeUint32(0x4e4f5445)
    .writeUint32(note.row)
    .writeUint32(note.column)
    .writeUint32(0x786c7300)
    .toUint8Array();
}
