import type { NoteConfig, NoteModel } from "@excel/core/cell";
import { deepMerge } from "@utils/object";

/**
 * Plain-data representation of a cell comment (note).
 *
 * De-classed domain model: a bare record carrying the authored note payload
 * plus optional author, with flat helpers ({@link noteModel} /
 * {@link noteFromModel}) replacing the former getter/setter + static factory.
 */
export interface NoteData {
  note: string | NoteConfig | undefined;
  author: string | undefined;
}

/** Default geometry/protection applied to every cell comment on serialization. */
const DEFAULT_CONFIGS: NoteModel = {
  note: {
    margins: {
      insetmode: "auto",
      inset: [0.13, 0.13, 0.25, 0.25]
    },
    protection: {
      locked: "True",
      lockText: "True"
    },
    editAs: "absolute"
  },
  type: "note"
};

/** Create a note record from an authored payload (string or full config). */
export function noteCreate(note?: string | NoteConfig, author?: string): NoteData {
  return { note, author };
}

/**
 * Structural guard: is `value` a {@link NoteData} record (vs a raw
 * {@link NoteConfig})? A note record always carries the `note`/`author` keys
 * (either may be `undefined`), whereas a `NoteConfig` carries `texts`/geometry.
 */
export function isNoteData(value: unknown): value is NoteData {
  return (
    typeof value === "object" &&
    value !== null &&
    "note" in value &&
    "author" in value &&
    !("texts" in value)
  );
}

/** Serialize a note record to its persisted {@link NoteModel}. */
export function noteModel(n: NoteData): NoteModel {
  let value: NoteModel;
  switch (typeof n.note) {
    case "string":
      value = {
        type: "note",
        note: {
          texts: [{ text: n.note }]
        }
      };
      break;
    default:
      value = {
        type: "note",
        note: n.note ?? {}
      };
      break;
  }
  // Suitable for all cell comments
  const result = deepMerge<NoteModel>({}, DEFAULT_CONFIGS, value);
  if (n.author !== undefined) {
    result.author = n.author;
  }
  return result;
}

/** Whether a note's box is the one every note is written with unless it says otherwise. */
function isDefaultBox(note: NoteConfig): boolean {
  const defaults = DEFAULT_CONFIGS.note;
  const inset = note.margins?.inset;
  return (
    note.width === undefined &&
    note.height === undefined &&
    note.left === undefined &&
    note.top === undefined &&
    (note.margins?.insetmode ?? defaults.margins!.insetmode) === defaults.margins!.insetmode &&
    (inset === undefined ||
      (inset.length === defaults.margins!.inset!.length &&
        inset.every((value, index) => value === defaults.margins!.inset![index]))) &&
    (note.protection?.locked ?? defaults.protection!.locked) === defaults.protection!.locked &&
    (note.protection?.lockText ?? defaults.protection!.lockText) ===
      defaults.protection!.lockText &&
    (note.editAs ?? defaults.editAs) === defaults.editAs
  );
}

/** Build a note record from a persisted {@link NoteModel}. */
export function noteFromModel(model: NoteModel): NoteData {
  const { note } = model;
  const { texts } = note;
  // A single, plain text run in the default box can be flattened back to a simple string. Anything else about the
  // box — its size, margins, protection or how it moves with its cells — keeps the full config, so it survives the
  // model round-trip. (`anchor` is the anchor as read, which nothing writes, so it does not count.)
  const payload =
    texts && texts.length === 1 && Object.keys(texts[0]).length === 1 && isDefaultBox(note)
      ? texts[0].text
      : note;
  return { note: payload, author: model.author };
}

/**
 * A note read from a file, in the form loading a {@link NoteModel} gives it: a single plain run is held as its text,
 * anything else as its full configuration with the default box. A reader building a workbook through the cell API
 * stores this, so its workbook is the one `Workbook.setModel` of the same notes would have made.
 */
export function noteAsRead(note: string | NoteConfig, author?: string): NoteData {
  return noteFromModel(noteModel(noteCreate(note, author)));
}
