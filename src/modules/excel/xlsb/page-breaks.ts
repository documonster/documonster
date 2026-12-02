import { XlsbReader } from "@excel/xlsb/binary";
/**
 * Page breaks: `BrtBrk` inside a `BrtBeginRwBrk` or `BrtBeginColBrk` scope.
 *
 * **The record does not say which axis it is on.** All three of its indices are `Rw_Col` — an untyped
 * 32-bit index — and their meaning comes entirely from which scope encloses the record. In a row-break
 * scope `unRwCol` is a row and the other two bound it across columns; in a column-break scope the roles
 * swap. Since no index is converted or bounded here, one codec serves both scopes without knowing which.
 *
 * Layout from MS-XLSB 2.4.315. **Every index is zero-based, in the record and in the model alike**, so none
 * is converted: `CT_Break` stores the same three numbers (ECMA-376 §18.3.1.1: "zero-based row or column Id
 * of the page break. Breaks occur above the specified row and left of the specified column"). Excel shows
 * it: saving `<brk id="20" max="16383" man="1"/>` as `.xlsb` writes `unRwCol = 20`, `unColRwStrt = 0`,
 * `unColRwEnd = 16383`. This codec used to treat the model as one-based and shift every index by one, so a
 * break moved a row (or column) earlier on each write and a row later on each read — a round trip through
 * this library alone hid it, and only a file crossing to Excel or to XLSX showed it.
 */
import { BinaryWriter } from "@utils/binary";

/**
 * One page break, in the model's shape (`RowBreak` / `ColBreak`).
 *
 * `id` is the zero-based row or column the break sits before. `min`/`max` bound the break across the other
 * axis, zero-based; an absent `min` is 0. `man` records whether a person placed it or Excel did when the
 * content overflowed the page, and `pt` whether a pivot table did.
 */
export interface SheetBreak {
  readonly id: number;
  readonly min?: number;
  readonly max: number;
  readonly man: number;
  readonly pt?: number;
}

/**
 * Serialise a `BrtBrk`.
 *
 * Every index is written as the model holds it, including one past the sheet's edge: that is what Excel writes, having
 * read `<brk id="2000000"/>` or `max="99999"` from an XLSX, and what it reads back. Clamping them, as this did, put a
 * break above the last row and turned a span lying past the edge into one on the last column — places nobody set.
 * The writers' check has made every index an `xsd:unsignedInt`, which is what a `Rw_Col` holds, and `min <= max`.
 */
export function encodeBreak(entry: SheetBreak): Uint8Array {
  return (
    new BinaryWriter()
      .writeUint32(entry.id)
      .writeUint32(entry.min ?? 0)
      .writeUint32(entry.max)
      // `fMan`: set when a person placed the break. An automatic break is Excel's own pagination and is
      // recomputed on open, so writing one back would pin a decision nobody made.
      .writeUint32(entry.man === 0 ? 0 : 1)
      .writeUint32(entry.pt === 1 ? 1 : 0)
      .toUint8Array()
  );
}

/** Read a `BrtBrk`, or `undefined` when the payload is short. */
export function readBreak(payload: Uint8Array, part: string): SheetBreak | undefined {
  try {
    const reader = new XlsbReader(payload, 0, part);
    const id = reader.readUint32();
    const min = reader.readUint32();
    const max = reader.readUint32();
    const man = reader.readUint32();
    const pivot = reader.readUint32();
    // `min` and `pt` are left out at their defaults, as the XLSX reader leaves them out of a break Excel wrote.
    return {
      id,
      ...(min === 0 ? {} : { min }),
      max,
      man: man === 0 ? 0 : 1,
      ...(pivot === 0 ? {} : { pt: 1 })
    };
  } catch {
    // A truncated record costs that break, not the sheet.
    return undefined;
  }
}
