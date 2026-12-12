/**
 * `FRTHeader` (MS-XLSB 2.5.61): the head of every *future record*.
 *
 * A future record carries the references a newer feature uses in its header rather than in its own fields, so that
 * an application that does not know the record can still adjust them as rows and columns move. Four flag bits say
 * which of four optional blocks follow, in this order:
 *
 * ```text
 * flags        u32: fRef (bit 0), fSqref (bit 1), fFormula (bit 2), fRelID (bit 3)
 * FRTRefs      cref,     then cref × (flags u32, RfX)                     — when fRef
 * FRTSqrefs    csqref,   then csqref × (flags u32, crfx i32, crfx × RfX)  — when fSqref
 * FRTFormulas  cformula, then cformula × (flags u32, cce, cb, rgce, rgcb) — when fFormula
 * FRTRelID     XLWideString                                             — when fRelID
 * ```
 *
 * Shared by the sparkline, data-validation and conditional-formatting records, which is why it has a module of its
 * own: the layout has two details that are easy to get wrong and that a reader and a writer copied from each other
 * would both get wrong together — see {@link encodeFrtHeader}.
 */
import {
  encodeRange,
  readRange,
  readSheetRange,
  readWideString,
  type BiffRange,
  type XlsbReader
} from "@excel/xlsb/binary";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** One `FRTParsedFormula`: its tokens and their ancillary block. */
export interface FrtFormula {
  readonly rgce: Uint8Array;
  readonly extra: Uint8Array;
}

/** What an `FRTHeader` carries that its record uses. */
export interface FrtHeaderBlocks {
  /** The `FRTSqrefs` block: one entry per `FRTSqref`, each its ranges. Absent when `fSqref` is clear. */
  readonly sqrefs?: readonly (readonly BiffRange[])[];
  /** The `FRTFormulas` block, in order. Absent when `fFormula` is clear. */
  readonly formulas?: readonly FrtFormula[];
}

/** `FRTSqref.fDoAdjust`, which MUST be 1. */
const SQREF_DO_ADJUST = 1 << 1;
/** `FRTFormula.reserved2`, which MUST be 1. */
const FORMULA_RESERVED2 = 1 << 1;

/**
 * An `FRTHeader` with the blocks given, and only those. A header with nothing set is four zero bytes — an
 * `FRTBlank`, which is what a collection-opening future record carries.
 *
 * Two details, both found against Excel's own records rather than read off the specification:
 *
 * - **No `reserved` word between an `FRTSqref`'s flags and its `crfx`.** One was written once, which put `crfx` where
 *   the first range's row goes: Excel read zero ranges and took every later field from the wrong offset.
 * - **Both lengths before either blob** in an `FRTParsedFormula` — `cce`, `cb`, `rgce`, `rgcb` — where a
 *   `CellParsedFormula` interleaves them (`cce`, `rgce`, `cb`, `rgcb`).
 */
export function encodeFrtHeader(blocks: FrtHeaderBlocks = {}): Uint8Array {
  const { sqrefs, formulas } = blocks;
  let flags = 0;
  flags |= sqrefs === undefined ? 0 : 1 << 1;
  flags |= formulas === undefined ? 0 : 1 << 2;
  const parts: Uint8Array[] = [new BinaryWriter().writeUint32(flags).toUint8Array()];
  if (sqrefs !== undefined) {
    parts.push(new BinaryWriter().writeUint32(sqrefs.length).toUint8Array());
    for (const ranges of sqrefs) {
      parts.push(
        new BinaryWriter().writeUint32(SQREF_DO_ADJUST).writeInt32(ranges.length).toUint8Array(),
        ...ranges.map(range => encodeRange(range))
      );
    }
  }
  if (formulas !== undefined) {
    parts.push(new BinaryWriter().writeUint32(formulas.length).toUint8Array());
    for (const { rgce, extra } of formulas) {
      parts.push(
        new BinaryWriter()
          .writeUint32(FORMULA_RESERVED2)
          .writeUint32(rgce.length)
          .writeUint32(extra.length)
          .toUint8Array(),
        rgce,
        extra
      );
    }
  }
  return concatUint8Arrays(parts);
}

/**
 * Read an `FRTHeader`, leaving `reader` at the record's own fields.
 *
 * Every block is consumed whatever the record does with it — a record that does not use one may still carry it, and
 * skipping it by a fixed length would shift every field after it. `what` names the record in an error about a range
 * off the sheet's grid.
 */
export function readFrtHeader(reader: XlsbReader, what: string): Required<FrtHeaderBlocks> {
  const flags = reader.readUint32();
  const sqrefs: BiffRange[][] = [];
  const formulas: FrtFormula[] = [];
  if ((flags & 1) !== 0) {
    // `FRTRefs`: references this library does not model on any record it reads.
    const count = reader.readUint32();
    for (let index = 0; index < count; index++) {
      reader.readUint32();
      readRange(reader);
    }
  }
  if (((flags >> 1) & 1) !== 0) {
    const count = reader.readUint32();
    for (let index = 0; index < count; index++) {
      reader.readUint32(); // the FRTSqref flag word
      // `crfx` is signed: a negative count is the specification's "null array", which holds no range.
      const ranges = Math.max(0, reader.readInt32());
      const entry: BiffRange[] = [];
      for (let range = 0; range < ranges; range++) {
        entry.push(readSheetRange(reader, what));
      }
      sqrefs.push(entry);
    }
  }
  if (((flags >> 2) & 1) !== 0) {
    const count = reader.readUint32();
    for (let index = 0; index < count; index++) {
      reader.readUint32(); // the FRTFormula flag word
      const cce = reader.readUint32();
      const cb = reader.readUint32();
      formulas.push({ rgce: reader.readBytes(cce), extra: reader.readBytes(cb) });
    }
  }
  if (((flags >> 3) & 1) !== 0) {
    readWideString(reader, reader.part); // `FRTRelID`: a relationship id
  }
  return { sqrefs, formulas };
}

/** This library's future-record version stamp. Any value is legal; see `frtProductVersion`. */
const FRT_VERSION = 1;

/**
 * `BrtFRTBegin`'s payload: an `FRTProductVersion` (MS-XLSB 2.5.62) — a `u16` version then a 15-bit product id.
 *
 * **Nothing validates it.** Across the pinned corpus and every Excel-authored reference here the field takes
 * six distinct values (versions 3586, 3843, 4352, 4355 and a `product` of 2 from a non-Excel writer), which is
 * why the oracle already treats `BrtFRTBegin` as a benign difference. It is a stamp saying who wrote the block.
 *
 * `product` is left 0 and the version is this library's own rather than a copy of an Excel build number: a
 * borrowed build number is a claim about which Excel wrote the file, and the field is free.
 */
export function frtProductVersion(): Uint8Array {
  return new BinaryWriter().writeUint16(FRT_VERSION).writeUint16(0).toUint8Array();
}
