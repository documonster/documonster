/**
 * The BIFF record layer ([MS-XLS] 2.1.4): records, their `Continue` records, and the string structures that are
 * split across them. BIFF5 (Excel 5.0/95) shares the record framing; its strings are the byte strings of
 * {@link biff5Strings}.
 *
 * A record is a 2-byte id, a 2-byte length and at most 8,224 bytes of payload. Longer data goes on
 * in `Continue` records that follow it, and the record is read as one logical payload made of fragments. The
 * fragment boundaries are kept rather than concatenated away, because a string that crosses one is not simply split:
 * each `Continue` that resumes a string's characters starts with a fresh `fHighByte` flag ([MS-XLS] 2.5.293), so the
 * same string can be stored compressed in one fragment and as UTF-16 in the next. Concatenating the fragments first
 * makes that flag byte part of the text.
 *
 * Strings in BIFF8 are UTF-16; a "compressed" one stores only the low byte of each code unit, which is Latin-1 — not
 * the workbook's code page, which governs only BIFF5 and earlier.
 */

import { XlsParseError } from "@excel/errors";
import type { CodePageText } from "@excel/xls/biff/code-page";
import { BiffId } from "@excel/xls/biff/record-ids";

/** One logical record: its id and the payload of the record and every `Continue` after it, fragment by fragment. */
export interface BiffRecord {
  readonly id: number;
  /** Stream offset of the record header. */
  readonly offset: number;
  /** The record's own payload first, then one entry per `Continue`. */
  readonly fragments: readonly Uint8Array[];
}

/**
 * Every record in a BIFF stream, with its `Continue` records gathered into it.
 *
 * That includes a drawing's: an `MsoDrawingGroup` whose BLIP store passes 8,224 bytes goes on in `Continue` records,
 * and they are the rest of its OfficeArt stream.
 *
 * @throws {XlsParseError} when a record's header claims more bytes than the stream holds.
 */
export function* iterateBiffRecords(stream: Uint8Array, where: string): Generator<BiffRecord> {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  let offset = 0;
  let pending: { id: number; offset: number; fragments: Uint8Array[] } | undefined;
  while (offset + 4 <= stream.length) {
    const id = view.getUint16(offset, true);
    const length = view.getUint16(offset + 2, true);
    const start = offset + 4;
    if (start + length > stream.length) {
      throw new XlsParseError(
        where,
        `record 0x${id.toString(16).padStart(4, "0")} at offset ${offset} claims ${length} bytes, ` +
          `${stream.length - start} remain`
      );
    }
    const payload = stream.subarray(start, start + length);
    if (id === BiffId.Continue && pending !== undefined) {
      pending.fragments.push(payload);
    } else {
      if (pending !== undefined) {
        yield pending;
      }
      pending = { id, offset, fragments: [payload] };
    }
    offset = start + length;
  }
  if (pending !== undefined) {
    yield pending;
  }
}

/**
 * A cursor over a record's fragments.
 *
 * Numeric fields may straddle a fragment boundary (Excel splits an `SST` anywhere outside a string's header), so
 * every read goes through {@link bytes}, which crosses boundaries transparently. Only the character data of a
 * string treats a boundary specially — see {@link BiffCursor.chars}.
 */
export class BiffCursor {
  private fragment = 0;
  private position = 0;

  constructor(
    private readonly fragments: readonly Uint8Array[],
    private readonly where: string
  ) {}

  /** A cursor over one payload, for a structure that is never split. */
  static of(data: Uint8Array, where: string): BiffCursor {
    return new BiffCursor([data], where);
  }

  /** Bytes left in the record, across every remaining fragment. */
  remaining(): number {
    let total = (this.fragments[this.fragment]?.length ?? 0) - this.position;
    for (let index = this.fragment + 1; index < this.fragments.length; index++) {
      total += this.fragments[index].length;
    }
    return total;
  }

  /** Bytes left in the current fragment. */
  remainingInFragment(): number {
    return (this.fragments[this.fragment]?.length ?? 0) - this.position;
  }

  /** Absolute offset within the concatenated payload. */
  offset(): number {
    let total = this.position;
    for (let index = 0; index < this.fragment; index++) {
      total += this.fragments[index].length;
    }
    return total;
  }

  /** Which fragment the last byte read came from: 0 for the record, 1 for its first `Continue`, and so on. */
  fragmentIndex(): number {
    return this.fragment;
  }

  private settle(): void {
    while (
      this.fragment < this.fragments.length &&
      this.position >= this.fragments[this.fragment].length &&
      this.fragment < this.fragments.length - 1
    ) {
      this.fragment++;
      this.position = 0;
    }
  }

  /** The next `count` bytes, copied when they straddle fragments. */
  bytes(count: number): Uint8Array {
    this.settle();
    const current = this.fragments[this.fragment];
    if (current !== undefined && this.position + count <= current.length) {
      const out = current.subarray(this.position, this.position + count);
      this.position += count;
      return out;
    }
    if (count > this.remaining()) {
      throw new XlsParseError(
        this.where,
        `needs ${count} byte(s) at offset ${this.offset()}, ${this.remaining()} remain`
      );
    }
    const out = new Uint8Array(count);
    let filled = 0;
    while (filled < count) {
      this.settle();
      const fragment = this.fragments[this.fragment];
      const take = Math.min(count - filled, fragment.length - this.position);
      out.set(fragment.subarray(this.position, this.position + take), filled);
      filled += take;
      this.position += take;
    }
    return out;
  }

  skip(count: number): void {
    this.bytes(count);
  }

  u8(): number {
    return this.bytes(1)[0];
  }

  u16(): number {
    const b = this.bytes(2);
    return b[0] | (b[1] << 8);
  }

  i16(): number {
    const value = this.u16();
    return value >= 0x8000 ? value - 0x10000 : value;
  }

  u32(): number {
    const b = this.bytes(4);
    return (b[0] | (b[1] << 8) | (b[2] << 16) | (b[3] << 24)) >>> 0;
  }

  i32(): number {
    return this.u32() | 0;
  }

  f64(): number {
    const b = this.bytes(8);
    return new DataView(b.buffer, b.byteOffset, 8).getFloat64(0, true);
  }

  /**
   * `count` characters of a string whose first fragment is compressed when `highByte` is false.
   *
   * When the characters run into the next fragment, that fragment's first byte is a new `fHighByte` and the rest
   * of the characters are read in the form it gives ([MS-XLS] 2.5.293, "string split across Continue").
   */
  chars(count: number, highByte: boolean): string {
    let text = "";
    let wide = highByte;
    let left = count;
    while (left > 0) {
      if (this.remainingInFragment() <= 0) {
        // The characters resume in the next fragment, which opens with its own `fHighByte`. This holds even when the
        // split falls straight after the string's header, before its first character.
        if (this.fragment >= this.fragments.length - 1) {
          throw new XlsParseError(
            this.where,
            `a string needs ${left} more character(s) than the record holds`
          );
        }
        this.fragment++;
        this.position = 0;
        wide = (this.u8() & 0x01) !== 0;
        continue;
      }
      const fragment = this.fragments[this.fragment];
      const take = Math.min(left, Math.floor(this.remainingInFragment() / (wide ? 2 : 1)));
      if (take === 0) {
        throw new XlsParseError(this.where, "a UTF-16 character is split across a Continue record");
      }
      const codes = new Array<number>(take);
      for (let index = 0; index < take; index++) {
        const at = this.position + (wide ? index * 2 : index);
        codes[index] = wide ? fragment[at] | (fragment[at + 1] << 8) : fragment[at];
      }
      text += String.fromCharCode(...codes);
      this.position += wide ? take * 2 : take;
      left -= take;
    }
    return text;
  }
}

/** A string with the formatting runs and phonetic data it may carry. */
export interface BiffString {
  readonly text: string;
  /** `[charIndex, fontIndex]` pairs ([MS-XLS] 2.5.129 FormatRun), in order. */
  readonly runs?: readonly (readonly [number, number])[];
}

/**
 * An `XLUnicodeString` ([MS-XLS] 2.5.294, `cch` 16-bit) or `ShortXLUnicodeString` (2.5.240, `cch` 8-bit): the count,
 * the `fHighByte` flag, the characters.
 */
export function readXlUnicodeString(cursor: BiffCursor, countSize: 1 | 2 = 2): string {
  const count = countSize === 1 ? cursor.u8() : cursor.u16();
  const flags = cursor.u8();
  return cursor.chars(count, (flags & 0x01) !== 0);
}

/**
 * An `XLUnicodeStringNoCch` (2.5.296): the flag and the characters, the count given by the record.
 */
export function readXlUnicodeStringNoCch(cursor: BiffCursor, count: number): string {
  const flags = cursor.u8();
  return cursor.chars(count, (flags & 0x01) !== 0);
}

/**
 * How a substream spells a string.
 *
 * BIFF8 stores UTF-16, each string opening with an `fHighByte` flag. BIFF5 stores bytes in the workbook's code page
 * (its `CodePage` record), with no flag. Most records that hold a string are laid out alike in both, so a record reader
 * takes the spelling from here and is written once; where the two differ in more than the string (a count of another
 * width), the reader branches on {@link BiffStrings.version}.
 */
export interface BiffStrings {
  readonly version: 5 | 8;
  /** A counted string: `XLUnicodeString` (16-bit count) or `ShortXLUnicodeString` (8-bit) in BIFF8, bytes in BIFF5. */
  counted(cursor: BiffCursor, countSize: 1 | 2): string;
  /** `count` characters whose count the record states elsewhere: `XLUnicodeStringNoCch`, or `count` bytes. */
  uncounted(cursor: BiffCursor, count: number): string;
}

export const BIFF8_STRINGS: BiffStrings = {
  version: 8,
  counted: readXlUnicodeString,
  uncounted: readXlUnicodeStringNoCch
};

/** BIFF5's strings, in the workbook's code page. */
export function biff5Strings(text: CodePageText): BiffStrings {
  return {
    version: 5,
    counted: (cursor, countSize) =>
      text.decode(cursor.bytes(countSize === 1 ? cursor.u8() : cursor.u16())),
    uncounted: (cursor, count) => text.decode(cursor.bytes(count))
  };
}

/**
 * An `XLUnicodeRichExtendedString` ([MS-XLS] 2.5.293), the shared-string table's entry: the text, its formatting
 * runs (`fRichSt`) and its phonetic block (`fExtSt`), which is skipped — the model has no place for it.
 */
export function readRichExtendedString(cursor: BiffCursor): BiffString {
  const count = cursor.u16();
  const flags = cursor.u8();
  const runCount = (flags & 0x08) !== 0 ? cursor.u16() : 0;
  const extSize = (flags & 0x04) !== 0 ? cursor.u32() : 0;
  const text = cursor.chars(count, (flags & 0x01) !== 0);
  let runs: [number, number][] | undefined;
  if (runCount > 0) {
    runs = [];
    for (let index = 0; index < runCount; index++) {
      const at = cursor.u16();
      const font = cursor.u16();
      runs.push([at, font]);
    }
  }
  if (extSize > 0) {
    cursor.skip(Math.min(extSize, cursor.remaining()));
  }
  return runs === undefined ? { text } : { text, runs };
}

/** The shared-string table of an `SST` record ([MS-XLS] 2.4.265): `cstTotal`, `cstUnique`, then the strings. */
export function readSharedStringTable(record: BiffRecord, where: string): BiffString[] {
  const cursor = new BiffCursor(record.fragments, where);
  cursor.u32();
  const unique = cursor.u32();
  const strings: BiffString[] = [];
  for (let index = 0; index < unique && cursor.remaining() > 0; index++) {
    strings.push(readRichExtendedString(cursor));
  }
  return strings;
}
