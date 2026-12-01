/**
 * BIFF8 record encoding: records, `Continue` splitting, and the string forms [MS-XLS] 2.5.293–2.5.296 defines.
 *
 * A record is a two-byte id, a two-byte length and at most {@link MAX_RECORD_DATA} bytes of payload. Longer data is
 * carried by `Continue` records that follow it — but only for records whose grammar says so (`SST`, `TxO`, `Obj`,
 * `MsoDrawingGroup`, a `Lbl`'s formula…). Everything else has to be split by its *writer* into several complete
 * records (`MergeCells` at 1026 ranges each), so {@link BiffStreamBuilder.append} refuses an oversized payload rather
 * than splitting it into `Continue` records the reader would not expect.
 *
 * Strings are the one place a split needs care: a character run broken across a `Continue` boundary restarts with a
 * fresh option byte in the continuation (MS-XLS 2.5.293), and a string's header — its count, option byte and run
 * count — must never itself be split. {@link SstBuilder} owns that rule for the shared-string table, the only
 * structure here whose strings can reach a boundary.
 */
import { ExcelError } from "@excel/errors";
import { BIFF8_VERSION, BiffId, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { BinaryWriter, concatUint8Arrays, stringToUtf16Le } from "@utils/binary";

export { BIFF8_VERSION };

/** Whether every UTF-16 code unit of `text` fits in one byte, so the string can be stored compressed (`fHighByte` 0). */
export function isCompressible(text: string): boolean {
  for (let index = 0; index < text.length; index++) {
    if (text.charCodeAt(index) > 0xff) {
      return false;
    }
  }
  return true;
}

/** The character bytes of `text`, one byte per character when `highByte` is false and UTF-16LE otherwise. */
export function stringCharacters(text: string, highByte: boolean): Uint8Array {
  if (highByte) {
    return stringToUtf16Le(text);
  }
  const bytes = new Uint8Array(text.length);
  for (let index = 0; index < text.length; index++) {
    bytes[index] = text.charCodeAt(index);
  }
  return bytes;
}

/** `XLUnicodeString` — a 16-bit character count, the option byte, then the characters. */
export function xlUnicodeString(text: string): Uint8Array {
  const highByte = !isCompressible(text);
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(text.length)
      .writeUint8(highByte ? 1 : 0)
      .toUint8Array(),
    stringCharacters(text, highByte)
  ]);
}

/** `ShortXLUnicodeString` — an 8-bit character count, the option byte, then the characters. At most 255 characters. */
export function shortXlUnicodeString(text: string): Uint8Array {
  if (text.length > 0xff) {
    throw new ExcelError(
      `Write XLS: a ShortXLUnicodeString holds at most 255 characters, got ${text.length}`
    );
  }
  const highByte = !isCompressible(text);
  return concatUint8Arrays([
    Uint8Array.of(text.length, highByte ? 1 : 0),
    stringCharacters(text, highByte)
  ]);
}

/** `XLUnicodeStringNoCch` — the option byte and the characters; the count is stored elsewhere in the record. */
export function xlUnicodeStringNoCch(text: string): Uint8Array {
  const highByte = !isCompressible(text);
  return concatUint8Arrays([Uint8Array.of(highByte ? 1 : 0), stringCharacters(text, highByte)]);
}

/**
 * One encoded record: header and payload.
 *
 * Every writer checks the limits of what it encodes and reports what does not fit, so an oversized payload here is a
 * writer that missed one — a bug, refused with the module's error rather than written as a corrupt length.
 */
export function encodeRecord(id: number, payload: Uint8Array = new Uint8Array(0)): Uint8Array {
  if (payload.length > MAX_RECORD_DATA) {
    throw new ExcelError(
      `Write XLS: record 0x${id.toString(16)} carries ${payload.length} bytes, more than the ${MAX_RECORD_DATA} a BIFF8 record holds`
    );
  }
  const bytes = new Uint8Array(4 + payload.length);
  bytes[0] = id & 0xff;
  bytes[1] = id >>> 8;
  bytes[2] = payload.length & 0xff;
  bytes[3] = payload.length >>> 8;
  bytes.set(payload, 4);
  return bytes;
}

/**
 * A record whose payload may run past {@link MAX_RECORD_DATA}, split into the record and the `Continue` records that
 * follow it. Only for records whose grammar admits `Continue` and whose payload holds no string that could straddle a
 * boundary — see the module comment.
 */
export function encodeContinuedRecord(id: number, payload: Uint8Array): Uint8Array {
  if (payload.length <= MAX_RECORD_DATA) {
    return encodeRecord(id, payload);
  }
  const parts: Uint8Array[] = [encodeRecord(id, payload.subarray(0, MAX_RECORD_DATA))];
  for (let at = MAX_RECORD_DATA; at < payload.length; at += MAX_RECORD_DATA) {
    parts.push(
      encodeRecord(
        BiffId.Continue,
        payload.subarray(at, Math.min(payload.length, at + MAX_RECORD_DATA))
      )
    );
  }
  return concatUint8Arrays(parts);
}

/**
 * A record holding one `XLUnicodeString` that may run past a record (`String` after a formula, [MS-XLS] 2.4.268),
 * split into the record and its `Continue` records. As in the `SST`, the header is never split and every
 * continuation starts with a fresh option byte; `fHighByte` is the same throughout, chosen for the whole text.
 */
export function encodeContinuedString(id: number, text: string): Uint8Array {
  const highByte = !isCompressible(text);
  const width = highByte ? 2 : 1;
  const records: Uint8Array[] = [];
  let current = new BinaryWriter().writeUint16(text.length).writeUint8(highByte ? 1 : 0);
  let recordId = id;
  let written = 0;
  for (;;) {
    let take = Math.min(
      Math.floor((MAX_RECORD_DATA - current.length) / width),
      text.length - written
    );
    // A surrogate pair stays in one record, so neither half is read on its own.
    const last = text.charCodeAt(written + take - 1);
    if (written + take < text.length && take > 1 && last >= 0xd800 && last <= 0xdbff) {
      take--;
    }
    current.writeBytes(stringCharacters(text.slice(written, written + take), highByte));
    written += take;
    records.push(encodeRecord(recordId, current.toUint8Array()));
    if (written >= text.length) {
      return concatUint8Arrays(records);
    }
    current = new BinaryWriter().writeUint8(highByte ? 1 : 0);
    recordId = BiffId.Continue;
  }
}

/**
 * A substream being assembled, with its byte positions known as it grows.
 *
 * Positions matter in BIFF8: `BoundSheet8.lbPlyPos` names where each sheet's `BOF` sits in the `Workbook` stream,
 * `Index` names each `DbCell`, `DbCell` names the first cell record of each row, and `ExtSST` the start of every
 * eighth string. All of those are absolute or relative stream offsets, so the builder exposes {@link position} and
 * lets an earlier field be patched once the later position is known.
 */
export class BiffStreamBuilder {
  private readonly chunks: Uint8Array[] = [];
  private size = 0;
  /** Patches to apply once the stream is assembled: absolute offset and the 32-bit value to write there. */
  private readonly patches: { readonly at: number; readonly value: number }[] = [];

  /** Bytes written so far — the offset the next record will start at, relative to this builder's start. */
  get position(): number {
    return this.size;
  }

  /** Append one record. Returns the offset of its first payload byte, for a later {@link patchUint32}. */
  append(id: number, payload?: Uint8Array): number {
    return this.appendBytes(encodeRecord(id, payload)) + 4;
  }

  /** Append a record that may continue — see {@link encodeContinuedRecord}. */
  appendContinued(id: number, payload: Uint8Array): number {
    return this.appendBytes(encodeContinuedRecord(id, payload)) + 4;
  }

  /** Append bytes already encoded as records. Returns the offset they start at. */
  appendBytes(bytes: Uint8Array): number {
    const at = this.size;
    this.chunks.push(bytes);
    this.size += bytes.length;
    return at;
  }

  /** Overwrite four bytes at `at` (an offset this builder returned) once the stream is assembled. */
  patchUint32(at: number, value: number): void {
    this.patches.push({ at, value: value >>> 0 });
  }

  toUint8Array(): Uint8Array {
    const bytes = concatUint8Arrays(this.chunks);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    for (const patch of this.patches) {
      view.setUint32(patch.at, patch.value, true);
    }
    return bytes;
  }
}

/** A shared string: its text and, when rich, the runs — each the character it starts at and its font index. */
export interface SstEntry {
  readonly text: string;
  readonly runs?: readonly { readonly at: number; readonly font: number }[];
}

/** Where a string landed: its offset from the start of the `SST` record, and its offset within its own record. */
export interface SstStringPosition {
  /** Offset of the string's first byte, counted from the first byte of the `SST` record header. */
  readonly streamOffset: number;
  /** Offset of the string's first byte within the record (`SST` or `Continue`) that holds it, header included. */
  readonly recordOffset: number;
}

/** The encoded `SST` and its `Continue` records, and where each string starts. */
export interface EncodedSst {
  readonly bytes: Uint8Array;
  readonly positions: readonly SstStringPosition[];
}

/**
 * Encode the shared-string table as `SST` plus `Continue` records, following MS-XLS 2.4.265's split rules.
 *
 * - A string's header (`cch`, option byte, `cRun`) is never split: it moves to a new `Continue` whole.
 * - Its characters may split; the continuation then starts with a fresh option byte (`fHighByte` only).
 * - A formatting run (four bytes) is never split.
 */
export function encodeSst(entries: readonly SstEntry[], occurrences: number): EncodedSst {
  const records: Uint8Array[] = [];
  const positions: SstStringPosition[] = [];
  let current = new BinaryWriter().writeUint32(occurrences).writeUint32(entries.length);
  let recordId: number = BiffId.SST;
  let recordStart = 0;

  const flush = (): void => {
    const bytes = encodeRecord(recordId, current.toUint8Array());
    records.push(bytes);
    recordStart += bytes.length;
    current = new BinaryWriter();
    recordId = BiffId.Continue;
  };
  const room = (): number => MAX_RECORD_DATA - current.length;

  for (const entry of entries) {
    const highByte = !isCompressible(entry.text);
    const runs = entry.runs ?? [];
    const headerSize = 3 + (runs.length > 0 ? 2 : 0);
    // The header plus at least one character, so a string never starts with nothing but its header in a record.
    if (room() < headerSize + (entry.text.length > 0 ? (highByte ? 2 : 1) : 0)) {
      flush();
    }
    positions.push({
      streamOffset: recordStart + 4 + current.length,
      recordOffset: 4 + current.length
    });
    current
      .writeUint16(entry.text.length)
      .writeUint8((highByte ? 0x01 : 0) | (runs.length > 0 ? 0x08 : 0));
    if (runs.length > 0) {
      current.writeUint16(runs.length);
    }
    const width = highByte ? 2 : 1;
    let written = 0;
    while (written < entry.text.length) {
      let fits = Math.floor(room() / width);
      if (fits === 0) {
        flush();
        current.writeUint8(highByte ? 1 : 0);
        fits = Math.floor(room() / width);
      }
      const take = Math.min(fits, entry.text.length - written);
      current.writeBytes(stringCharacters(entry.text.slice(written, written + take), highByte));
      written += take;
    }
    for (const run of runs) {
      if (room() < 4) {
        flush();
      }
      current.writeUint16(run.at).writeUint16(run.font);
    }
  }
  flush();
  return { bytes: concatUint8Arrays(records), positions };
}

/**
 * `ExtSST` — every `stringsPerBucket`-th string's absolute stream offset and in-record offset ([MS-XLS] 2.4.107).
 *
 * `sstStart` is the absolute position of the `SST` record in the `Workbook` stream.
 */
export function encodeExtSst(
  positions: readonly SstStringPosition[],
  sstStart: number
): Uint8Array {
  // Excel's own rule: at least eight strings per bucket, and no more than 128 buckets.
  const perBucket = Math.max(8, Math.ceil(positions.length / 128));
  const writer = new BinaryWriter().writeUint16(perBucket);
  for (let index = 0; index < positions.length; index += perBucket) {
    const position = positions[index]!;
    writer
      .writeUint32(sstStart + position.streamOffset)
      .writeUint16(position.recordOffset)
      .writeUint16(0);
  }
  return writer.toUint8Array();
}

/**
 * A `BOF` record payload ([MS-XLS] 2.4.21) of the given substream type, stamped as Microsoft Excel 2016 and later
 * write it (read from an `.xls` Excel for Mac 16 saved): `rupBuild` 0x4F5A, `rupYear` 0x07CD, `fWin` with bits 6–7,
 * `verXLHigh` 8, `verLowestBiff` 6 and `verLastXLSaved` 8.
 *
 * The stamp is half of how Excel decides whether to trust the cached formula values — see `RECALC_ENGINE_ID`.
 * An Excel 2003 stamp (`verXLHigh` 0, `verLastXLSaved` 0) makes Excel take the file for one calculated by
 * Excel 97–2003, and when such a file holds a function those versions do not have (`IFERROR`, `EOMONTH` …) it
 * stops on open to ask whether to recalculate ("Reference cells outside the row and column
 * limit of an earlier version of Excel …").
 */
export function bofPayload(type: number): Uint8Array {
  return new BinaryWriter()
    .writeUint16(BIFF8_VERSION)
    .writeUint16(type)
    .writeUint16(0x4f5a)
    .writeUint16(0x07cd)
    .writeUint32(0x000200c1)
    .writeUint32(0x00000806)
    .toUint8Array();
}

/**
 * The calculation engine a written `RecalcId` names ([MS-XLS] 2.4.215 `dwBuild`): 124519, Excel 2007's (its XLSX
 * `calcId`). Older than the engine of every Excel that reads the file, so Excel recalculates every formula on open
 * — silently, because the stamp says a 2007-or-later version saved it — which is the `.xls` form of the XLSX
 * writer's `fullCalcOnLoad="1"`: the cached values are this library's, not Excel's. BIFF8 has no direct "full
 * calculation on load" flag; `ForceFullCalculation` is a persistent setting that Excel would keep, not a one-off.
 *
 * Verified in Excel for Mac 16: with this stamp and id, a file whose cached results are wrong opens with no prompt
 * and shows recalculated values; with Excel's own engine id (0x000EEA35) it shows the stale cached values; with no
 * `RecalcId`, or with the Excel 2003 stamp, it recalculates through its earlier-version path, which is the one that
 * prompts (seen on a file with `IFERROR`; not re-triggered here, since a modal dialog blocks scripted Excel).
 */
export const RECALC_ENGINE_ID = 124_519;
