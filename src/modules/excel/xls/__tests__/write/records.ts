/** Test-side access to what the `.xls` writer produced: the `Workbook` stream, as records with their offsets. */
import { readCfb } from "@archive/cfb/cfb";

export interface WrittenRecord {
  readonly id: number;
  /** Offset of the record header in the `Workbook` stream. */
  readonly offset: number;
  readonly data: Uint8Array;
}

/** The `Workbook` stream of a compound file. */
export function workbookStream(bytes: Uint8Array): Uint8Array {
  const stream = readCfb(bytes).find(entry => entry.name === "Workbook");
  if (stream === undefined) {
    throw new Error("no Workbook stream");
  }
  return stream.data;
}

/** Every record of the `Workbook` stream, up to the padding after the last `EOF`. */
export function workbookRecords(bytes: Uint8Array): WrittenRecord[] {
  const stream = workbookStream(bytes);
  const records: WrittenRecord[] = [];
  let at = 0;
  while (at + 4 <= stream.length) {
    const id = stream[at]! | (stream[at + 1]! << 8);
    const length = stream[at + 2]! | (stream[at + 3]! << 8);
    if (id === 0) {
      break;
    }
    records.push({ id, offset: at, data: stream.subarray(at + 4, at + 4 + length) });
    at += 4 + length;
  }
  return records;
}

/** The records of one substream: the `n`th `BOF` (0 = globals) up to and including its `EOF`. */
export function substream(records: readonly WrittenRecord[], n: number): WrittenRecord[] {
  let seen = -1;
  const out: WrittenRecord[] = [];
  for (const record of records) {
    if (record.id === 0x0809) {
      seen++;
    }
    if (seen === n) {
      out.push(record);
      if (record.id === 0x000a) {
        break;
      }
    }
  }
  return out;
}

export function u16(data: Uint8Array, at: number): number {
  return data[at]! | (data[at + 1]! << 8);
}

export function u32(data: Uint8Array, at: number): number {
  return (data[at]! | (data[at + 1]! << 8) | (data[at + 2]! << 16) | (data[at + 3]! << 24)) >>> 0;
}

export function hex(data: Uint8Array): string {
  return [...data].map(byte => byte.toString(16).padStart(2, "0")).join(" ");
}
