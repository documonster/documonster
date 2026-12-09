/**
 * Base utility functions shared between Node.js and Browser
 * All functions use standard Web APIs that work in both environments
 * (Node.js 16+ supports atob/btoa/TextEncoder/TextDecoder globally)
 */

import { decodeBase64OrThrow, encodeBase64 } from "@utils/base64";
import {
  isDateSerialInRange,
  partsToSerial,
  partsToUtcDate,
  serialToParts,
  utcDateToParts
} from "@utils/excel-serial";

export { stringToUtf16Le } from "@utils/binary";

// =============================================================================
// Base64 utilities (with native Buffer optimization for Node.js)
// =============================================================================

/**
 * The bytes `base64` encodes, read the same way on every platform (see `@utils/base64`); either
 * alphabet is accepted, as Node's decoder accepts it, since the text usually comes from a file.
 *
 * @throws {InvalidBase64Error} When `base64` is not base64.
 */
export function base64ToUint8Array(base64: string): Uint8Array<ArrayBuffer> {
  return decodeBase64OrThrow(base64, "either");
}

// =============================================================================
// Basic utilities
// =============================================================================

export function delay(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// =============================================================================
// Date utilities
// =============================================================================

/**
 * A `Date` as an Excel date serial.
 *
 * **The `Date` is read as a calendar value, not as an instant** — its *UTC* fields are taken to
 * be the spreadsheet's wall-clock date and time. That is the convention the whole library
 * follows (see `@utils/excel-serial`), and it is why `new Date(Date.UTC(2024, 0, 15))` is the
 * form to pass. A locally-constructed `new Date(2024, 0, 15)` names a different instant in
 * every timezone, so it converts to a different serial in every timezone; in UTC+8 it yields
 * 45305.667, which Excel displays as 2024-01-14 16:00.
 *
 * `Date` cannot express which of its two readings is meant, which is the whole problem. Prefer
 * {@link partsToSerial} internally, and `Cell.setValue` with a Temporal `Plain*` or an
 * `ExcelDateTimeParts` externally, where the value says what it is.
 */
export function dateToExcel(d: Date, date1904?: boolean): number {
  return partsToSerial(utcDateToParts(d), date1904);
}

/**
 * An Excel date serial as a `Date` carrying the calendar value in its **UTC** fields.
 *
 * The counterpart of {@link dateToExcel}, and the reason every consumer of a date cell in this
 * codebase reads it with `getUTC*`. A caller who wants the value without the ambiguity should
 * use `Cell.getDateParts` or `Cell.getTemporal`.
 */
export function excelToDate(v: number, date1904?: boolean): Date {
  return partsToUtcDate(serialToParts(v, date1904));
}

/**
 * A date-formatted number as a reader returns it: a `Date` when Excel can show the serial as a
 * date ({@link isDateSerialInRange}), and the number itself otherwise — Excel shows such a cell
 * as `#####` and keeps its value, so a reader must not turn it into an invalid `Date` or fail.
 */
export function excelToDateIfInRange(v: number, date1904?: boolean): number | Date {
  return isDateSerialInRange(v, date1904) ? excelToDate(v, date1904) : v;
}

/**
 * Parse an OOXML date string into a `Date` carrying the calendar value in its UTC fields, as
 * {@link excelToDate} does — the same value whatever zone the reader runs in.
 *
 * An OOXML datetime (`2024-01-15T00:00:00`, or with a space for the `T`) carries no timezone, and
 * is read as UTC, as is an ISO date (`2024-01-15`, `2024-01`, `2024`). Text naming its zone
 * (`…Z`, `…+02:00`, `… GMT+0200`) names an instant, which is kept. ISO text is read here and its
 * fields checked — a day past the month's end or a 60th second is invalid — because engines
 * disagree on it: V8 accepted `2024-02-09Z` and rolled `2024-02-30` into March, Safari read the
 * one as invalid and a 60th second as the next minute.
 *
 * Any other text the engine reads (`1/15/2020`, `Jan 15 2020 10:30 PM`) is its calendar value:
 * the engine reads its date, and its time of day is read here. Read by the engine, a time is
 * local, and one inside a daylight-saving gap is moved past it — `00:30` on a day that skips its
 * midnight reads as `01:30` — which nothing can undo afterwards, as both name one instant. Text
 * holding a time this cannot read (`1:2`), or two, is invalid rather than read as midnight, and
 * so is a bare number, which engines read as different years.
 */
export function parseOoxmlDate(raw: string): Date {
  const text = raw.trim();
  if (ISO_LIKE.test(text)) {
    return isoDate(text);
  }
  if (ZONE.test(text)) {
    // Text naming its zone names an instant, which is what the engine reads.
    return new Date(text);
  }
  const time = TIME_OF_DAY.exec(text);
  // The text without its time — `1/15/2020, 10:30 AM` leaves `1/15/2020` — is what the engine reads the date from.
  const rest =
    time === null
      ? text
      : withoutTrailingConnective(
          text.slice(0, time.index + time[1]!.length) +
            " " +
            text.slice(time.index + time[0].length)
        ).trim();
  // A time left over is one this cannot read, or a second one: the engine would read it, or drop it, its own way.
  if (/\d:\d/.test(rest) || /^\d*$/.test(rest)) {
    return new Date(NaN);
  }
  const date = calendarDate(rest);
  if (date === undefined) {
    return new Date(NaN);
  }
  if (time === null) {
    return utcDate(date.year, date.month, date.day, 0, 0, 0, 0);
  }
  let hours = Number(time[2]);
  const meridiem = time[6]?.toUpperCase();
  if (meridiem !== undefined) {
    if (hours < 1 || hours > 12) {
      return new Date(NaN);
    }
    hours = (hours % 12) + (meridiem === "PM" ? 12 : 0);
  }
  const minutes = Number(time[3]);
  const seconds = time[4] === undefined ? 0 : Number(time[4]);
  if (hours > 23 || minutes > 59 || seconds > 59) {
    return new Date(NaN);
  }
  return utcDate(date.year, date.month, date.day, hours, minutes, seconds, milliseconds(time[5]));
}

/**
 * ISO 8601 text, read strictly: a year (`2024`, or six digits with a sign), its month and day, then a time — after
 * `T`, `t` or a space — to the second with any fraction, and a zone, `Z` or an offset. A zone needs a time, but for
 * `Z` after a date, which is UTC as the date is.
 */
const ISO =
  /^([+-]\d{6}|\d{4})(?:-(\d{2})(?:-(\d{2})(?:(?:[Tt ](\d{2}):(\d{2})(?::(\d{2})(?:[.,](\d+))?)?)?([Zz]|[+-]\d{2}(?::?\d{2})?)?)?)?)?$/;

/** Text that is ISO 8601 or meant to be: a year, then a month. Read by {@link isoDate}, never by the engine. */
const ISO_LIKE = /^[+-]?\d{4,6}(?:-\d{2}|$)/;

/** {@link ISO} text as the instant it names, a time without a zone in UTC; invalid where a field is out of range. */
function isoDate(text: string): Date {
  const m = ISO.exec(text);
  if (
    m === null ||
    m[1] === "-000000" ||
    (m[8] !== undefined && m[4] === undefined && !/^z$/i.test(m[8]))
  ) {
    return new Date(NaN);
  }
  const year = Number(m[1]);
  const month = m[2] === undefined ? 1 : Number(m[2]);
  const day = m[3] === undefined ? 1 : Number(m[3]);
  const hours = m[4] === undefined ? 0 : Number(m[4]);
  const minutes = m[5] === undefined ? 0 : Number(m[5]);
  const seconds = m[6] === undefined ? 0 : Number(m[6]);
  const ms = milliseconds(m[7]);
  // The end of the day is 24:00 exactly: a fraction past it, however small, is checked whole, not as milliseconds.
  const endOfDay =
    hours === 24 && minutes === 0 && seconds === 0 && (m[7] === undefined || /^0+$/.test(m[7]));
  if (
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > daysInMonth(year, month - 1) ||
    (hours > 23 && !endOfDay) ||
    minutes > 59 ||
    seconds > 59
  ) {
    return new Date(NaN);
  }
  const utc = utcDate(year, month - 1, day, hours, minutes, seconds, ms);
  const zone =
    m[8] === undefined || /^z$/i.test(m[8]) ? undefined : /^([+-])(\d{2}):?(\d{2})?$/.exec(m[8]);
  if (zone == null) {
    return utc;
  }
  const offsetHours = Number(zone[2]);
  const offsetMinutes = zone[3] === undefined ? 0 : Number(zone[3]);
  if (offsetHours > 23 || offsetMinutes > 59) {
    return new Date(NaN);
  }
  const offset = (zone[1] === "-" ? -1 : 1) * (offsetHours * 60 + offsetMinutes) * 60_000;
  return new Date(utc.getTime() - offset);
}

/** The milliseconds of a fraction of a second's digits (`5` is 500), truncated as engines truncate them. */
function milliseconds(fraction: string | undefined): number {
  return fraction === undefined ? 0 : Number(fraction.slice(0, 3).padEnd(3, "0"));
}

function daysInMonth(year: number, month: number): number {
  return utcDate(year, month + 1, 0, 0, 0, 0, 0).getUTCDate();
}

/**
 * `Date.UTC` for any year — it reads a year from 0 to 99 as 1900 to 1999. The year, month and day are set in one call,
 * so no date passes through another year on the way: built in 2000 and moved, 29 February became 1 March of a year
 * that has none, and every February of such a year read as one day long.
 */
function utcDate(
  year: number,
  month: number,
  day: number,
  hours: number,
  minutes: number,
  seconds: number,
  ms: number
): Date {
  const date = new Date(0);
  date.setUTCFullYear(year, month, day);
  date.setUTCHours(hours, minutes, seconds, ms);
  return date;
}

/**
 * The calendar date the engine reads `text` as, which names no time of day: its local date — a date that skips its
 * midnight reads as 01:00, on the same date. `undefined` for text it cannot read.
 */
function calendarDate(text: string): { year: number; month: number; day: number } | undefined {
  const read = new Date(text);
  if (Number.isNaN(read.getTime())) {
    return undefined;
  }
  return { year: read.getFullYear(), month: read.getMonth(), day: read.getDate() };
}

/**
 * A time of day in date text: `10:30`, `10:30:15`, `10:30:15.250`, with or without `AM` / `PM` — not inside a longer
 * run of digits, colons and points. What precedes it is the first group, as Safari 15.4 has no lookbehind.
 */
const TIME_OF_DAY =
  /(^|[^\d:.])(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?![\d:])(?:\s*([AaPp][Mm])(?![A-Za-z]))?/;

/**
 * `text` without what joined a time to its date — commas, white space and ` at ` — left at its end once the time is
 * taken out. A loop rather than `/(?:[\s,]+|\s+at)+$/i`: its two overlapping alternatives under `+` backtracked
 * exponentially, 445 ms on 24 spaces before a letter, and the text is a cell's.
 */
function withoutTrailingConnective(text: string): string {
  let end = text.length;
  for (;;) {
    while (end > 0 && /[\s,]/.test(text[end - 1]!)) {
      end--;
    }
    if (end >= 3 && /\sat/i.test(text.slice(end - 3, end))) {
      end -= 2;
      continue;
    }
    return text.slice(0, end);
  }
}

/**
 * A zone in date text: `Z`, `GMT`, `UTC`, an offset (`+0200`, `-05:00`), or a named zone after the time (`EST`). Not
 * a name in parentheses: an engine reads `(CEST)` as a comment, so text naming its zone only so was read in the
 * reader's zone — and `Date#toString()`'s `(…)` follows a `GMT` offset, which is matched.
 */
const ZONE = /\b(?:Z|GMT|UTC|UT)\b|[+-]\d{2}:?\d{2}(?!\d)|\d(?:\s*[AP]M)?\s+[A-Z]{3,4}\s*$/;

// =============================================================================
// OOXML escape utilities (ST_Xstring, ISO/IEC 29500 clause 22.4.2.4)
// =============================================================================

/**
 * Pattern matching OOXML `_xHHHH_` escape sequences (case-insensitive hex).
 *
 * Per the OOXML spec, `_xHHHH_` encodes a UTF-16 code unit where HHHH is
 * a 4-digit hexadecimal number. The spec uses uppercase, but real-world files
 * from third-party tools (Google Sheets, LibreOffice, etc.) may use lowercase.
 */
const ooxmlEscapeRegex = /_x([0-9A-Fa-f]{4})_/g;

/**
 * Decode OOXML `_xHHHH_` escape sequences in a string.
 *
 * Used when reading text content from `<t>` elements in shared strings,
 * rich text runs, and inline strings. The replacement works left-to-right,
 * so `_x005F_x000D_` correctly decodes to the literal string `_x000D_`
 * (the `_x005F_` decodes to `_`, consuming the match).
 *
 * Every escape is decoded, including those for characters XML 1.0 cannot hold (`_x001A_`, `_x0000_`, a surrogate
 * half): those are what the escape exists for, since they cannot appear in the markup as they are. Excel writes a
 * cell's U+001A as `_x001A_`, and its XLSB form holds the character itself, so leaving the escape undecoded read the
 * cell as different text depending on the format. {@link encodeOoxmlEscape} writes such a character back the same way.
 */
export function decodeOoxmlEscape(text: string): string {
  return text.replace(ooxmlEscapeRegex, (_match, hex: string) =>
    String.fromCharCode(parseInt(hex, 16))
  );
}

/** A code unit as an OOXML escape: `_x001A_`. */
function ooxmlEscapeOf(ch: string): string {
  return `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`;
}

/**
 * What {@link encodeOoxmlEscape} rewrites, in order of the alternatives:
 *
 * 1. An `_` that would start an escape when read back — followed by `xHHHH` and then either `_` or a character this
 *    pattern escapes (whose escape begins with `_`). Written as `_x005F_`. Escaping one that would not have been read
 *    as an escape is harmless: `_x005F_` decodes to `_` wherever it stands.
 * 2. A surrogate pair, which XML holds as it is; matched only so that alternative 3 does not see its halves.
 * 3. A code unit XML 1.0 cannot hold (§2.2: C0 controls other than tab, LF and CR, a lone surrogate half, U+FFFE,
 *    U+FFFF) and DEL, which `xmlEncode` drops. Written as its escape, as Excel writes it, rather than dropped.
 */
const ooxmlTextEscapeRegex =
  // oxlint-disable-next-line no-control-regex -- the control characters are what is escaped.
  /_(?=x[0-9A-Fa-f]{4}[_\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uD800-\uDFFF\uFFFE\uFFFF])|[\uD800-\uDBFF][\uDC00-\uDFFF]|[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uD800-\uDFFF\uFFFE\uFFFF]/g;

/**
 * {@link ooxmlTextEscapeRegex} for an attribute value, which also escapes tab, LF and CR: attribute-value
 * normalisation (XML 1.0 §3.3.3) reads each of them back as a space.
 */
const ooxmlAttrEscapeRegex =
  // oxlint-disable-next-line no-control-regex -- the control characters are what is escaped.
  /_(?=x[0-9A-Fa-f]{4}[_\x00-\x1F\x7F\uD800-\uDFFF\uFFFE\uFFFF])|[\uD800-\uDBFF][\uDC00-\uDFFF]|[\x00-\x1F\x7F\uD800-\uDFFF\uFFFE\uFFFF]/g;

function ooxmlEscapeMatch(match: string): string {
  if (match.length === 2) {
    return match;
  }
  return match === "_" ? "_x005F_" : ooxmlEscapeOf(match);
}

/**
 * Encode a string for OOXML element **text** (ST_Xstring).
 *
 * A character XML 1.0 cannot hold is written as its `_xHHHH_` escape — as Excel writes it — instead of being dropped
 * by the XML encoder. If a string naturally contains the pattern `_xHHHH_` (e.g., the user typed `_x000D_`), the
 * leading underscore is escaped as `_x005F_` so readers do not misinterpret it as an escape sequence.
 *
 * Roundtrip guarantee: `decodeOoxmlEscape(encodeOoxmlEscape(s)) === s`
 */
export function encodeOoxmlEscape(text: string): string {
  return text.replace(ooxmlTextEscapeRegex, ooxmlEscapeMatch);
}

/**
 * Encode a string for safe use in an OOXML **XML attribute** value.
 *
 * Does everything {@link encodeOoxmlEscape} does, and also encodes the characters that XML attribute-value
 * normalisation would mangle (`\t`, `\n`, `\r`) as `_x0009_`, `_x000A_`, `_x000D_`.
 *
 * This is the write-side counterpart of {@link decodeOoxmlEscape}.
 * Use `encodeOoxmlEscape` for element **text** content and this function
 * for **attribute** values.
 *
 * Roundtrip guarantee: `decodeOoxmlEscape(encodeOoxmlAttr(s)) === s`
 */
export function encodeOoxmlAttr(text: string): string {
  return text.replace(ooxmlAttrEscapeRegex, ooxmlEscapeMatch);
}

// =============================================================================
// Parsing utilities
// =============================================================================

export function validInt(value: string | number): number {
  const i = typeof value === "number" ? value : parseInt(value, 10);
  return Number.isNaN(i) ? 0 : i;
}

// Number-format reading lives in one place; these names are kept here because every reader imports
// them from `@utils/utils`.
export { isDateFmt, splitFormatSections } from "./number-format";

export function parseBoolean(value: unknown): boolean {
  return value === true || value === "true" || value === 1 || value === "1";
}

// =============================================================================
// Collection utilities
// =============================================================================

export function* range(start: number, stop: number, step: number = 1): Generator<number> {
  const compareOrder = step > 0 ? (a: number, b: number) => a < b : (a: number, b: number) => a > b;
  for (let value = start; compareOrder(value, stop); value += step) {
    yield value;
  }
}

export function toSortedArray<T>(values: Iterable<T>): T[] {
  const result = Array.from(values);
  if (result.length <= 1) {
    return result;
  }
  // All numbers → numeric sort
  if (result.every(item => Number.isFinite(item))) {
    return result.sort((a, b) => (a as number) - (b as number));
  }
  // All Dates → chronological sort
  if (result.every(item => item instanceof Date)) {
    return result.sort((a, b) => (a as Date).getTime() - (b as Date).getTime());
  }
  // Mixed types → type-aware sort: numbers first (numerically), then dates (chronologically), then strings (lexicographic)
  return result.sort((a, b) => {
    const ta = sortTypeRank(a);
    const tb = sortTypeRank(b);
    if (ta !== tb) {
      return ta - tb;
    }
    // Same type group
    if (ta === 0) {
      return (a as number) - (b as number);
    }
    if (ta === 1) {
      return (a as Date).getTime() - (b as Date).getTime();
    }
    return String(a).localeCompare(String(b));
  });
}

/** Rank for mixed-type sort: numbers=0, dates=1, everything else=2 */
function sortTypeRank(v: unknown): number {
  if (Number.isFinite(v)) {
    return 0;
  }
  if (v instanceof Date) {
    return 1;
  }
  return 2;
}

// =============================================================================
// Buffer utilities (cross-platform)
// =============================================================================

const textDecoder = new TextDecoder("utf-8");

/**
 * Convert a Buffer, ArrayBuffer, or Uint8Array to a UTF-8 string
 * Works in both Node.js and browser environments
 */
export function bufferToString(chunk: ArrayBuffer | Uint8Array | string): string {
  if (typeof chunk === "string") {
    return chunk;
  }
  return textDecoder.decode(chunk);
}

/** `bytes` as standard, padded base64. */
export function uint8ArrayToBase64(bytes: Uint8Array): string {
  return encodeBase64(bytes);
}
