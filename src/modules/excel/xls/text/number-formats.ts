/**
 * What the two text formats share about number formats and reading a value from its text.
 *
 * Both name formats the way Excel 97–2003's "Format" function did — `"Short Date"`, `"Fixed"`, `"Percent"` — as
 * SpreadsheetML's `NumberFormat/@ss:Format` and HTML's `mso-number-format` do, and both otherwise carry an ordinary
 * format code. {@link resolveNamedFormat} turns a name into the code Excel gives it in the en-US locale, which is the
 * locale those names are defined against.
 */

import { expandTwoDigitYear } from "@excel/utils/cell-format-parse";
import { builtinNumberFormat } from "@excel/xlsx/defaultnumformats";
import { isDateFmt, numberFormatFacets, parseNumberFormat } from "@utils/number-format";

const NAMED_FORMATS: ReadonlyMap<string, string> = new Map([
  ["general", "General"],
  ["general number", "General"],
  // The two that are built-in formats (22 and 14) take the code this library gives those, as an XLSX read does.
  ["general date", builtinNumberFormat(22)!],
  ["long date", "dddd, mmmm d, yyyy"],
  ["medium date", "d-mmm-yy"],
  ["short date", builtinNumberFormat(14)!],
  ["long time", "h:mm:ss AM/PM"],
  ["medium time", "h:mm AM/PM"],
  ["short time", "h:mm"],
  ["currency", '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'],
  ["euro currency", "[$€-2] #,##0.00"],
  ["fixed", "0.00"],
  ["standard", "#,##0.00"],
  ["percent", "0.00%"],
  ["scientific", "0.00E+00"],
  ["yes/no", '"Yes";"Yes";"No"'],
  ["true/false", '"True";"True";"False"'],
  ["on/off", '"On";"On";"Off"']
]);

/** The format code for a format named or written in a text workbook; `undefined` for General. */
export function resolveNamedFormat(format: string): string | undefined {
  const named = NAMED_FORMATS.get(format.trim().toLowerCase());
  const code = named ?? format;
  return code === "" || code === "General" ? undefined : code;
}

/** Whether a format code is a text format (`@`, or a first section that shows the cell's text). */
export function isTextFormat(code: string | undefined): boolean {
  return code !== undefined && numberFormatFacets(code).text;
}

/** Whether a format code shows a date or a time. */
export function isDateTimeFormat(code: string | undefined): boolean {
  return code !== undefined && isDateFmt(code);
}

/** Whether a format code shows a calendar date (a year, a month or a day), not only a time of day. */
export function hasDatePart(code: string): boolean {
  return numberFormatFacets(code).date;
}

/**
 * A date or time written as text, read in the field order its date format shows (`d/m/yyyy` reads `03/04/2024` as
 * 3 April). ISO `yyyy-mm-dd` with an optional `Thh:mm[:ss]` is read whatever the format. A two-digit year is
 * 1930–2029, as Excel reads one. A time with no date is returned as the fraction of a day.
 */
export function parseFormattedDate(text: string, code: string): Date | number | undefined {
  const trimmed = text.trim();
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](.+))?$/.exec(trimmed);
  if (iso) {
    const time = iso[4] === undefined ? 0 : parseTime(iso[4].replace(/Z$/, ""));
    return time === undefined ? undefined : civil(+iso[1]!, +iso[2]!, +iso[3]!, time);
  }
  const parts = /^(\d{1,4})[/.-](\d{1,2})[/.-](\d{1,4})(?:\s+(.+))?$/.exec(trimmed);
  if (parts) {
    const time = parts[4] === undefined ? 0 : parseTime(parts[4]);
    if (time === undefined) {
      return undefined;
    }
    const [a, b, c] = [+parts[1]!, +parts[2]!, parts[3]!];
    const order = dateOrder(code);
    let year: number;
    let month: number;
    let day: number;
    if (parts[1]!.length === 4 || order === "ymd") {
      [year, month, day] = [a, b, +c];
    } else if (order === "dmy") {
      [day, month, year] = [a, b, expandYear(c)];
    } else {
      [month, day, year] = [a, b, expandYear(c)];
    }
    return civil(year, month, day, time);
  }
  const time = parseTime(trimmed);
  return time === undefined ? undefined : time;
}

function expandYear(text: string): number {
  return text.length > 2 ? +text : expandTwoDigitYear(+text);
}

/** `hh:mm[:ss[.fff]] [AM|PM]` as a fraction of a day. */
function parseTime(text: string): number | undefined {
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?\s*([AaPp][Mm])?$/.exec(text.trim());
  if (!match) {
    return undefined;
  }
  let hour = +match[1]!;
  const minute = +match[2]!;
  const second = match[3] === undefined ? 0 : +match[3];
  const fraction = match[4] === undefined ? 0 : Number(`0.${match[4]}`);
  if (match[5] !== undefined) {
    if (hour < 1 || hour > 12) {
      return undefined;
    }
    const pm = match[5].toLowerCase() === "pm";
    hour = (hour % 12) + (pm ? 12 : 0);
  }
  if (hour > 23 || minute > 59 || second > 59) {
    return undefined;
  }
  return (hour * 3600 + minute * 60 + second + fraction) / 86400;
}

function civil(year: number, month: number, day: number, time: number): Date | undefined {
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1900 || year > 9999) {
    return undefined;
  }
  const date = new Date(Date.UTC(year, month - 1, day) + Math.round(time * 86400000));
  // `Date.UTC` rolls 31 April over into May; a date that does not exist is not a date.
  return date.getUTCDate() === day ? date : undefined;
}

/**
 * The order of the day, month and year fields in a date format code. The format's own tokens decide, so an `m` that is
 * a minute (`h:mm dd/mm/yyyy`) is not mistaken for the month.
 */
function dateOrder(code: string): "dmy" | "mdy" | "ymd" {
  const first = parseNumberFormat(code).sections[0]?.tokens ?? [];
  for (const token of first) {
    if (token.kind !== "date") {
      continue;
    }
    if (token.part === "year" || token.part === "buddhistYear" || token.part === "eraYear") {
      return "ymd";
    }
    if (token.part === "day") {
      // `ddd`/`dddd` is a weekday name, not the day field of `03/04/2024`.
      if (token.width <= 2) {
        return "dmy";
      }
      continue;
    }
    if (token.part === "month") {
      return "mdy";
    }
  }
  return "mdy";
}
