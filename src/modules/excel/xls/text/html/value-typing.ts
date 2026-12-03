/**
 * Reading a value out of an HTML cell's text when the page does not say what it is — the rules Excel applies to a cell
 * it opens from a web page, narrowed to where they cannot be wrong.
 *
 * Excel reads such a cell as if it had been typed, in the conventions of the machine it runs on: Excel 16 for Mac set
 * to a day-first locale opens `03/11/2026` as 3 November, the same file elsewhere opens it as 11 March, and neither
 * `<html lang>` nor `<x:DecimalSeparator>` changes that (both verified). A library has no such machine setting, so the
 * convention has to come from the file:
 *
 * - **Numbers** read with `.` as the decimal separator and `,` grouping thousands — Excel en-US — unless the file says
 *   otherwise: `<x:DecimalSeparator>` / `<x:ThousandsSeparator>` in the page's Excel island, then the page's `lang`
 *   (`de`, `fr`, … use a decimal comma), then the column — a column whose values only read with a decimal comma
 *   (`12,5`, `1.234,56`) and never only with a decimal point reads with one. Grouping must be well formed (`1,234,567`,
 *   not `1,23`), so a value that is valid in neither reading stays text.
 * - **Dates** written day and month first (`03/11/2026`) take their order from the page's `lang`, then from the
 *   column — a value whose first part is over 12 makes the column day-first, whose second part is, month-first. A
 *   column that is still undecided, or that holds both, keeps those dates as text and the read reports it, rather than
 *   pick an order that may be the wrong one for every row. ISO dates (`2026-11-05`, with a time) and dates with an
 *   English month name (`5-Nov-2026`) need no order.
 * - **Digits that would not survive** stay text, where Excel converts them: more than fifteen significant digits
 *   (Excel keeps fifteen and zeroes the rest — `1234567890123456789` becomes `1234567890123450000`), and an integer
 *   part with a leading zero (Excel opens `007` as 7). Both are how account, card and reference numbers arrive in
 *   bank exports, and a conversion cannot be undone.
 */

import { expandTwoDigitYear } from "@excel/utils/cell-format-parse";
import type { TextFormat } from "@excel/xls/text/number-formats";
import { SHORT_DATE_NUM_FMT_ID, SHORT_DATE_TIME_NUM_FMT_ID } from "@excel/xlsx/defaultnumformats";

/** How a page writes the decimal separator and the separators that group thousands. */
export interface DecimalConvention {
  readonly decimal: "." | ",";
  readonly groups: readonly string[];
}

/** `1,234.5` — Excel en-US, and the reading without evidence. */
export const DECIMAL_POINT: DecimalConvention = { decimal: ".", groups: [","] };
/** `1.234,5` / `1 234,5`. */
export const DECIMAL_COMMA: DecimalConvention = { decimal: ",", groups: [".", " "] };

/** The order of a date's day and month when the year comes last. */
export type DayMonthOrder = "dmy" | "mdy";

/** What the page itself says about its conventions. */
export interface PageConventions {
  readonly numbers?: DecimalConvention;
  readonly dateOrder?: DayMonthOrder;
}

/** Languages (and the regions of them that differ) that write a decimal comma. */
const DECIMAL_COMMA_LANGUAGES = new Set([
  "bg",
  "ca",
  "cs",
  "da",
  "de",
  "el",
  "es",
  "et",
  "eu",
  "fi",
  "fr",
  "gl",
  "hr",
  "hu",
  "id",
  "is",
  "it",
  "lt",
  "lv",
  "nb",
  "nl",
  "nn",
  "no",
  "pl",
  "pt",
  "ro",
  "ru",
  "sk",
  "sl",
  "sr",
  "sv",
  "tr",
  "uk",
  "vi"
]);
const DECIMAL_POINT_REGIONS = new Set([
  "de-ch",
  "de-li",
  "it-ch",
  "es-mx",
  "es-us",
  "es-pr",
  "es-do",
  "es-gt",
  "es-hn",
  "es-ni",
  "es-pa",
  "es-sv"
]);
const DECIMAL_POINT_LANGUAGES = new Set(["en", "ga", "he", "hi", "ja", "ko", "ms", "th", "zh"]);

/** Day-first languages; English only in the regions that write day first. */
const DAY_FIRST_LANGUAGES = new Set([
  "bg",
  "ca",
  "cs",
  "da",
  "de",
  "el",
  "es",
  "et",
  "eu",
  "fi",
  "fr",
  "ga",
  "gl",
  "he",
  "hr",
  "id",
  "is",
  "it",
  "lt",
  "lv",
  "ms",
  "nb",
  "nl",
  "nn",
  "no",
  "pl",
  "pt",
  "ro",
  "ru",
  "sk",
  "sl",
  "sr",
  "th",
  "tr",
  "uk",
  "vi"
]);
const DAY_FIRST_REGIONS = new Set(["en-gb", "en-au", "en-nz", "en-ie", "en-in", "en-za", "en-sg"]);
const MONTH_FIRST_REGIONS = new Set(["en-us", "es-us", "en-ph"]);

/**
 * The conventions a page declares: its Excel island's separators, then its language. A language this does not know
 * the conventions of, and a bare `en` (which does not say whether day or month comes first), decide nothing.
 */
export function pageConventions(
  lang: string | undefined,
  decimalSeparator: string | undefined,
  thousandsSeparator: string | undefined
): PageConventions {
  const tag = lang?.trim().toLowerCase().replace(/_/g, "-") ?? "";
  const language = tag.split("-")[0]!;
  const region = tag.split("-").slice(0, 2).join("-");
  let numbers: DecimalConvention | undefined;
  if (decimalSeparator === "," || decimalSeparator === ".") {
    const group = thousandsSeparator?.replace(/[\u00a0\u202f]/g, " ");
    numbers = {
      decimal: decimalSeparator,
      groups:
        group !== undefined && group.length === 1 && group !== decimalSeparator
          ? [group]
          : decimalSeparator === ","
            ? DECIMAL_COMMA.groups
            : DECIMAL_POINT.groups
    };
  } else if (DECIMAL_POINT_REGIONS.has(region) || DECIMAL_POINT_LANGUAGES.has(language)) {
    numbers = DECIMAL_POINT;
  } else if (DECIMAL_COMMA_LANGUAGES.has(language)) {
    numbers = DECIMAL_COMMA;
  }
  const dateOrder: DayMonthOrder | undefined = MONTH_FIRST_REGIONS.has(region)
    ? "mdy"
    : DAY_FIRST_REGIONS.has(region) || DAY_FIRST_LANGUAGES.has(language)
      ? "dmy"
      : undefined;
  return {
    ...(numbers === undefined ? {} : { numbers }),
    ...(dateOrder === undefined ? {} : { dateOrder })
  };
}

/** A value read from text, with the number format Excel gives a cell it reads that way. */
export interface TypedText {
  readonly value: number | Date;
  /** A code, or the short date's built-in id — see `TextFormat`. */
  readonly numFmt?: TextFormat;
}

const CURRENCY_SYMBOLS = "$€£¥₹₩₽₺₪₫";
const CURRENCY_CODES = new Set([
  "AUD",
  "BRL",
  "CAD",
  "CHF",
  "CNY",
  "CZK",
  "DKK",
  "EUR",
  "GBP",
  "HKD",
  "HUF",
  "INR",
  "JPY",
  "KRW",
  "MXN",
  "NOK",
  "NZD",
  "PLN",
  "RMB",
  "RUB",
  "SEK",
  "SGD",
  "TRY",
  "USD",
  "ZAR"
]);
const CURRENCY = `([${CURRENCY_SYMBOLS}]|[A-Z]{3})`;
/**
 * Sign, currency, sign, the number, exponent, percent, currency, trailing minus. Which of them may combine is decided
 * after the match.
 */
const NUMBER_TEXT = new RegExp(
  `^([-+])?(?:${CURRENCY}( ?))?([-+])?(\\d[\\d., ]*\\d|\\d|[.,]\\d+|\\d+[.,]?)([eE][-+]?\\d+)?( ?%)?(?:( ?)${CURRENCY})?(-)?$`
);

/** The most significant digits a number may have and still be the number its text shows. */
const MAX_SIGNIFICANT_DIGITS = 15;

/**
 * A number written as a person or a report writes one, read in `convention`; `undefined` when the text is not one.
 *
 * Accepted: a sign (`-`, U+2212, `+`), accounting parentheses `(12.00)` or a trailing minus `12-` — one of them; a
 * currency symbol (`$ € £ ¥ ₹ ₩ ₽ ₺ ₪ ₫`) or ISO code (`USD`, `EUR`, …) before or after; well-formed grouping; a trailing
 * `%`; an exponent on an otherwise plain number. Refused: an integer part with a leading zero (`007`, `00.5`), and
 * more than fifteen significant digits. `-0` is 0.
 *
 * The format is the one Excel gives the same text: `#,##0` / `#,##0.00` for grouping, `0%` / `0.00%`, `0.00E+00`,
 * and Excel's currency formats for `$` and `€`. A negative in parentheses or with a trailing minus is General, as
 * Excel leaves it.
 */
export function parseNumberText(
  text: string,
  convention: DecimalConvention
): TypedText | undefined {
  let s = text
    .trim()
    .replace(/[\u00a0\u202f]/g, " ")
    .replace(/\u2212/g, "-");
  let parenthesised = false;
  // `(12.00)`, and `$(5)` with the symbol outside, which Excel reads as -5 too.
  const inner = new RegExp(`^([${CURRENCY_SYMBOLS}]?)\\(\\s*(.*?)\\s*\\)$`).exec(s);
  if (inner) {
    parenthesised = true;
    s = `${inner[1]}${inner[2]}`;
  }
  const match = NUMBER_TEXT.exec(s);
  if (!match) {
    return undefined;
  }
  const [
    ,
    sign1,
    prefix,
    prefixSpace,
    sign2,
    body,
    exponent,
    percent,
    suffixSpace,
    suffix,
    trailing
  ] = match;
  const signs = [sign1, sign2, trailing].filter(sign => sign !== undefined);
  const currency = prefix ?? suffix;
  if (
    signs.length > 1 ||
    (parenthesised && signs.length > 0) ||
    (prefix !== undefined && suffix !== undefined) ||
    (currency !== undefined && currency.length === 3 && !CURRENCY_CODES.has(currency)) ||
    (currency !== undefined && percent !== undefined) ||
    (exponent !== undefined && (currency !== undefined || percent !== undefined))
  ) {
    return undefined;
  }
  const number = readDigits(body!, convention);
  if (number === undefined || (exponent !== undefined && number.grouped)) {
    return undefined;
  }
  let value = Number(`${number.integer || "0"}.${number.fraction || "0"}${exponent ?? ""}`);
  if (!Number.isFinite(value)) {
    return undefined;
  }
  if (percent !== undefined) {
    value /= 100;
  }
  const negative = parenthesised || signs[0] === "-";
  value = negative && value !== 0 ? -value : value + 0;
  const decimals = number.fraction.length > 0 ? ".00" : "";
  let numFmt: string | undefined;
  if (currency !== undefined) {
    numFmt = currencyFormat(
      currency,
      prefix !== undefined,
      (prefixSpace ?? suffixSpace) === " ",
      decimals
    );
  } else if (percent !== undefined) {
    numFmt = `0${decimals}%`;
  } else if (exponent !== undefined) {
    numFmt = "0.00E+00";
  } else if (number.grouped) {
    numFmt = `#,##0${decimals}`;
  }
  return numFmt === undefined ? { value } : { value, numFmt };
}

/** The digits of a number's body: its integer and fraction digits, and whether it grouped thousands. */
function readDigits(
  body: string,
  convention: DecimalConvention
): { integer: string; fraction: string; grouped: boolean } | undefined {
  const parts = body.split(convention.decimal);
  if (parts.length > 2) {
    return undefined;
  }
  const [whole, fraction = ""] = parts as [string, string?];
  if (!/^\d*$/.test(fraction)) {
    return undefined;
  }
  let integer = whole;
  let grouped = false;
  if (!/^\d*$/.test(whole)) {
    const separator = convention.groups.find(group => whole.includes(group));
    const groups = separator === undefined ? [] : whole.split(separator);
    if (
      groups.length < 2 ||
      !/^[1-9]\d{0,2}$/.test(groups[0]!) ||
      groups.slice(1).some(group => !/^\d{3}$/.test(group))
    ) {
      return undefined;
    }
    integer = groups.join("");
    grouped = true;
  }
  if (integer === "" && fraction === "") {
    return undefined;
  }
  // `007`, `00.5`: an identifier, whose zeros a number would drop.
  if (integer.length > 1 && integer.startsWith("0")) {
    return undefined;
  }
  if (
    `${integer}${fraction}`.replace(/^0+/, "").replace(/0+$/, "").length > MAX_SIGNIFICANT_DIGITS
  ) {
    return undefined;
  }
  return { integer, fraction, grouped };
}

/** The format Excel gives a currency amount it reads from text (Excel 16: `$1,234.50`, `€12`, `12€`). */
function currencyFormat(
  currency: string,
  prefix: boolean,
  spaced: boolean,
  decimals: string
): string {
  const amount = `#,##0${decimals}`;
  if (currency === "$" && prefix) {
    return `"$"${amount}_);[Red]\\("$"${amount}\\)`;
  }
  if (currency === "€") {
    return prefix
      ? `[$€-2]\\ ${amount};[Red]\\-[$€-2]\\ ${amount}`
      : `${amount}\\ [$€-1];[Red]\\-${amount}\\ [$€-1]`;
  }
  const space = spaced ? " " : "";
  return prefix ? `"${currency}${space}"${amount}` : `${amount}"${space}${currency}"`;
}

/**
 * What a cell's text says about the decimal convention: `"point"` when it reads only with a decimal point, `"comma"`
 * only with a decimal comma, `undefined` when it reads both ways or neither.
 */
export function decimalEvidence(text: string): "point" | "comma" | undefined {
  const point = parseNumberText(text, DECIMAL_POINT) !== undefined;
  const comma = parseNumberText(text, DECIMAL_COMMA) !== undefined;
  return point === comma ? undefined : point ? "point" : "comma";
}

/** A date whose day and month order is not in its text. */
export interface DayMonthDate {
  /** The first and second fields, the year (four digits) and the time of day as a fraction. */
  readonly first: number;
  readonly second: number;
  readonly year: number;
  readonly time: number;
  readonly hasTime: boolean;
}

/** A date or time read from text: one that needs no order, one that does, or `undefined` for text that is neither. */
export type DateText =
  | { readonly kind: "date"; readonly typed: TypedText }
  | ({ readonly kind: "dayMonth" } & DayMonthDate);

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/**
 * A date or time in a form that names its own field order — ISO `2026-11-05` (with `T` or a space and a time),
 * `2026/11/05`, `5-Nov-2026`, `14:30`, `2:30 PM` — or a day-and-month date whose order the caller must decide.
 */
export function parseDateText(text: string): DateText | undefined {
  const s = text.trim().replace(/\u00a0/g, " ");
  const ymd = /^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})(?:[T ](.+))?$/.exec(s);
  if (ymd) {
    const time = ymd[5] === undefined ? 0 : parseTimeOfDay(ymd[5])?.time;
    const date = time === undefined ? undefined : civilDate(+ymd[1]!, +ymd[3]!, +ymd[4]!, time);
    return date === undefined
      ? undefined
      : { kind: "date", typed: dateValue(date, ymd[5] !== undefined) };
  }
  const named = /^(\d{1,2})[- ]([A-Za-z]{3,9})\.?[- ](\d{4}|\d{2})$/.exec(s);
  if (named) {
    const name = named[2]!.toLowerCase();
    const month = MONTHS.findIndex(
      (abbr, i) => name === abbr || (name.length > 3 && FULL_MONTHS[i]!.startsWith(name))
    );
    const date =
      month < 0 ? undefined : civilDate(fourDigitYear(named[3]!), month + 1, +named[1]!, 0);
    return date === undefined
      ? undefined
      : { kind: "date", typed: { value: date, numFmt: "d-mmm-yy" } };
  }
  const dm = /^(\d{1,2})([-/.])(\d{1,2})\2(\d{4}|\d{2})(?: (.+))?$/.exec(s);
  if (dm) {
    const time = dm[5] === undefined ? 0 : parseTimeOfDay(dm[5])?.time;
    if (time === undefined) {
      return undefined;
    }
    const first = +dm[1]!;
    const second = +dm[3]!;
    const year = fourDigitYear(dm[4]!);
    const hasTime = dm[5] !== undefined;
    const candidate = { first, second, year, time, hasTime };
    if (
      dayMonthValue(candidate, "dmy") === undefined &&
      dayMonthValue(candidate, "mdy") === undefined
    ) {
      return undefined;
    }
    return { kind: "dayMonth", ...candidate };
  }
  const time = parseTimeOfDay(s);
  return time === undefined
    ? undefined
    : { kind: "date", typed: { value: time.time, numFmt: time.numFmt } };
}

const FULL_MONTHS = [
  "january",
  "february",
  "march",
  "april",
  "may",
  "june",
  "july",
  "august",
  "september",
  "october",
  "november",
  "december"
];

/** Which orders a day-and-month date reads in: `"dmy"`, `"mdy"`, or `"either"` when both read. */
export function dayMonthEvidence(date: DayMonthDate): DayMonthOrder | "either" {
  const dmy = dayMonthValue(date, "dmy") !== undefined;
  const mdy = dayMonthValue(date, "mdy") !== undefined;
  return dmy && mdy ? "either" : dmy ? "dmy" : "mdy";
}

/** A day-and-month date read in `order`, or `undefined` when it is not a date in that order. */
export function dayMonthValue(
  date: DayMonthDate,
  order: DayMonthOrder | "same"
): TypedText | undefined {
  if (order === "same" && date.first !== date.second) {
    return undefined;
  }
  const [day, month] = order === "mdy" ? [date.second, date.first] : [date.first, date.second];
  const value = civilDate(date.year, month, day, date.time);
  return value === undefined ? undefined : dateValue(value, date.hasTime);
}

/** A date, formatted as Excel formats a date it reads from text: short date, or short date and time. */
function dateValue(date: Date, hasTime: boolean): TypedText {
  return { value: date, numFmt: hasTime ? SHORT_DATE_TIME_NUM_FMT_ID : SHORT_DATE_NUM_FMT_ID };
}

function fourDigitYear(text: string): number {
  return text.length > 2 ? +text : expandTwoDigitYear(+text);
}

/** `hh:mm[:ss[.fff]] [AM|PM]` as a fraction of a day, with the format Excel gives it. */
function parseTimeOfDay(text: string): { time: number; numFmt: string } | undefined {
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
    hour = (hour % 12) + (match[5].toLowerCase() === "pm" ? 12 : 0);
  }
  if (hour > 23 || minute > 59 || second > 59) {
    return undefined;
  }
  const seconds = match[3] === undefined ? "" : ":ss";
  return {
    time: (hour * 3600 + minute * 60 + second + fraction) / 86400,
    numFmt: `h:mm${seconds}${match[5] === undefined ? "" : " AM/PM"}`
  };
}

function civilDate(year: number, month: number, day: number, time: number): Date | undefined {
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1900 || year > 9999) {
    return undefined;
  }
  const date = new Date(Date.UTC(year, month - 1, day) + Math.round(time * 86400000));
  // `Date.UTC` rolls 31 April over into May; a date that does not exist is not a date.
  return date.getUTCDate() === day ? date : undefined;
}
