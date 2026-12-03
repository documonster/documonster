/**
 * A built-in number format a style names by its id rather than by a code.
 *
 * A style's `numFmt` is a format code, and most built-in ids have one (`15` is `d-mmm-yy`). The rest do not: 14 and
 * 22 are the short date, alone and with the time, 5–8 the currency formats, 41–44 the accounting ones, 27–36 and
 * 50–81 the East Asian and Thai dates, times and numbers, 23–26 reserved — each displayed in the form of the reader's
 * locale (`display-locale.ts`), so there is no one code to give them, and guessing one would state a format the file
 * never did. A code that one locale shows such an id as is a custom format of its own, which every locale shows as
 * written: a `mm-dd-yy` given the id 14 changed how Excel shows it. Those ids used to be dropped on read, so the cell
 * read as General and was written back as General: a currency column lost its currency on a round trip.
 *
 * Such an id is the style's `numFmtId` (`Style.numFmtId`): a read gives it with `numFmt` absent, a caller can set it,
 * the writers name the format by it, and a display shows it in its locale. It is a value the library knows, not one
 * it could not read, so nothing reports it. `numFmt` and `numFmtId` are one setting in two forms: setting either
 * clears the other, so a style the setters made holds at most one, and where both are present — a live style edited
 * in place — the code is the format. An id that shows a date or a time in every locale (14, 22, 27–36,
 * 50–58, 71–81) makes its cell's number a date, as `d-mmm-yy` does: the form is the locale's, that it is a date is
 * not. A date this library writes with no format of its own is written as 14 (`SHORT_DATE_NUM_FMT_ID`), as Excel
 * writes one.
 *
 * A reserved id no Excel defines a format for (82–163) is another matter: it names something this library does not
 * know. It is set aside on the style (`@utils/unrecognized-values`) — `numFmt` reads as absent, the id is written back
 * while it is, the read report lists it (`unrecognizedValues`, path `….style.numFmt`) and
 * `Workbook.discardUnrecognizedValues` drops it.
 *
 * A custom id (164 and up) whose `<numFmt>` is missing is not kept. It names no format in the file it came from, and
 * a writer numbers its custom formats afresh, so written back it would name whichever format took that number. It
 * reads as General, and the read reports it in `readWithDiagnostics().lost`.
 *
 * The states of a number format, then, and every reader and writer holds them the same way: **inherited** (neither
 * set — a sheet's format takes the workbook default's, `Workbook.getDefaultStyle`), an **explicit code** (`numFmt`
 * set; General is a value, not an absence, and is written as one), a **built-in id** (`numFmtId`), an **unknown
 * built-in id** (set aside and reported), and a **dangling reference** (read as General, reported, never written).
 * {@link numFmtIdOf} answers for both kinds of id, which every writer and display treats alike.
 */
import { ExcelArgumentError } from "@excel/errors";
import type { Style } from "@excel/types";
import { DISPLAY_LOCALES, shownCodeOfNumFmtId } from "@excel/utils/display-locale";
import { builtinNumberFormat } from "@excel/xlsx/defaultnumformats";
import { describeValue } from "@utils/describe-value";
import { isDateFmt } from "@utils/number-format";
import { setAsideValue, unrecognizedValue } from "@utils/unrecognized-values";

/** The first number-format id a workbook defines itself; the ones below are reserved for the built-ins. */
export const FIRST_CUSTOM_NUM_FMT_ID = 164;

/** Whether `id` is a reserved built-in number-format id other than General. */
export function isBuiltInNumFmtId(id: number): boolean {
  return Number.isInteger(id) && id > 0 && id < FIRST_CUSTOM_NUM_FMT_ID;
}

let localeIds: ReadonlySet<number> | undefined;

/**
 * Whether `id` is a built-in number format with no one code that Excel shows in the reader's locale — what
 * `Style.numFmtId` holds: 5–8, 14, 22, 23–36, 41–44 and 50–81.
 */
export function isLocaleNumFmtId(id: number): boolean {
  if (localeIds === undefined) {
    const ids = new Set<number>();
    for (let candidate = 1; candidate < FIRST_CUSTOM_NUM_FMT_ID; candidate++) {
      if (
        builtinNumberFormat(candidate) === undefined &&
        shownCodeOfNumFmtId(candidate) !== undefined
      ) {
        ids.add(candidate);
      }
    }
    localeIds = ids;
  }
  return localeIds.has(id);
}

/** What `Style.numFmtId` takes, as a refusal names it. */
export const LOCALE_NUM_FMT_ID_EXPECTED =
  "a built-in number format with no format code (5–8, 14, 22, 23–36, 41–44, 50–81); set any other format as numFmt";

/** Why a differential format takes no `numFmtId`, as a refusal names it. */
export const DIFFERENTIAL_NUM_FMT_ID_EXPECTED =
  "absent: a differential format states its number format as a code (numFmt)";

/**
 * Refuse a `numFmtId` on the style of a differential format — a conditional format's, a table column's, one of the
 * workbook's `<dxfs>`. A `<dxf>`'s `<numFmt>` and a `BrtDXF`'s number-format property both state a code; an id alone
 * has nowhere to go, and was dropped without a word. The setters refuse it ({@link DIFFERENTIAL_NUM_FMT_ID_EXPECTED});
 * every differential-format writer refuses it too, for a style that reached it another way (`Workbook.setModel`).
 */
export function refuseDifferentialNumFmtId(style: object | undefined): void {
  const id = (style as Partial<Style> | undefined)?.numFmtId;
  if (id !== undefined) {
    throw new ExcelArgumentError(
      "style.numFmtId",
      `style.numFmtId must be ${DIFFERENTIAL_NUM_FMT_ID_EXPECTED}, got ${describeValue(id)}.`
    );
  }
}

/**
 * {@link numFmtIdOf}, for a writer: the built-in id it names `style`'s format by, where the style has no code — a
 * code a live edit gave it (`Cell.getStyle(ws, a).numFmt = "0.00"`) is its format, as the setters make it. A
 * `numFmtId` the setters would refuse ({@link isLocaleNumFmtId}) is refused here too: a live style is edited without
 * them, and written as it is the id would name a format the file does not define, which reads back as General.
 */
export function writtenNumFmtId(style: object | undefined): number | undefined {
  const own = style as Partial<Style> | undefined;
  if (own?.numFmt) {
    return undefined;
  }
  const id = own?.numFmtId;
  if (id !== undefined && !isLocaleNumFmtId(id)) {
    throw new ExcelArgumentError(
      "style.numFmtId",
      `style.numFmtId must be ${LOCALE_NUM_FMT_ID_EXPECTED}, got ${describeValue(id)}.`
    );
  }
  return numFmtIdOf(style);
}

/**
 * Give `style`, whose `numFmt` the caller leaves absent, the built-in number format `id`: as its `numFmtId` where the
 * library knows the format ({@link isLocaleNumFmtId}), else set aside as a value it does not.
 */
export function assignNumFmtId(style: object, id: number): void {
  if (isLocaleNumFmtId(id)) {
    (style as Partial<Style>).numFmtId = id;
  } else {
    setAsideValue(style, "numFmt", String(id));
  }
}

/**
 * The built-in number-format id `style` names in place of a code — its `numFmtId`, or an unknown id a read set aside —
 * for a caller that has found its `numFmt` absent.
 */
export function numFmtIdOf(style: object | undefined): number | undefined {
  return (style as Partial<Style> | undefined)?.numFmtId ?? unrecognizedNumFmtId(style);
}

/**
 * The unknown built-in number-format id (82–163) a read set aside on `style`, which the read reports
 * (`unrecognizedValues`) and `Workbook.discardUnrecognizedValues` drops.
 */
export function unrecognizedNumFmtId(style: object | undefined): number | undefined {
  // A `numFmtId` set since takes over, as a `numFmt` does: the two are one setting.
  if ((style as Partial<Style> | undefined)?.numFmtId !== undefined) {
    return undefined;
  }
  const text = unrecognizedValue(style, "numFmt");
  if (text === undefined) {
    return undefined;
  }
  const id = Number(text);
  return isBuiltInNumFmtId(id) ? id : undefined;
}

const dateIds = new Map<number, boolean>();

/**
 * Whether a number format shows a number as a date: by its code, or — a format with none — by the built-in id it
 * names instead. What every reader asks to decide whether a cell's serial number is a date.
 */
export function showsDate(code: string | undefined, builtInId: number | undefined): boolean {
  return code !== undefined
    ? isDateFmt(code)
    : builtInId !== undefined && isDateNumFmtId(builtInId);
}

/**
 * Whether the built-in number-format `id` shows a date or a time in every locale (14, 22, 27–36, 50–58 and 71–81 do;
 * the currencies 5–8 do not). A cell formatted with one holds a date as a serial number, as one formatted `d-mmm-yy`
 * does, and is read as one: which form the date takes is the locale's, that it is one is not.
 */
export function isDateNumFmtId(id: number): boolean {
  let isDate = dateIds.get(id);
  if (isDate === undefined) {
    const code = builtinNumberFormat(id);
    isDate =
      code !== undefined
        ? isDateFmt(code)
        : DISPLAY_LOCALES.every(locale => {
            const shown = shownCodeOfNumFmtId(id, locale);
            return shown !== undefined && isDateFmt(shown);
          });
    dateIds.set(id, isDate);
  }
  return isDate;
}
