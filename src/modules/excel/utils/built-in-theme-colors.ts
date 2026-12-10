/**
 * The built-in themes a workbook can name instead of carrying, and their colours.
 *
 * A workbook states the version of the theme it was made with — an `.xlsx` as `<workbookPr defaultThemeVersion>`, an
 * `.xlsb` as `BrtWbProp`'s `dwThemeVersion`, an `.xls` as its `Theme` record's ([MS-XLS] 2.4.326). When that version
 * names a built-in theme, Excel resolves the workbook's theme colours against that theme and ignores the theme part
 * (or the `.xls` package) entirely; a version it does not know, it reads the part for. Measured with Excel for Mac
 * 16.115.3 in all three formats: a theme part whose `accent5` is `0000FF` shows `accent5` as the built-in theme has it
 * under each version below, and as `0000FF` under any other version or none.
 *
 * [MS-XLS] names 124226, and its product behavior note 137 adds 123820; Excel also knows 166925 (the 2013 Office theme)
 * and 202300 (the 2023 one). No other version tried names a theme: 1, 99999, 124225, 145621, 153222, 164011, 166924
 * and 202301 do not — 153222 and 164011 among them, though `.xlsx` files state them too.
 *
 * Only the colour schemes are here, which is all a colour resolver needs; the parts themselves, for a writer, are in
 * `built-in-themes.ts`.
 */

import type { KeptAttributes } from "@excel/core/kept-attributes";
import { DEFAULT_OFFICE_THEME, type OoxmlThemeColorName } from "@utils/theme-colors";

type ThemeScheme = Readonly<Record<OoxmlThemeColorName, string>>;

/** The 2007 Office theme's scheme, which 123820 and 124226 both name. */
const OFFICE_2007: ThemeScheme = Object.freeze({
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "1F497D",
  lt2: "EEECE1",
  accent1: "4F81BD",
  accent2: "C0504D",
  accent3: "9BBB59",
  accent4: "8064A2",
  accent5: "4BACC6",
  accent6: "F79646",
  hlink: "0000FF",
  folHlink: "800080"
});

const OFFICE_2023: ThemeScheme = Object.freeze({
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "0E2841",
  lt2: "E8E8E8",
  accent1: "156082",
  accent2: "E97132",
  accent3: "196B24",
  accent4: "0F9ED5",
  accent5: "A02B93",
  accent6: "4EA72E",
  hlink: "467886",
  folHlink: "96607D"
});

const BUILT_IN_THEME_COLORS: ReadonlyMap<number, ThemeScheme> = new Map([
  [123820, OFFICE_2007],
  [124226, OFFICE_2007],
  [166925, DEFAULT_OFFICE_THEME],
  [202300, OFFICE_2023]
]);

/** The built-in theme version `workbookPr` (a workbook's `<workbookPr>` attributes, as kept) names, or `undefined`. */
export function statedBuiltInThemeVersion(
  workbookPr: KeptAttributes | undefined
): number | undefined {
  const version = Number(workbookPr?.defaultThemeVersion);
  return BUILT_IN_THEME_COLORS.has(version) ? version : undefined;
}

/**
 * The scheme of the built-in theme `workbookPr` names — what the workbook's theme colours resolve against, whatever its
 * theme part says — or `undefined` when it names none.
 */
export function statedBuiltInThemeColors(
  workbookPr: KeptAttributes | undefined
): ThemeScheme | undefined {
  const version = statedBuiltInThemeVersion(workbookPr);
  return version === undefined ? undefined : BUILT_IN_THEME_COLORS.get(version);
}
