/**
 * BIFF palette indexes, shared by the `.xls` reader and writer. BIFF8's default palette itself is
 * `LEGACY_INDEXED_PALETTE` (`@utils/theme-colors`), which SpreadsheetML and the PDF renderer share; BIFF5's is
 * {@link BIFF5_DEFAULT_PALETTE}.
 */

/** The first palette index; 0–7 repeat 8–15 and are not written. */
export const FIRST_PALETTE_INDEX = 8;

/** `icv` for the system window-text colour, which a border or a pattern's foreground uses for "automatic". */
export const SYSTEM_FOREGROUND = 64;
/** `icv` for the system window colour — a pattern background's "automatic". */
export const SYSTEM_BACKGROUND = 65;
/** A font's "automatic" colour. */
export const FONT_AUTOMATIC = 0x7fff;

/**
 * BIFF5's default palette, entries 8–63 — what a BIFF5 workbook with no `Palette` record shows. It is not BIFF8's: 19 of
 * the 56 entries differ. [MS-XLS] documents only BIFF8's, and the tables xlrd and LibreOffice carry for BIFF5 disagree
 * with each other, so this is Excel's own: the `indexedColors` Excel 16 for Mac writes when it saves such a workbook as
 * XLSX, each entry checked against the colour Excel shows for a fill of that index.
 */
export const BIFF5_DEFAULT_PALETTE: readonly string[] = Object.freeze([
  "000000",
  "FFFFFF",
  "FF0000",
  "00FF00",
  "0000FF",
  "FFFF00",
  "FF00FF",
  "00FFFF",
  "800000",
  "008000",
  "000080",
  "808000",
  "800080",
  "008080",
  "C0C0C0",
  "808080",
  "8080FF",
  "802060",
  "FFFFC0",
  "A0E0E0",
  "600080",
  "FF8080",
  "0080C0",
  "C0C0FF",
  "000080",
  "FF00FF",
  "FFFF00",
  "00FFFF",
  "800080",
  "800000",
  "008080",
  "0000FF",
  "00CCFF",
  "69FFFF",
  "CCFFCC",
  "FFFF99",
  "A6CAF0",
  "CC9CCC",
  "CC99FF",
  "E3E3E3",
  "3366FF",
  "33CCCC",
  "339933",
  "999933",
  "996633",
  "996666",
  "666699",
  "969696",
  "3333CC",
  "336666",
  "003300",
  "333300",
  "663300",
  "993366",
  "333399",
  "424242"
]);
