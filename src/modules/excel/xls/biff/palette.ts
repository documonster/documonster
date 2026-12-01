/**
 * BIFF8 palette indexes, shared by the `.xls` reader and writer. The default palette itself is
 * `LEGACY_INDEXED_PALETTE` (`@utils/theme-colors`), which SpreadsheetML and the PDF renderer share.
 */

/** The first palette index; 0–7 repeat 8–15 and are not written. */
export const FIRST_PALETTE_INDEX = 8;

/** `icv` for the system window-text colour, which a border or a pattern's foreground uses for "automatic". */
export const SYSTEM_FOREGROUND = 64;
/** `icv` for the system window colour — a pattern background's "automatic". */
export const SYSTEM_BACKGROUND = 65;
/** A font's "automatic" colour. */
export const FONT_AUTOMATIC = 0x7fff;
