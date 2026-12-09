/**
 * The colour Excel shows for a colour as a workbook stores it.
 *
 * A font, fill or border names its colour in one of three ways (ECMA-376 §18.8.19): an RGB (`argb`), an index into
 * the workbook's palette (`indexed`), or a slot of the workbook's theme with a tint (`theme`, `tint`). The last two
 * mean nothing without the workbook: its `<indexedColors>` may replace any palette entry, and its theme part names
 * the slots. This is the one place both are read — `Workbook.resolveColor`, the PDF and Word renderers, the sparkline
 * renderer and the `.xls` writer resolve through it, so a colour shows the same wherever it is drawn.
 */

import { themeXmlColors, workbookThemeXml } from "@excel/chart/render/workbook-theme";
import type { OpaquePart } from "@excel/core/opaque-part";
import type { Color } from "@excel/types";
import {
  CELL_THEME_PALETTE,
  CELL_THEME_SLOTS,
  defaultIndexedColor,
  rgbOfHex,
  tintSpreadsheetColor
} from "@utils/theme-colors";

/** A styles part's `<colors>` (`CT_Colors`, ECMA-376 §18.8.11), as read. */
export interface StyleSheetColors {
  /**
   * `<indexedColors>`: what each palette index means, as its `rgbColor/@rgb` (`AARRGGBB`). Entry `n` is what
   * `<color indexed="n"/>` shows; an index past the end shows the default palette's entry.
   */
  readonly indexed?: readonly string[];
  /** `<mruColors>`: the colours Excel's pickers offer as recently used, in their order. */
  readonly mru?: readonly Partial<Color>[];
}

/** The workbook state a colour is resolved against. */
interface ColorSource {
  readonly _themes?: unknown;
  readonly _opaqueParts?: readonly OpaquePart[];
  readonly _colors?: StyleSheetColors;
}

/** A colour as `RRGGBB`, from the colour a workbook stores. */
export type ColorResolver = (color: Partial<Color> | undefined) => string | undefined;

/** The colours of a workbook with the default Office theme and palette — a streamed one, or none at all. */
export const DEFAULT_COLOR_RESOLVER: ColorResolver = /* @__PURE__ */ colorResolver(
  undefined,
  undefined
);

/** A resolver for the colours of a workbook model (`WorkbookModel`), as a writer has it — see {@link colorResolver}. */
export function modelColorResolver(model: {
  readonly themes?: unknown;
  readonly opaqueParts?: readonly OpaquePart[];
  readonly colors?: StyleSheetColors;
}): ColorResolver {
  return colorResolver(workbookThemeXml(model.themes, model.opaqueParts), model.colors);
}

/** A resolver for `workbook`'s colours — see {@link colorResolver}. */
export function workbookColorResolver(workbook: ColorSource | undefined): ColorResolver {
  return colorResolver(
    workbookThemeXml(workbook?._themes, workbook?._opaqueParts),
    workbook?._colors
  );
}

/**
 * A resolver for the colours of a workbook with this theme part (`workbookThemeXml`: the default Office theme without
 * one) and `<colors>` (the default palette, entry by entry, where they replace none).
 *
 * The resolver answers `RRGGBB` (uppercase, no alpha), or `undefined` for no colour, "automatic" (an empty colour), a
 * system colour (`indexed` 64 and up, whose colour depends on what it colours) and a theme index past the scheme.
 */
export function colorResolver(
  themeXml: string | undefined,
  colors: StyleSheetColors | undefined
): ColorResolver {
  const scheme = themeXml === undefined ? undefined : themeXmlColors(themeXml);
  const theme = CELL_THEME_SLOTS.map((slot, index) => scheme?.[slot] ?? CELL_THEME_PALETTE[index]!);
  const palette = colors?.indexed;
  return color => {
    if (color === undefined || color === null) {
      return undefined;
    }
    if (typeof color.argb === "string") {
      return rgbOfHex(color.argb);
    }
    if (typeof color.theme === "number") {
      const base = theme[color.theme];
      if (base === undefined) {
        return undefined;
      }
      return typeof color.tint === "number" ? tintSpreadsheetColor(base, color.tint) : base;
    }
    if (typeof color.indexed === "number") {
      return indexedColor(color.indexed, palette);
    }
    return undefined;
  };
}

/**
 * What `indexed` shows: the workbook's palette entry, else the default palette's. The system colours (64 and up — the
 * window's text and background colours and the like) have no colour of their own: Excel shows a font in 64 black and
 * a fill in it white, and a palette replaces none of them.
 */
function indexedColor(index: number, palette: readonly string[] | undefined): string | undefined {
  const fallback = defaultIndexedColor(index);
  if (fallback === undefined) {
    return undefined;
  }
  const custom = palette?.[index];
  return (custom === undefined ? undefined : rgbOfHex(custom)) ?? fallback;
}
