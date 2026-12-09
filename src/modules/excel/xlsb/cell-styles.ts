/**
 * The style a cell format of a styles part (`StyleTable`) gives a cell, a row or a column — what the buffered XLSB
 * reader and the streaming one both put on what they read, so the two cannot disagree about a cell's format.
 */
import type { Style } from "@excel/types";
import { basedOnFormat, statePlainFacets } from "@excel/utils/inherited-format";
import { assignNumFmtId } from "@excel/utils/num-fmt-id";
import type { StyleTable } from "@excel/xlsb/styles";

/**
 * The style a cell-format index names, in the model's shape.
 *
 * Shared by the row and the column paths, which reference their format the same way a cell does —
 * through an index into the same table.
 *
 * Index 0 is the workbook's default format, which a cell, row or column naming it does not have *of its own*: a style
 * with nothing in it is the default format, as it is for a cell made since, and the writer writes the default back
 * (`WorkbookCore._defaultStyle`). It still decides what a value is — see {@link formatsDate}.
 */
export function styleAt(
  styles: StyleTable | undefined,
  index: number | undefined
): ReturnType<typeof formatAt> {
  return index === 0 ? undefined : formatAt(styles, index);
}

/** {@link styleAt}, index 0 included. */
function formatAt(
  styles: StyleTable | undefined,
  index: number | undefined
): Partial<Style> | undefined {
  // No check for index 0 here. `readStyles` already collapses a zero `iFmt`/`iFont`/`iFill` to
  // "no format", so a second copy of that policy in this function was unreachable — and two places
  // encoding one rule is how they come to disagree.
  if (styles === undefined || index === undefined) {
    return undefined;
  }
  const styleName = styles.styleNames[index];
  const style: Partial<Style> = {
    ...(styles.numberFormats[index] === undefined ? {} : { numFmt: styles.numberFormats[index] }),
    ...(styles.fonts[index] === undefined ? {} : { font: styles.fonts[index] }),
    ...(styles.fills[index] === undefined ? {} : { fill: styles.fills[index] }),
    ...(styles.borders[index] === undefined ? {} : { border: styles.borders[index] }),
    ...(styles.alignments[index] === undefined ? {} : { alignment: styles.alignments[index] }),
    ...(styles.protections[index] === undefined ? {} : { protection: styles.protections[index] }),
    // Beside the facets, where the XLSX reader puts them (`StyleModelEntry`), for a writer to put back.
    ...styles.xfFlags[index],
    ...(styleName === undefined ? {} : { styleName })
  };
  // A plain facet what the format is based on sets is stated — see `statePlainFacets`: its named style's, else the
  // default's. The default's own facets are its own.
  if (index !== 0) {
    statePlainFacets(
      style,
      basedOnFormat(styleName, styles.namedFormats, defaultCellFormat(styles)),
      { font: styles.defaultFont ?? {}, fill: { type: "pattern", pattern: "none" }, border: {} },
      styles.numberFormatIds[index]
    );
  }
  return Object.keys(style).length === 0 ? undefined : style;
}

/**
 * The default cell format (index 0) — what a cell written with no style has — as what it sets beyond a cell with no
 * format, or `undefined`: see `StylesXform.getDefaultStyleModel`.
 */
export function defaultCellFormat(styles: StyleTable | undefined): Partial<Style> | undefined {
  if (styles === undefined) {
    return undefined;
  }
  if (!defaultCellFormats.has(styles)) {
    defaultCellFormats.set(
      styles,
      withNumberFormatId(formatAt(styles, 0), styles.numberFormatIds[0])
    );
  }
  return defaultCellFormats.get(styles);
}

/** {@link defaultCellFormat}, once per styles part: every styled cell asks for it. */
const defaultCellFormats = new WeakMap<StyleTable, Partial<Style> | undefined>();

/**
 * The built-in number-format id the cell format `index` names without a code — see `num-fmt-id.ts` — or
 * `undefined`.
 */
export function numberFormatIdAt(
  styles: StyleTable | undefined,
  index: number | undefined
): number | undefined {
  // Index 0's is the default format's — see `styleAt`.
  return index === undefined || index === 0 ? undefined : styles?.numberFormatIds[index];
}

/** {@link styleAt}, with the built-in number-format id beside it: a cell's, a row's, a column's or a styled blank range's. */
export function styleWithNumberFormatId(
  styles: StyleTable | undefined,
  index: number | undefined
): Partial<Style> {
  return withNumberFormatId(styleAt(styles, index), numberFormatIdAt(styles, index)) ?? {};
}

/** `style` with the built-in number-format `id` kept beside it, or `style` as it is when there is none. */
export function withNumberFormatId(
  style: Partial<Style> | undefined,
  id: number | undefined
): Partial<Style> | undefined {
  if (id === undefined) {
    return style;
  }
  const kept: Partial<Style> = { ...style };
  assignNumFmtId(kept, id);
  return kept;
}
