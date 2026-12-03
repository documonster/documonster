/**
 * How a format takes what it leaves out from the format it inherits — the workbook's default cell format, or a cell's
 * named style — and how a read says that a format holds a facet plainly. The XLSX and XLSB readers and writers share
 * these rules rather than each holding a copy, so the two containers cannot come to disagree about what a format is:
 * the copies already had once, and an XLSB date written under a default date-time format lost its time.
 *
 * Each container keeps its own shape — a style object on the XLSX side, a cell-format table on the XLSB side — and
 * hands these functions the parts they decide on.
 */
import type { Borders, Fill, Font, Style } from "@excel/types";
import { numFmtCode } from "@excel/utils/num-fmt-code";
import { assignNumFmtId, numFmtIdOf, showsDate } from "@excel/utils/num-fmt-id";
import { excelNameKey } from "@utils/name-key";

/** The facets a format takes one by one from the format it inherits, where it does not hold them itself. */
export const INHERITED_FACETS = ["font", "fill", "border", "alignment", "protection"] as const;

/**
 * The format a format of the named style `styleName` inherits what it leaves out from: that style's, else — a format
 * of no named style, or of one `namedStyles` does not hold, as the Normal style is not — the default cell format.
 * `namedStyles` is keyed by `excelNameKey`.
 *
 * Reading a format, showing it and writing it all ask this, and must give one answer: a read that states a plain facet
 * against one format while display and the writer fill it in from another shows and saves the wrong one (#280).
 */
export function basedOnFormat(
  styleName: string | undefined,
  namedStyles: ReadonlyMap<string, Partial<Style>> | undefined,
  defaults: Partial<Style> | undefined
): Partial<Style> | undefined {
  return (
    (styleName === undefined ? undefined : namedStyles?.get(excelNameKey(styleName))) ?? defaults
  );
}

/** A number format as both containers hold it: a code, or a built-in id, for a format with none (`num-fmt-id.ts`). */
export interface NumberFormatRef {
  readonly code?: string | undefined;
  readonly builtInId?: number | undefined;
}

/**
 * The number format a format that holds none takes from the one it inherits, or `undefined` when it takes none. A
 * date takes it only where it shows a date — a date under a default `0.00` would open as `45306.00` — and is then left
 * to its container's own date format.
 */
export function inheritedNumberFormat(
  inherited: NumberFormatRef | undefined,
  isDate: boolean
): NumberFormatRef | undefined {
  if (
    inherited === undefined ||
    (inherited.code === undefined && inherited.builtInId === undefined)
  ) {
    return undefined;
  }
  if (isDate && !showsDate(inherited.code, inherited.builtInId)) {
    return undefined;
  }
  return inherited.code !== undefined
    ? { code: inherited.code }
    : { builtInId: inherited.builtInId };
}

/** A style's number format as a {@link NumberFormatRef}. */
export function numberFormatOfStyle(style: Partial<Style> | undefined): NumberFormatRef {
  const numFmt = style?.numFmt;
  return numFmt ? { code: numFmtCode(numFmt) } : { builtInId: numFmtIdOf(style) };
}

/**
 * `model` with what it leaves out taken from `inherited`: each facet it does not hold, its number format by
 * {@link inheritedNumberFormat}, and its named style. `model` is not changed.
 */
export function withInheritedFacets(
  model: Partial<Style>,
  inherited: Partial<Style>,
  isDate: boolean
): Partial<Style> {
  const merged: Partial<Style> = { ...model };
  const own = numberFormatOfStyle(model);
  if (own.code === undefined && own.builtInId === undefined) {
    const taken = inheritedNumberFormat(numberFormatOfStyle(inherited), isDate);
    if (taken?.code !== undefined) {
      merged.numFmt = taken.code;
    } else if (taken?.builtInId !== undefined) {
      assignNumFmtId(merged, taken.builtInId);
    }
  }
  for (const facet of INHERITED_FACETS) {
    if (merged[facet] === undefined && inherited[facet] !== undefined) {
      (merged as Record<string, unknown>)[facet] = inherited[facet];
    }
  }
  if (!merged.styleName && inherited.styleName) {
    merged.styleName = inherited.styleName;
  }
  return merged;
}

/** What a container reads as a facet's plain value: its first font, its first fill, its first border. */
export interface PlainFacets {
  readonly font: Partial<Font>;
  readonly fill: Fill;
  readonly border: Partial<Borders>;
}

/**
 * Where the format `model` — read from the file — is based on (see {@link basedOnFormat}) sets a facet `model` leaves
 * plain, say so: General, the plain font, fill and border, no alignment, the default protection, the Normal style. A
 * style that holds nothing takes every facet from that format — it is what a cell with no style is written as — so a
 * plain facet left out would read, be shown and be written as that format's.
 *
 * `ownNumFmtId` is the format's own built-in number-format id, for a reader that keeps it beside `model` rather than on it.
 */
export function statePlainFacets(
  model: Partial<Style>,
  basedOn: Partial<Style> | undefined,
  plain: PlainFacets,
  ownNumFmtId?: number
): void {
  if (basedOn === undefined) {
    return;
  }
  const own = numberFormatOfStyle(model);
  const inherited = numberFormatOfStyle(basedOn);
  if (
    (inherited.code !== undefined || inherited.builtInId !== undefined) &&
    own.code === undefined &&
    own.builtInId === undefined &&
    ownNumFmtId === undefined
  ) {
    model.numFmt = "General";
  }
  if (basedOn.font && !model.font) {
    model.font = plain.font;
  }
  if (basedOn.fill && !model.fill) {
    model.fill = plain.fill;
  }
  if (basedOn.border && !model.border) {
    model.border = plain.border;
  }
  if (basedOn.alignment && !model.alignment) {
    model.alignment = {};
  }
  if (basedOn.protection && !model.protection) {
    model.protection = { locked: true, hidden: false };
  }
  if (basedOn.styleName && !model.styleName) {
    model.styleName = "Normal";
  }
}
