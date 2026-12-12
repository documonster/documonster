/**
 * Building a writer's loss report — the features a model carries that a binary writer (`.xlsb`, `.xls`) does not emit.
 * Shared so every writer words a counted feature and a kept-as-read setting the same way.
 */

import { KEPT_ATTRIBUTES_KEY, type KeptAttributesByTag } from "@excel/core/kept-attributes";
import { findKeptSheetSettings } from "@excel/utils/sheet-settings-checks";

/** Report `name` when `count` is positive: alone for one, with its count for more. */
export function addCountedLoss(losses: string[], name: string, count: number): void {
  if (count > 0) {
    losses.push(count === 1 ? name : `${name} (${count})`);
  }
}

/**
 * Report every sheet setting a reader kept as read because it is outside the format's vocabulary: a binary format
 * stores these as codes and numbers, so there is no record to put the text in.
 */
export function addKeptSheetSettingLosses(losses: string[], worksheet: object): void {
  for (const { path, value } of findKeptSheetSettings(worksheet)) {
    losses.push(`${path} ${JSON.stringify(value)}, kept as read from a file`);
  }
}

/**
 * Kept attributes that are an application's state rather than the workbook's content — the window, the scroll
 * position, the theme version a file was saved with, the privacy prompt — and are not reported: as the cursor is not
 * (see `xlsb/write/losses.ts`), reporting them would report nearly every workbook Excel saved.
 */
const STATE: Readonly<Record<string, ReadonlySet<string> | "all">> = {
  workbookView: "all",
  sheetView: "all",
  workbookPr: new Set(["filterPrivacy", "defaultThemeVersion"]),
  calcPr: new Set(["calcCompleted", "concurrentCalc", "concurrentManualCount"])
};

/** The attributes, by tag, a format's own records hold, and which it therefore does not lose. */
export type HeldAttributes = Readonly<Record<string, ReadonlySet<string>>>;

function isContent(
  tag: string,
  attributes: Readonly<Record<string, string>>,
  held: HeldAttributes
): boolean {
  const state = STATE[tag];
  return (
    state !== "all" &&
    Object.keys(attributes).some(name => !state?.has(name) && !held[tag]?.has(name))
  );
}

/** The kept attributes `holder` carries, by tag, counted into `counts`; nested objects too when `deep`. */
function countKept(
  counts: Map<string, number>,
  holder: unknown,
  deep = false,
  held: HeldAttributes = {}
): void {
  if (holder === null || typeof holder !== "object") {
    return;
  }
  if (Array.isArray(holder)) {
    for (const item of holder) {
      countKept(counts, item, deep, held);
    }
    return;
  }
  const kept = (holder as { [KEPT_ATTRIBUTES_KEY]?: KeptAttributesByTag })[KEPT_ATTRIBUTES_KEY];
  for (const [tag, attributes] of Object.entries(kept ?? {})) {
    if (isContent(tag, attributes, held)) {
      counts.set(tag, (counts.get(tag) ?? 0) + 1);
    }
  }
  if (deep) {
    for (const [key, value] of Object.entries(holder)) {
      if (key !== KEPT_ATTRIBUTES_KEY && value !== null && typeof value === "object") {
        countKept(counts, value, true, held);
      }
    }
  }
}

function addCounted(losses: string[], counts: ReadonlyMap<string, number>): void {
  for (const [tag, count] of counts) {
    addCountedLoss(
      losses,
      `<${tag}> attributes kept from an XLSX, which this format has no place for`,
      count
    );
  }
}

/**
 * Report the attributes an XLSX read kept that nothing in the model holds (`@excel/core/kept-attributes`), one line
 * per element counted over the sheet: a binary format has no place for an attribute's text.
 *
 * @param options.pictures - Whether the format loses a picture's: XLSB writes drawings as DrawingML, as XLSX does,
 *   and keeps them; XLS does not.
 * @param options.held - What the format's own records hold: XLSB's `fPivot` carries `<conditionalFormatting pivot>`,
 *   its `fGTE` a threshold's `gte`.
 */
export function addKeptAttributeLosses(
  losses: string[],
  worksheet: object,
  options: { readonly pictures: boolean; readonly held?: HeldAttributes }
): void {
  const sheet = worksheet as Record<string, unknown> & {
    readonly properties?: { readonly outlineProperties?: unknown };
    readonly rows?: readonly { readonly cells?: readonly unknown[] }[];
    readonly dataValidations?: Readonly<Record<string, unknown>>;
    readonly keptAttributes?: KeptAttributesByTag;
  };
  const counts = new Map<string, number>();
  countKept(counts, sheet.properties);
  countKept(counts, sheet.properties?.outlineProperties);
  countKept(counts, sheet.pageSetup);
  countKept(counts, sheet.views);
  countKept(counts, { [KEPT_ATTRIBUTES_KEY]: sheet.keptAttributes });
  for (const row of sheet.rows ?? []) {
    countKept(counts, row);
    countKept(counts, row.cells);
  }
  countKept(counts, sheet.cols);
  countKept(counts, Object.values(sheet.dataValidations ?? {}));
  countKept(counts, sheet.conditionalFormattings, true, options.held);
  if (options.pictures) {
    countKept(counts, sheet.media, true);
  }
  addCounted(losses, counts);
}

/**
 * {@link addKeptAttributeLosses} for what a workbook keeps outside its sheets.
 *
 * @param held - What the format's own records hold: XLSB's `BrtWbProp` and `BrtCalcProp` carry most of `<workbookPr>`
 *   and `<calcPr>`.
 */
export function addWorkbookKeptAttributeLosses(
  losses: string[],
  model: object,
  held: HeldAttributes = {}
): void {
  const book = model as Record<string, unknown>;
  const counts = new Map<string, number>();
  countKept(counts, book.properties, false, held);
  countKept(counts, book.calcProperties, false, held);
  countKept(counts, book.views);
  countKept(counts, book.definedNames);
  addCounted(losses, counts);
}
