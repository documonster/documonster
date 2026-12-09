/**
 * What an `.xls` write drops, named so a caller can be told — the counterpart of `xlsb/write/losses.ts`.
 *
 * A scan of the model rather than a report from each record writer, for the reason that module gives: nothing in the
 * record writers touches the fields below, so there is nowhere in them to notice the omission. Each check fires on a
 * feature the model actually carries, never on a default, so a workbook built through the API reports nothing it
 * does not have.
 *
 * Losses the record writers *can* see — a formula BIFF8 cannot encode, a cell past row 65,536, a colour the palette
 * had to approximate, a data validation whose formula has no BIFF8 form — are reported where they happen
 * (`sheet.ts`, `styles.ts`, `package.ts`).
 */
import type { WorkbookModel } from "@excel/core/workbook-model";
import type { WorksheetModel } from "@excel/core/worksheet";
import { parseLegacyPasswordHash } from "@excel/utils/legacy-password";
import {
  addCountedLoss,
  addKeptAttributeLosses,
  addKeptSheetSettingLosses,
  addWorkbookKeptAttributeLosses
} from "@excel/utils/write-losses";
import {
  XLS_CALC_PROPERTIES_HELD,
  XLS_WORKBOOK_PROPERTIES_HELD
} from "@excel/xls/biff/book-settings";

/** A worksheet field carrying a feature this writer does not emit, and the name to report it under. */
const SHEET_FEATURES: readonly {
  readonly name: string;
  readonly count: (sheet: SheetLike) => number;
}[] = [
  { name: "table", count: sheet => sheet.tables?.length ?? 0 },
  { name: "pivot table", count: sheet => sheet.pivotTables?.length ?? 0 },
  { name: "sort state", count: sheet => (sheet.sortStateXml === undefined ? 0 : 1) },
  { name: "shape", count: sheet => sheet.shapes?.length ?? 0 },
  { name: "chart", count: sheet => sheet.charts?.length ?? 0 },
  // Pictures are written: placed ones (`pictures.ts`), a header's or footer's (`header-pictures.ts`) and a sheet's
  // background (`background.ts`), each reporting what it cannot write.
  { name: "sparkline group", count: sheet => sheet.sparklineGroups?.length ?? 0 },
  { name: "form control", count: sheet => sheet.formControls?.length ?? 0 },
  { name: "legacy control", count: sheet => sheet.legacyControls?.length ?? 0 },
  { name: "ignored-error rule", count: sheet => sheet.ignoredErrors?.length ?? 0 },
  { name: "threaded comment", count: sheet => sheet.threadedComments?.length ?? 0 },
  { name: "watermark", count: sheet => (sheet.watermark ? 1 : 0) },
  { name: "preserved part", count: sheet => sheet.opaqueRels?.length ?? 0 },
  {
    // The permissions are written, and the legacy 16-bit verifier in `Password`; a SHA-512 hash with no legacy
    // verifier beside it (a sheet read from an XLSX Excel wrote) has no BIFF8 form.
    name: "sheet protection password",
    count: sheet =>
      sheet.sheetProtection?.hashValue !== undefined &&
      parseLegacyPasswordHash(sheet.sheetProtection.legacyPasswordHash) === undefined
        ? 1
        : 0
  }
];

/** The subset of a worksheet model these checks read. */
interface SheetLike {
  readonly tables?: readonly unknown[];
  readonly pivotTables?: readonly unknown[];
  readonly conditionalFormattings?: readonly unknown[];
  readonly autoFilter?: unknown;
  readonly sortStateXml?: string;
  readonly shapes?: readonly unknown[];
  readonly charts?: readonly unknown[];
  readonly media?: readonly { readonly type?: string }[];
  readonly sparklineGroups?: readonly unknown[];
  readonly formControls?: readonly unknown[];
  readonly legacyControls?: readonly unknown[];
  readonly ignoredErrors?: readonly unknown[];
  readonly threadedComments?: readonly unknown[];
  readonly watermark?: unknown;
  readonly opaqueRels?: readonly unknown[];
  readonly sheetProtection?: {
    readonly hashValue?: string;
    readonly legacyPasswordHash?: string;
  } | null;
}

/** Features a worksheet carries and this writer does not emit, unqualified. */
export function worksheetLosses(worksheet: WorksheetModel): readonly string[] {
  const sheet = worksheet as unknown as SheetLike;
  const losses: string[] = [];
  for (const feature of SHEET_FEATURES) {
    addCountedLoss(losses, feature.name, feature.count(sheet));
  }
  addKeptSheetSettingLosses(losses, worksheet);
  addKeptAttributeLosses(losses, worksheet as object, { pictures: true });
  return losses;
}

/** Features a workbook carries, outside any one sheet, that this writer does not emit. */
export function workbookLosses(model: WorkbookModel): readonly string[] {
  const losses: string[] = [];
  addCountedLoss(losses, "chartsheet", model.chartsheets?.length ?? 0);
  // Named one by one: what a preserved part is (a VBA project, printer settings, custom XML) is in its path.
  for (const part of model.opaqueParts ?? []) {
    losses.push(`preserved part ${part.path}`);
  }
  addCountedLoss(
    losses,
    "slicer or timeline part",
    Object.keys(model.slicerParts ?? {}).length + Object.keys(model.timelineParts ?? {}).length
  );
  addCountedLoss(losses, "additional workbook view", Math.max(0, (model.views?.length ?? 0) - 1));
  const protection = model.protection;
  // A legacy 16-bit verifier is written in `Password` / `Prot4RevPass`; an ISO (SHA-512) hash has no BIFF8 form.
  if (
    (protection?.workbookPassword === undefined && protection?.hashValue !== undefined) ||
    (protection?.workbookPassword !== undefined &&
      parseLegacyPasswordHash(protection.workbookPassword) === undefined)
  ) {
    losses.push("workbook protection password");
  }
  if (
    protection?.revisionsPassword !== undefined &&
    parseLegacyPasswordHash(protection.revisionsPassword) === undefined
  ) {
    losses.push("revisions protection password");
  }
  addWorkbookKeptAttributeLosses(losses, model, {
    workbookPr: XLS_WORKBOOK_PROPERTIES_HELD,
    calcPr: XLS_CALC_PROPERTIES_HELD
  });
  return losses;
}
