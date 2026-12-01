/**
 * The OLE property sets an `.xls` carries its document properties in ([MS-OLEPS] 2.21, 2.23):
 * `\u0005SummaryInformation` and `\u0005DocumentSummaryInformation`. Shared by the `.xls` reader and writer.
 */

import type { WorkbookModel } from "@excel/core/workbook-model";

/** The model's document properties an `.xls` can carry. */
export type XlsDocumentProperties = Partial<
  Pick<
    WorkbookModel,
    | "title"
    | "subject"
    | "creator"
    | "keywords"
    | "description"
    | "lastModifiedBy"
    | "created"
    | "modified"
    | "category"
    | "manager"
    | "company"
  >
>;

export const SUMMARY_FMTID = "F29F85E0-4FF9-1068-AB91-08002B27B3D9";
export const DOCUMENT_SUMMARY_FMTID = "D5CDD502-2E9C-101B-9397-08002B2CF9AE";

export const VT_I2 = 0x0002;
export const VT_LPSTR = 0x001e;
export const VT_LPWSTR = 0x001f;
export const VT_FILETIME = 0x0040;

/** The code-page property's id. */
export const PID_CODEPAGE = 1;
/** `PIDSI_APPNAME`: the application that wrote the file. */
export const PIDSI_APPNAME = 18;

/** `PIDSI_*` ([MS-OLEPS] 2.21) → model field. */
export const SUMMARY_FIELDS: ReadonlyMap<number, keyof XlsDocumentProperties> = new Map([
  [2, "title"],
  [3, "subject"],
  [4, "creator"],
  [5, "keywords"],
  [6, "description"],
  [8, "lastModifiedBy"],
  [12, "created"],
  [13, "modified"]
]);

/** `PIDDSI_*` ([MS-OLEPS] 2.23) → model field. */
export const DOCUMENT_SUMMARY_FIELDS: ReadonlyMap<number, keyof XlsDocumentProperties> = new Map([
  [2, "category"],
  [14, "manager"],
  [15, "company"]
]);

/** Whether a model field holds a date (`VT_FILETIME`) rather than text. */
export function isDateField(field: keyof XlsDocumentProperties): field is "created" | "modified" {
  return field === "created" || field === "modified";
}

/** Milliseconds between 1601-01-01 (the `FILETIME` epoch) and 1970-01-01. */
export const FILETIME_EPOCH_OFFSET = 11_644_473_600_000;

/** The last millisecond since 1970 a `FILETIME` (signed 64-bit 100-ns ticks since 1601) reaches. */
export const LAST_FILETIME = Number(0x7fffffffffffffffn / 10_000n) - FILETIME_EPOCH_OFFSET;

/** A `FILETIME`'s two 32-bit halves as a date. */
export function fileTimeToDate(low: number, high: number): Date {
  return new Date((high * 0x1_0000_0000 + low) / 10_000 - FILETIME_EPOCH_OFFSET);
}

/** `date` as a `FILETIME`'s two 32-bit halves; the caller has checked it is in range. */
export function dateToFileTime(date: Date): { readonly low: number; readonly high: number } {
  const ticks = BigInt(date.getTime() + FILETIME_EPOCH_OFFSET) * 10_000n;
  return { low: Number(ticks & 0xffffffffn), high: Number(ticks >> 32n) };
}
