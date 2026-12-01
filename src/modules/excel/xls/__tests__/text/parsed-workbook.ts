import { adoptWorkbookContents } from "@excel/core/model-load";
import type { WorkbookData } from "@excel/core/workbook-core";
import { createWorkbook } from "@excel/core/workbook.browser";

/** A text reader's `{ workbook, diagnostics }`, committed to a workbook of the caller's as `Workbook.read` commits it. */
export function loaded<D>(parsed: { readonly workbook: WorkbookData; readonly diagnostics: D }): {
  workbook: WorkbookData;
  diagnostics: D;
} {
  const workbook = createWorkbook();
  adoptWorkbookContents(workbook, parsed.workbook);
  return { workbook, diagnostics: parsed.diagnostics };
}
