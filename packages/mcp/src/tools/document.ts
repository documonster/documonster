/**
 * Shared document helpers for the Word / PDF tools.
 *
 * Concentrates three things the document tools must not each re-derive: which
 * format a path denotes, the awkward corners of the underlying API that were
 * verified empirically, and paginating long text so a tool result never blows
 * the caller's context.
 */

import path from "node:path";

import { ExcelUnsupportedFeatureError, Workbook } from "documonster/excel";
import type { WorkbookFormat } from "documonster/excel";

import { toolError } from "../errors.js";

/**
 * Document formats the tools can name.
 *
 * Kept separate from `doc_inspect`'s content sniffing: that answers "what is
 * this file really", while this answers "what has the caller asked for", which
 * for a write target is a question about the extension alone.
 */
export type DocFormat =
  | "docx"
  | "pdf"
  | "md"
  | "html"
  | "txt"
  | "xlsx"
  | "xlsb"
  | "xls"
  | "csv"
  | "odt"
  | "mermaid";

const EXTENSION_FORMATS: Readonly<Record<string, DocFormat>> = {
  ".docx": "docx",
  ".docm": "docx",
  ".pdf": "pdf",
  ".md": "md",
  ".markdown": "md",
  ".html": "html",
  ".htm": "html",
  ".txt": "txt",
  ".xlsx": "xlsx",
  ".xlsm": "xlsx",
  // A distinct format rather than an alias for `xlsx`, because the *writer* needs to be told which
  // container to produce — `Workbook.writeFile` defaults to XLSX and would happily put an XLSX package
  // behind an `.xlsb` name. Reading needs no such hint: `Workbook.readFile` detects the container.
  ".xlsb": "xlsb",
  // Excel 97–2003, for the same reason: written as BIFF8. Read from BIFF8, Excel 5.0/95's BIFF5, an HTML table
  // export or an Excel 2003 XML spreadsheet, whichever the content is.
  ".xls": "xls",
  ".csv": "csv",
  ".odt": "odt",
  // Recognised so the document tools can *route* a diagram source rather than
  // reject it as an unknown extension. `doc_read` shows its text; nothing
  // converts to or from it, and the errors that say so name `diagram_render`.
  ".mmd": "mermaid",
  ".mermaid": "mermaid"
};

/** Format implied by a path's extension, or `undefined` when unrecognised. */
function formatFromPath(filePath: string): DocFormat | undefined {
  return EXTENSION_FORMATS[path.extname(filePath).toLowerCase()];
}

/**
 * Format implied by a path, or a tool error naming what is supported.
 *
 * Listing the accepted extensions in the error matters: a model that guessed
 * `.doc` can correct itself in one step instead of retrying variations.
 */
export function requireFormat(filePath: string, field: string): DocFormat {
  const format = formatFromPath(filePath);
  if (format === undefined) {
    throw toolError.invalidInput(
      `cannot tell the format of ${field} from its extension: ${JSON.stringify(filePath)}`,
      `Use one of: ${Object.keys(EXTENSION_FORMATS).join(", ")}`
    );
  }
  return format;
}

/**
 * The workbook container a write target names.
 *
 * Every workbook writer goes through this rather than defaulting to XLSX, because `Workbook.writeFile`
 * would put whatever it was told behind any name — XLSX bytes under `.xls` or `.xlsb` open with a warning
 * at best, and nothing here would have reported it. A path naming no workbook format is refused.
 */
export function requireWorkbookFormat(filePath: string, field: string): WorkbookFormat {
  const format = requireFormat(filePath, field);
  if (format === "xlsx" || format === "xlsb" || format === "xls") {
    return format;
  }
  throw toolError.invalidInput(
    `${field} must name a workbook (.xlsx, .xlsb or .xls), got ${JSON.stringify(filePath)}`,
    "The extension chooses the container: .xlsx, .xlsb, or .xls for Excel 97–2003."
  );
}

/** What a workbook write in `format` drops, as the writer itself reports it; nothing for XLSX. */
export async function workbookWriteLosses(
  workbook: Workbook.Handle,
  format: WorkbookFormat
): Promise<string[]> {
  if (format === "xlsx") {
    return [];
  }
  try {
    await Workbook.toBuffer(workbook, { format });
    return [];
  } catch (cause) {
    return cause instanceof ExcelUnsupportedFeatureError ? [...cause.items] : [];
  }
}

/** The name a workbook container goes by in a tool's report. */
export function describeWorkbookFormat(format: WorkbookFormat): string {
  return format === "xls" ? "Excel 97–2003 (.xls)" : format.toUpperCase();
}

/**
 * Reject macro-enabled extensions for newly generated output.
 *
 * The writer produces ordinary DOCX/XLSX content. Naming that package `.docm`
 * or `.xlsm` does not make it macro-enabled; worse, rewriting an existing macro
 * file through a path that cannot prove VBA preservation risks silent macro
 * loss. Read operations may still inspect such files.
 */
export function assertNonMacroOutput(filePath: string): void {
  const extension = path.extname(filePath).toLowerCase();
  if (extension === ".docm" || extension === ".xlsm") {
    throw toolError.unsupported(
      `cannot write ${extension} output safely`,
      `Use ${extension === ".docm" ? ".docx" : ".xlsx"}. A normal OOXML package with a macro-enabled extension is invalid, and this tool does not create or verify a VBA project.`
    );
  }
}

/** A slice of a long text, with enough metadata for the caller to continue. */
export interface TextWindow {
  readonly text: string;
  readonly startLine: number;
  readonly endLine: number;
  readonly totalLines: number;
  readonly truncated: boolean;
}

/**
 * Take a line-bounded window of text.
 *
 * Line-based rather than character-based so the cursor a caller passes back is
 * stable and meaningful: "continue from line 240" survives, whereas a character
 * offset into re-extracted text does not.
 */
export function takeLines(text: string, startLine: number, maxLines: number): TextWindow {
  const lines = text.split("\n");
  const from = Math.max(1, startLine);
  const to = Math.min(lines.length, from + maxLines - 1);

  return {
    text: lines.slice(from - 1, to).join("\n"),
    startLine: from,
    endLine: to,
    totalLines: lines.length,
    truncated: to < lines.length
  };
}

/**
 * Render the standard "here is what I left out" footer.
 *
 * Always emitted when content was cut, because a model given a silent partial
 * read will reason over it as though it were complete.
 */
export function continuationNote(window: TextWindow, cursorField = "startLine"): string[] {
  if (!window.truncated) {
    return [];
  }
  return [
    `- **${window.totalLines - window.endLine} more line(s) not shown.** Continue with \`${cursorField}: ${window.endLine + 1}\`.`
  ];
}

/**
 * Normalize a page selection into 1-based page numbers.
 *
 * Accepts `[1,2,5]` or `"1-3,7"`, because a model reaches for both.
 */
export function parsePages(pages: readonly number[] | string | undefined): number[] | undefined {
  if (pages === undefined) {
    return undefined;
  }
  if (typeof pages !== "string") {
    if (pages.length > MAX_SELECTABLE_PAGES) {
      throw toolError.invalidInput(
        `page selection lists ${pages.length} pages, over the ${MAX_SELECTABLE_PAGES} limit`
      );
    }
    // An empty array is rejected rather than read as "no pages": every caller
    // treats `undefined` as "all pages", so `[]` can only be a mistake, and
    // silently selecting nothing makes a tool report that it stamped 0 pages
    // and call that success.
    if (pages.length === 0) {
      throw toolError.invalidInput(
        "the page selection is empty",
        "Omit `pages` entirely to mean every page."
      );
    }
    return pages.map(page => assertPage(page));
  }

  const out: number[] = [];
  for (const part of pages.split(",")) {
    const trimmed = part.trim();
    if (trimmed.length === 0) {
      continue;
    }
    const dash = trimmed.indexOf("-");
    if (dash > 0) {
      const from = assertPage(Number(trimmed.slice(0, dash)));
      const to = assertPage(Number(trimmed.slice(dash + 1)));
      if (to < from) {
        throw toolError.invalidInput(`page range ${JSON.stringify(trimmed)} runs backwards`);
      }
      // Bound the span before expanding it: "1-1000000000" would otherwise
      // allocate a billion entries before any page-count check could reject it.
      if (
        to - from + 1 > MAX_SELECTABLE_PAGES ||
        out.length + (to - from + 1) > MAX_SELECTABLE_PAGES
      ) {
        throw toolError.invalidInput(
          `page selection ${JSON.stringify(trimmed)} covers more than ${MAX_SELECTABLE_PAGES} pages`,
          "Name a narrower range; no document here has that many pages."
        );
      }
      for (let page = from; page <= to; page += 1) {
        out.push(page);
      }
    } else {
      out.push(assertPage(Number(trimmed)));
    }
  }

  if (out.length === 0) {
    throw toolError.invalidInput(
      `could not parse ${JSON.stringify(pages)} as pages`,
      'Use a list like [1,2,5] or a string like "1-3,7".'
    );
  }
  return out;
}

function assertPage(value: number): number {
  if (!Number.isInteger(value) || value < 1) {
    throw toolError.invalidInput(`${value} is not a 1-based page number`);
  }
  return value;
}

/**
 * How `out` relates to `original` — read off the output, because that is the only
 * reliable way to know:
 *
 * - `"unchanged"`: byte-identical — nothing was saved over the original;
 * - `"appended"`: `original` followed by an incremental update;
 * - `"rewritten"`: anything else — the file was rebuilt.
 *
 * Asked of the input instead ("does it have a `trailer`?"), the answer was wrong for
 * every cross-reference-stream file: the editor appends an xref-stream section to
 * those, so tools reported a rebuild, and a broken signature, for a file whose
 * signed bytes were untouched. The editor may also fall back to a rewrite for reasons
 * no byte sniff can see (recovered cross-reference data, an inline page), so the
 * question can only be answered after the save.
 */
export function saveKind(
  original: Uint8Array,
  out: Uint8Array
): "unchanged" | "appended" | "rewritten" {
  if (out.length < original.length) {
    return "rewritten";
  }
  for (let i = 0; i < original.length; i++) {
    if (out[i] !== original[i]) {
      return "rewritten";
    }
  }
  return out.length === original.length ? "unchanged" : "appended";
}

/** Cap on how many pages a selector may name, before it is expanded. */
export const MAX_SELECTABLE_PAGES = 10_000;
