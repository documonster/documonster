/**
 * Which of the two containers a package is.
 *
 * A leaf on purpose, and the reason is the same one that put `core/unsupported.ts` beside it: the
 * answer is needed **synchronously** — `detectFormat` is not async and cannot be, because the
 * canonical `read`/`toBuffer` decide the format before they do anything else — while the reader
 * that acts on the answer is loaded on demand. Asking `xlsb/read/package.ts` for it, which is where
 * this lived, meant a static import of the whole XLSB reader from `core/workbook-format.ts`: every
 * consumer of `Workbook.read` paid for the binary reader in order to find out it was not needed,
 * and the `await import()` the streaming reader uses for the same modules could never take effect.
 */

import { ArchiveLimitExceededError } from "@archive/core/errors";
import { ZipParser } from "@archive/unzip/zip-parser";
import { containerLimitError } from "@excel/utils/container-errors";
import { MAIN_CONTENT_TYPE } from "@excel/utils/conventional-part-names";

/**
 * The workbook part that distinguishes the containers.
 *
 * XLSB stores the workbook as BIFF12 records in `xl/workbook.bin`; XLSX stores it as XML in
 * `xl/workbook.xml`. Everything else about the two packages — the ZIP, the content types, the
 * relationship graph — is the same shape, which is why presence of this part is the test.
 */
export const XLSB_WORKBOOK_PART = "xl/workbook.bin";

/**
 * Whether these bytes are an XLSB package.
 *
 * Reads the ZIP central directory, so it is O(entries) rather than O(bytes), and answers `false` for anything it cannot
 * parse — a caller that wants a diagnosis gets a better one from the loader that then tries to read the file than from
 * a sniffer that declined to. Part names compare case-insensitively.
 *
 * **A package may name its main part anything**, so one with neither `xl/workbook.bin` nor `xl/workbook.xml` is asked
 * what its content types declare: only then is a part read, and only `[Content_Types].xml`.
 *
 * `limits` are the read's own bounds, applied here because this is the first walk of the directory and, for
 * `[Content_Types].xml`, the first inflation: checked only by the loader afterwards, the records `maxEntries` exists to
 * keep from being allocated already had been, and a part past `maxEntrySize` had been inflated. A package past either
 * is the read's `ExcelLimitExceededError`, not "not XLSB".
 */
export function isXlsbPackage(
  bytes: Uint8Array,
  limits: { readonly maxEntries?: number; readonly maxEntrySize?: number } = {}
): boolean {
  try {
    const parser = new ZipParser(bytes, limits);
    const paths = parser.getEntries().map(entry => entry.path);
    const lower = paths.map(path => path.replace(/^\//, "").toLowerCase());
    if (lower.includes(XLSB_WORKBOOK_PART)) {
      return true;
    }
    if (lower.includes("xl/workbook.xml")) {
      return false;
    }
    const contentTypes = paths[lower.indexOf("[content_types].xml")];
    const data = contentTypes === undefined ? null : parser.extractSync(contentTypes);
    // Every declared content type, by its attribute: one of them is a binary workbook's main part only in an XLSB.
    const declared = new TextDecoder()
      .decode(data ?? new Uint8Array(0))
      .matchAll(/\bContentType\s*=\s*(["'])(.*?)\1/g);
    return [...declared].some(match => MAIN_CONTENT_TYPE.xlsb.test(match[2]!));
  } catch (error) {
    if (error instanceof ArchiveLimitExceededError) {
      throw containerLimitError(error);
    }
    return false;
  }
}
