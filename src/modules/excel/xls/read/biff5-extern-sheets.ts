/**
 * BIFF5's references to sheets and workbooks: the `ExternSheet` and `ExternName` records a substream lists, as the
 * BIFF8 tables (`XlsExternSheet`, `XlsSupBook`) the formula decoder takes.
 *
 * BIFF8 keeps one table for the whole workbook — `SupBook` records and one `ExternSheet` of sheet pairs. BIFF5 has a
 * table per substream: the globals list the sheets their names refer to, and each worksheet lists the ones its own
 * formulas do, one `ExternSheet` record each, its `ExternName` records (an add-in's functions) after it. A token's
 * `ixals` is the one-based position of a record in its own substream's list.
 *
 * A record is a count and the text, whose first character says what it is: `\u0003` a sheet of this workbook by name,
 * `\u0002` the substream's own sheet, `\u0004` this workbook with no sheet (a defined name), `:` an add-in, `\u0001` an
 * encoded path to another workbook. A path Excel stores unencoded — `[Book.xls]Sheet1`, as Excel 16 writes one — is
 * read the same way. For a `\u0003` entry the count leaves out the marker, for the others it includes it, so the text
 * is read as the rest of the record rather than as the count says.
 */

import type { CodePageText } from "@excel/xls/biff/code-page";
import type { BiffCursor } from "@excel/xls/biff/reader";
import type { XlsExternSheet, XlsSupBook } from "@excel/xls/formula/ptg-decode";
import {
  decodeVirtualPath,
  externalBook,
  externalSheet,
  type XlsExternalBooks
} from "@excel/xls/read/external-books";
import { sheetNameKey } from "@utils/name-key";

/** One `ExternSheet` record of a BIFF5 substream. */
export type Biff5ExternSheet =
  | { readonly kind: "sheet"; readonly name: string }
  | { readonly kind: "current" }
  | { readonly kind: "workbook" }
  | { readonly kind: "addIn" }
  | { readonly kind: "external"; readonly book: string; readonly sheet?: string }
  /** A DDE or OLE link, or a form this reader does not know. */
  | { readonly kind: "other" };

/** A substream's `ExternSheet` records, each with the `ExternName` records after it. */
export type Biff5ExternTable = { sheet: Biff5ExternSheet; names: string[] }[];

/** Decode an `ExternSheet` record. */
export function readBiff5ExternSheet(cursor: BiffCursor, text: CodePageText): Biff5ExternSheet {
  const count = cursor.u8();
  const bytes = cursor.bytes(cursor.remaining());
  const marker = bytes[0];
  switch (marker) {
    case 0x01: {
      const location = splitBook(decodeVirtualPath(text.decode(bytes)));
      return location === undefined ? { kind: "other" } : { kind: "external", ...location };
    }
    case 0x02:
      return { kind: "current" };
    case 0x03:
      return { kind: "sheet", name: text.decode(bytes.subarray(1, 1 + count)) };
    case 0x04:
      return { kind: "workbook" };
    case 0x3a:
      if (bytes.length === 1) {
        return { kind: "addIn" };
      }
      break;
    default:
      break;
  }
  const location = splitBook(text.decode(bytes.subarray(0, Math.min(count, bytes.length))));
  return location === undefined ? { kind: "other" } : { kind: "external", ...location };
}

/** `dir\[Book.xls]Sheet` as the workbook and the sheet; `undefined` for text that names no workbook. */
function splitBook(text: string): { book: string; sheet?: string } | undefined {
  const open = text.lastIndexOf("[");
  const close = text.indexOf("]", open + 1);
  if (open < 0 || close < 0) {
    return text === "" || text === " " || text === "\u0000" ? undefined : { book: text };
  }
  const book = text.slice(0, open) + text.slice(open + 1, close);
  const sheet = text.slice(close + 1);
  return sheet === "" ? { book } : { book, sheet };
}

/** BIFF8's "no particular sheet" and "deleted sheet" values of an `XTI` field. */
const WORKBOOK_LEVEL = 0xfffe;
const NO_SUCH_SHEET = 0xffff;

/**
 * A substream's table as the formula decoder takes it: `externSheets[k - 1]` is the k-th `ExternSheet` record, and
 * `supBooks[0]` is this workbook, which a token's own sheet range refers to.
 *
 * @param current The substream's own sheet, which `\u0002` names; absent in the globals.
 * @param books The workbook's external books, numbered as they are first met — added to here.
 */
export function biff5References(
  table: Biff5ExternTable,
  sheetNames: readonly string[],
  current: number | undefined,
  books: XlsExternalBooks
): { externSheets: XlsExternSheet[]; supBooks: XlsSupBook[] } {
  const supBooks: XlsSupBook[] = [{ kind: "self", externNames: [] }];
  const externalBooks = new Map<string, { index: number; sheetNames: string[] }>();
  const sheetIndex = (name: string): number => {
    const exact = sheetNames.indexOf(name);
    if (exact >= 0) {
      return exact;
    }
    const key = sheetNameKey(name);
    const found = sheetNames.findIndex(candidate => sheetNameKey(candidate) === key);
    return found < 0 ? NO_SUCH_SHEET : found;
  };
  const externSheets = table.map(({ sheet, names }): XlsExternSheet => {
    switch (sheet.kind) {
      case "sheet": {
        const index = sheetIndex(sheet.name);
        return { supBook: 0, firstSheet: index, lastSheet: index };
      }
      case "current": {
        const index = current ?? WORKBOOK_LEVEL;
        return { supBook: 0, firstSheet: index, lastSheet: index };
      }
      case "workbook":
        return { supBook: 0, firstSheet: WORKBOOK_LEVEL, lastSheet: WORKBOOK_LEVEL };
      case "external": {
        // Numbered across the workbook, in the order the substreams first name a book; a sheet's index is local to
        // the substream's `SupBook`, as BIFF8's is to its own.
        const shared = externalBook(books, sheet.book, sheet.book);
        let book = externalBooks.get(sheet.book);
        if (book === undefined) {
          book = { index: supBooks.length, sheetNames: [] };
          externalBooks.set(sheet.book, book);
          supBooks.push({
            kind: "external",
            ordinal: shared.ordinal,
            path: sheet.book,
            sheetNames: book.sheetNames,
            externNames: names
          });
        }
        let index = WORKBOOK_LEVEL;
        if (sheet.sheet !== undefined) {
          externalSheet(shared, sheet.sheet);
          index = book.sheetNames.indexOf(sheet.sheet);
          if (index < 0) {
            index = book.sheetNames.push(sheet.sheet) - 1;
          }
        }
        return { supBook: book.index, firstSheet: index, lastSheet: index };
      }
      case "addIn":
      case "other":
        supBooks.push({ kind: sheet.kind, externNames: names });
        return {
          supBook: supBooks.length - 1,
          firstSheet: WORKBOOK_LEVEL,
          lastSheet: WORKBOOK_LEVEL
        };
    }
  });
  return { externSheets, supBooks };
}
