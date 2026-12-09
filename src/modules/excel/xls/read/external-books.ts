/**
 * Other workbooks a `.xls` refers to, as the model's external links: where each one is, its sheets, and the values the
 * file keeps of the cells its formulas read ([MS-XLS] 2.4.271 `SupBook`, 2.4.351 `XCT`, 2.4.65 `CRN`; BIFF5's
 * `ExternSheet`, `XCT` and `CRN`, which the same records spell with byte strings).
 *
 * BIFF8 names each book once, in the globals, its `XCT`/`CRN` records after its `SupBook`. BIFF5 names it in every
 * substream that refers to it, one `ExternSheet` record a sheet, each sheet's cached cells after its record; the same
 * book is collected once, by its path, whichever substream names it.
 */

import type { ExternalLinkCachedSheet, ExternalLinkModel } from "@excel/core/workbook-model";
import { encodeCell } from "@excel/utils/address";
import type { BiffCursor, BiffStrings } from "@excel/xls/biff/reader";

/** An external book as the reader collects it. */
export interface XlsExternalBook {
  /** One-based, in the order the file names the books: the `[n]` its formulas show. */
  readonly ordinal: number;
  /** The book's path, decoded, as Excel shows it (`dir\Book.xls`). */
  readonly path: string;
  readonly sheetNames: string[];
  /** Cached values by sheet name, then by address. */
  readonly cached: Map<string, ExternalLinkCachedSheet>;
}

/** The workbook's external books, by the key {@link externalBook} files them under. */
export type XlsExternalBooks = Map<string, XlsExternalBook>;

/**
 * The book `key` names, added at `path` in the order books are first met. BIFF5 keys a book by its path, which every
 * substream repeats; BIFF8 by its `SupBook`, each of which is a book.
 */
export function externalBook(books: XlsExternalBooks, key: string, path: string): XlsExternalBook {
  let book = books.get(key);
  if (book === undefined) {
    book = { ordinal: books.size + 1, path, sheetNames: [], cached: new Map() };
    books.set(key, book);
  }
  return book;
}

/** The cached cells of the book's sheet `name`, which `CRN` records fill in: made when the first one arrives. */
export function cachedSheet(book: XlsExternalBook, name: string): ExternalLinkCachedSheet {
  let cells = book.cached.get(name);
  if (cells === undefined) {
    cells = {};
    book.cached.set(name, cells);
  }
  return cells;
}

/** The book's sheet called `name`, added to its list if it is not there yet. */
export function externalSheet(book: XlsExternalBook, name: string): number {
  const index = book.sheetNames.indexOf(name);
  return index >= 0 ? index : book.sheetNames.push(name) - 1;
}

/**
 * Excel's encoded path ([MS-XLS] 2.5.277 `VirtualPath`, which BIFF5 shares): control characters standing for a drive,
 * a separator, a parent directory or a counted raw part, the rest literal. Read as a Windows path, which is how Excel
 * shows one. Text not starting with `\u0001` is not encoded and is returned as it is.
 */
export function decodeVirtualPath(text: string): string {
  if (text.charCodeAt(0) !== 0x01) {
    return text;
  }
  const encoded = text.slice(1);
  let path = "";
  for (let index = 0; index < encoded.length; index++) {
    const code = encoded.charCodeAt(index);
    switch (code) {
      case 0x01: {
        // A drive letter, or `@` for a UNC path.
        const drive = encoded[++index];
        path += drive === "@" ? "\\\\" : drive === undefined ? "" : `${drive}:\\`;
        break;
      }
      case 0x02:
      case 0x03:
        path += "\\";
        break;
      case 0x04:
        path += "..\\";
        break;
      case 0x05: {
        // A raw part, its length in the next character.
        const length = encoded.charCodeAt(++index);
        path += encoded.slice(index + 1, index + 1 + length);
        index += length;
        break;
      }
      case 0x06:
      case 0x07:
      case 0x08:
        // Excel's startup, alternate startup and library folders, which no path can name here.
        break;
      default:
        path += encoded[index];
    }
  }
  return path;
}

/**
 * A book's path as the relationship target an XLSX names it by, as Excel 16 writes one when it saves the `.xls` as
 * XLSX: a relative path with `/` and its characters percent-encoded (`dir/ext%20book.xlsx`), an absolute one as a
 * `file:///` URL kept in Windows form, a URL as it is.
 */
export function externalLinkTarget(path: string): string {
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(path)) {
    return path;
  }
  if (/^[a-z]:\\/i.test(path) || path.startsWith("\\\\")) {
    return `file:///${path}`;
  }
  return encodeURI(path.replaceAll("\\", "/"));
}

/**
 * A `CRN` record: one row of cells, `colLast` and `colFirst` (one byte each), the row, then a value a cell — a
 * number, a string, a boolean, an error, or nothing (`SerAr`, [MS-XLS] 2.5.192).
 */
export function readCrn(
  cursor: BiffCursor,
  strings: BiffStrings,
  into: ExternalLinkCachedSheet
): void {
  const last = cursor.u8();
  const first = cursor.u8();
  const row = cursor.u16();
  for (let col = first; col <= last && cursor.remaining() > 0; col++) {
    const type = cursor.u8();
    const address = encodeCell({ r: row, c: col });
    switch (type) {
      case 0x01:
        into[address] = cursor.f64();
        break;
      case 0x02:
        into[address] = strings.counted(cursor, strings.version === 8 ? 2 : 1);
        break;
      case 0x04:
        into[address] = cursor.u8() !== 0;
        cursor.skip(7);
        break;
      case 0x10: {
        const error = ERRORS.get(cursor.u8());
        cursor.skip(7);
        if (error !== undefined) {
          into[address] = error;
        }
        break;
      }
      default:
        // `SerNil`: an empty cell, eight unused bytes.
        cursor.skip(Math.min(8, cursor.remaining()));
        break;
    }
  }
}

/** `BErr` codes ([MS-XLS] 2.5.10), which a cached value keeps as their literal, as the XLSX reader does. */
const ERRORS: ReadonlyMap<number, string> = new Map([
  [0x00, "#NULL!"],
  [0x07, "#DIV/0!"],
  [0x0f, "#VALUE!"],
  [0x17, "#REF!"],
  [0x1d, "#NAME?"],
  [0x24, "#NUM!"],
  [0x2a, "#N/A"],
  [0x2b, "#GETTING_DATA"]
]);

/** The model's external links for the books, in their order. */
export function externalLinkModels(books: XlsExternalBooks): ExternalLinkModel[] {
  return [...books.values()]
    .sort((left, right) => left.ordinal - right.ordinal)
    .map(book => ({
      index: book.ordinal,
      target: externalLinkTarget(book.path),
      targetMode: "External",
      sheetNames: [...book.sheetNames],
      // Present when empty, as the XLSX reader gives it.
      cachedValues: Object.fromEntries(book.cached)
    }));
}
