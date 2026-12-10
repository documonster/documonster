/**
 * The workbook globals substream ([MS-XLS] 2.1.7.20.1): everything a sheet's records index into — formatting, the
 * shared-string table, the sheet list, the reference tables a 3D formula token points at, and the defined names.
 *
 * BIFF5 (Excel 5.0/95) is read here too. Its globals hold the same records with byte strings in the workbook's code page
 * and an `XF` of its own layout, and lack what Excel 97 added — the shared-string table, `SupBook`, drawings. Its
 * references are a table per substream rather than one for the workbook (`biff5-extern-sheets.ts`).
 */

import { XlsParseError } from "@excel/errors";
import {
  createBookSettings,
  readGlobalsSetting,
  type XlsBookSettings
} from "@excel/xls/biff/book-settings";
import { BUILT_IN_NAMES } from "@excel/xls/biff/built-in-names";
import { codePageText, type CodePageText } from "@excel/xls/biff/code-page";
import { BIFF5_DEFAULT_PALETTE } from "@excel/xls/biff/palette";
import {
  BIFF8_STRINGS,
  BiffCursor,
  biff5Strings,
  type BiffRecord,
  type BiffString,
  type BiffStrings,
  readSharedStringTable,
  readXlUnicodeString,
  readXlUnicodeStringNoCch
} from "@excel/xls/biff/reader";
import { BIFF5_VERSION, BIFF8_VERSION, BiffId, BofType } from "@excel/xls/biff/record-ids";
import { readTheme } from "@excel/xls/biff/theme";
import type { XlsExternSheet, XlsSupBook } from "@excel/xls/formula/ptg-decode";
import {
  biff5References,
  readBiff5ExternSheet,
  type Biff5ExternTable
} from "@excel/xls/read/biff5-extern-sheets";
import { headerFooterPictureBody, headerFooterPictureKind } from "@excel/xls/read/drawing";
import {
  cachedSheet,
  decodeVirtualPath,
  externalBook,
  externalSheet,
  readCrn,
  type XlsExternalBook,
  type XlsExternalBooks
} from "@excel/xls/read/external-books";
import {
  readXlsFont,
  readXlsPalette,
  readXlsStyle,
  readXfExtension,
  readXlsXf,
  readXlsXfBiff5,
  type XlsFont,
  type XlsStyleRecord,
  type XlsXf,
  type XlsXfExtension
} from "@excel/xls/read/styles";
import { concatUint8Arrays } from "@utils/binary";

/** A sheet as `BoundSheet8` declares it. */
export interface XlsSheetEntry {
  readonly name: string;
  /** Stream offset of the sheet's `BOF`. */
  readonly offset: number;
  readonly state: "visible" | "hidden" | "veryHidden";
  readonly kind: "worksheet" | "macro" | "chart" | "vbModule";
}

/** A `Lbl` record, its formula not yet decoded. */
export interface XlsRawName {
  readonly name: string;
  readonly hidden: boolean;
  readonly builtIn: boolean;
  /** Zero-based sheet of a sheet-scoped name. */
  readonly sheetIndex?: number;
  /** A function or command macro name (`fFunc` / `fProc`), which defines a macro rather than a value. */
  readonly macro: boolean;
  readonly rgce: Uint8Array;
  readonly extra: Uint8Array;
}

/** What the globals substream holds. */
export interface XlsGlobals {
  /** The BIFF version, from the first `BOF`: 8 for Excel 97 and later, 5 for Excel 5.0 and 95. */
  readonly version: 5 | 8;
  /** How the workbook's strings are spelt. */
  readonly strings: BiffStrings;
  /** BIFF5 only: the code page its strings are in. */
  readonly text?: CodePageText;
  /**
   * The external workbooks the file names, numbered as its formulas show them, with the values it keeps of their cells.
   * BIFF5's are filled in further by each sheet's own references.
   */
  readonly externalBooks: XlsExternalBooks;
  readonly date1904: boolean;
  /** The workbook settings the globals' records state; the sheets' calculation records add to them. */
  readonly settings: XlsBookSettings;
  readonly codePage?: number;
  readonly fonts: readonly XlsFont[];
  readonly formats: ReadonlyMap<number, string>;
  readonly xfs: readonly XlsXf[];
  readonly styles: readonly XlsStyleRecord[];
  /** The `Palette` record's colours; for BIFF5, its default palette when the record is absent. */
  readonly palette?: readonly string[];
  readonly sheets: readonly XlsSheetEntry[];
  readonly sharedStrings: readonly BiffString[];
  /** BIFF8's workbook-wide table; BIFF5's is the globals' own, which the defined names refer through. */
  readonly externSheets: readonly XlsExternSheet[];
  readonly supBooks: readonly XlsSupBook[];
  readonly names: readonly XlsRawName[];
  /** The `FilePass` payload of an encrypted workbook. */
  readonly filePass?: Uint8Array;
  /** Whether the structure is protected (`Protect` in the globals). */
  readonly structureLocked: boolean;
  /** Whether the window arrangement is protected (`WinProtect`). */
  readonly windowsLocked: boolean;
  /** The workbook's protection password verifier (`Password`), or 0 when it has none. */
  readonly passwordHash: number;
  /** The first `Window1`: the workbook window, its active and first visible tab. */
  readonly window?: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
    readonly hidden: boolean;
    readonly activeTab: number;
    readonly firstSheet: number;
  };
  /** The `MsoDrawingGroup` records' OfficeArt stream, joined: the pictures the sheets' drawings show. */
  readonly drawingGroup?: Uint8Array;
  /** The `HFPicture` drawing group, joined: the BLIP store of the headers' and footers' pictures. */
  readonly headerFooterGroup?: Uint8Array;
  /** The workbook theme's `theme1.xml`, from the `Theme` record: what the `XFExt` and `CFEx` theme colours name. */
  readonly theme?: string;
  /** `XFExt` properties by XF index. */
  readonly xfExtensions: ReadonlyMap<number, readonly XlsXfExtension[]>;
  /** Things the globals carried that the model cannot hold. */
  readonly lost: readonly string[];
}

/** `SupBook.cch` values that mark the two special books ([MS-XLS] 2.4.271). */
const SELF_REFERENCE = 0x0401;
const ADD_IN_REFERENCE = 0x3a01;

/**
 * Read the globals substream: the records from the first `BOF` to its `EOF`.
 *
 * `records` must start at the stream's first record. An encrypted workbook's `FilePass` is returned and nothing after
 * it is read, since it is ciphertext until the stream is decrypted.
 *
 * @throws {XlsParseError} when the stream does not open with a BIFF8 or BIFF5 globals `BOF`.
 */
export function readGlobals(records: Iterator<BiffRecord>, where: string): XlsGlobals {
  const first = records.next();
  if (first.done === true || first.value.id !== BiffId.Bof) {
    throw new XlsParseError(where, "the workbook stream does not start with a BOF record");
  }
  const bof = BiffCursor.of(first.value.fragments[0], where);
  const vers = bof.u16();
  const type = bof.u16();
  if ((vers !== BIFF8_VERSION && vers !== BIFF5_VERSION) || type !== BofType.Globals) {
    throw new XlsParseError(
      where,
      `the first substream is BIFF version 0x${vers.toString(16)}, type 0x${type.toString(16)} — ` +
        "not a BIFF8 or BIFF5 workbook globals substream"
    );
  }
  const version = vers === BIFF8_VERSION ? 8 : 5;
  /** BIFF5's code page, which `CodePage` sets before any string; Windows-1252 until it does, as Excel assumes. */
  let text = version === 5 ? codePageText(1252) : undefined;
  let strings = text === undefined ? BIFF8_STRINGS : biff5Strings(text);
  const biff5Table: Biff5ExternTable = [];
  /** Each BIFF5 name's `ixals`: the globals' `ExternSheet` entry of the sheet it is scoped to, 0 for the workbook. */
  const biff5NameScopes: number[] = [];

  let date1904 = false;
  const settings = createBookSettings();
  let codePage: number | undefined;
  const fonts: XlsFont[] = [];
  const formats = new Map<number, string>();
  const xfs: XlsXf[] = [];
  const styles: XlsStyleRecord[] = [];
  let palette: string[] | undefined;
  const sheets: XlsSheetEntry[] = [];
  let sharedStrings: BiffString[] = [];
  let externSheets: XlsExternSheet[] = [];
  const supBooks: {
    kind: XlsSupBook["kind"];
    path?: string;
    sheetNames?: string[];
    externNames: string[];
  }[] = [];
  const names: XlsRawName[] = [];
  const externalBooks: XlsExternalBooks = new Map();
  /** The book the next `XCT` refers to: BIFF8's last `SupBook`, BIFF5's last `ExternSheet`. */
  let cacheBook: XlsExternalBook | undefined;
  /** BIFF5: the sheet of the last `ExternSheet`, which its `XCT` caches. */
  let cacheSheet: string | undefined;
  /** The sheet `CRN` records fill in, named by the last `XCT`. */
  let cacheTarget: { book: XlsExternalBook; sheet: string } | undefined;
  const lost: string[] = [];
  let structureLocked = false;
  let windowsLocked = false;
  let passwordHash = 0;
  const drawingGroup: Uint8Array[] = [];
  const headerFooterGroup: Uint8Array[] = [];
  /** What the last `HFPicture` held, which one continuing it may leave unsaid. */
  let previousHeaderFooterPicture: "drawing" | "group" | undefined;
  let filePass: Uint8Array | undefined;
  let window: XlsGlobals["window"];
  const xfExtensions = new Map<number, XlsXfExtension[]>();
  let gradientFills = 0;
  /** The `Theme` record and its `ContinueFrt`s. */
  let themePayloads: Uint8Array[] | undefined;
  /** The record the current `ContinueFrt` continues: a `Theme`, or a `ContinueFrt` of one. */
  let previousId = -1;

  for (let next = records.next(); next.done !== true; next = records.next()) {
    const record = next.value;
    const context = `${where} record 0x${record.id.toString(16).padStart(4, "0")} at ${record.offset}`;
    const cursor = new BiffCursor(record.fragments, context);
    switch (record.id) {
      case BiffId.Eof:
        return finish();
      case BiffId.FilePass:
        filePass = record.fragments[0];
        return finish();
      case BiffId.Window1: {
        if (window !== undefined) {
          break;
        }
        const x = cursor.i16();
        const y = cursor.i16();
        const width = cursor.u16();
        const height = cursor.u16();
        const flags = cursor.u16();
        window = {
          x,
          y,
          width,
          height,
          hidden: (flags & 0x01) !== 0,
          activeTab: cursor.u16(),
          firstSheet: cursor.u16()
        };
        break;
      }
      case BiffId.Date1904:
        date1904 = cursor.u16() === 1;
        break;
      case BiffId.Backup:
      case BiffId.HideObj:
      case BiffId.RefreshAll:
      case BiffId.BookBool:
      case BiffId.Precision:
      case BiffId.CodeName:
      case BiffId.BookExt:
      case BiffId.CompressPictures:
      case BiffId.Compat12:
      case BiffId.ForceFullCalculation:
      case BiffId.MTRSettings:
        // `CodeName` is BIFF8's, and its string BIFF8's spelling.
        if (version === 8 || record.id !== BiffId.CodeName) {
          readGlobalsSetting(record.id, cursor, settings);
        }
        break;
      case BiffId.CodePage:
        codePage = cursor.u16();
        if (version === 5) {
          text = codePageText(codePage);
          strings = biff5Strings(text);
        }
        break;
      case BiffId.Font:
        fonts.push(readXlsFont(cursor, strings));
        break;
      case BiffId.Format: {
        const id = cursor.u16();
        formats.set(id, strings.counted(cursor, version === 8 ? 2 : 1));
        break;
      }
      case BiffId.XF:
        xfs.push(version === 8 ? readXlsXf(cursor) : readXlsXfBiff5(cursor));
        break;
      case BiffId.Style:
        styles.push(readXlsStyle(cursor, strings));
        break;
      case BiffId.StyleExt: {
        // Excel 2007+'s extension of the `Style` record before it ([MS-XLS] 2.4.270): the style's real name, which
        // a built-in style past the ten BIFF8 knows has no other source, and whether it is built in at all — Excel
        // for Mac writes every built-in style as a user-defined `Style` and says so only here (`fBuiltIn`).
        const previous = styles.at(-1);
        cursor.skip(12);
        const flags = cursor.u8();
        cursor.u8(); // iCategory
        const builtinId = cursor.u8();
        cursor.u8(); // iLevel
        const name = cursor.chars(cursor.u16(), true);
        if (previous !== undefined) {
          styles[styles.length - 1] = {
            ...previous,
            ...(name === "" ? {} : { name }),
            ...((flags & 0x01) !== 0 && previous.builtinId === undefined ? { builtinId } : {})
          };
        }
        break;
      }
      case BiffId.XFExt: {
        const { xf, extensions } = readXfExtension(cursor);
        xfExtensions.set(xf, extensions);
        if (extensions.some(extension => extension.kind === "gradient")) {
          gradientFills++;
        }
        break;
      }
      case BiffId.Palette:
        palette = readXlsPalette(cursor);
        break;
      case BiffId.BoundSheet8: {
        const offset = cursor.u32();
        const state = cursor.u8() & 0x03;
        const kind = cursor.u8();
        const name = strings.counted(cursor, 1);
        sheets.push({
          name,
          offset,
          state: state === 1 ? "hidden" : state === 2 ? "veryHidden" : "visible",
          kind: kind === 2 ? "chart" : kind === 1 ? "macro" : kind === 6 ? "vbModule" : "worksheet"
        });
        break;
      }
      case BiffId.SST:
        sharedStrings = readSharedStringTable(record, context);
        break;
      case BiffId.SupBook: {
        const count = cursor.u16();
        const pathLength = cursor.u16();
        if (pathLength === SELF_REFERENCE) {
          supBooks.push({ kind: "self", externNames: [] });
        } else if (pathLength === ADD_IN_REFERENCE) {
          supBooks.push({ kind: "addIn", externNames: [] });
        } else if (pathLength >= 1 && pathLength <= 0xff) {
          const path = readXlUnicodeStringNoCch(cursor, pathLength);
          const sheetNames: string[] = [];
          for (let index = 0; index < count && cursor.remaining() > 0; index++) {
            sheetNames.push(readXlUnicodeString(cursor, 2));
          }
          // A one-character path of 0x00 or 0x20 is an OLE or DDE link, not a workbook ([MS-XLS] 2.5.277).
          const kind = path === "\u0000" || path === " " ? "other" : "external";
          supBooks.push({ kind, path, sheetNames, externNames: [] });
          cacheBook = undefined;
          if (kind === "external") {
            // Each `SupBook` is a book of its own, numbered in order, as its formulas number it.
            cacheBook = externalBook(externalBooks, `${supBooks.length}`, decodeVirtualPath(path));
            for (const name of sheetNames) {
              externalSheet(cacheBook, name);
            }
          }
        } else {
          supBooks.push({ kind: "other", externNames: [] });
        }
        break;
      }
      case BiffId.XCT: {
        // BIFF8 names the sheet by its index in the book; BIFF5's is the `ExternSheet` before it.
        cursor.u16();
        const name =
          version === 8
            ? cacheBook?.sheetNames[cursor.remaining() >= 2 ? cursor.u16() : -1]
            : cacheSheet;
        cacheTarget = undefined;
        if (cacheBook !== undefined && name !== undefined) {
          externalSheet(cacheBook, name);
          cacheTarget = { book: cacheBook, sheet: name };
        }
        break;
      }
      case BiffId.CRN:
        if (cacheTarget !== undefined) {
          readCrn(cursor, strings, cachedSheet(cacheTarget.book, cacheTarget.sheet));
        }
        break;
      case BiffId.ExternName: {
        const names = version === 8 ? supBooks.at(-1)?.externNames : biff5Table.at(-1)?.names;
        if (names === undefined) {
          break;
        }
        cursor.u16();
        // Both the add-in form and the external-name form put four bytes before the name.
        cursor.skip(4);
        names.push(strings.counted(cursor, 1));
        break;
      }
      case BiffId.ExternSheet: {
        if (version === 5) {
          const sheet = readBiff5ExternSheet(cursor, text!);
          biff5Table.push({ sheet, names: [] });
          cacheBook =
            sheet.kind === "external"
              ? externalBook(externalBooks, sheet.book, sheet.book)
              : undefined;
          cacheSheet = sheet.kind === "external" ? sheet.sheet : undefined;
          break;
        }
        const count = cursor.u16();
        externSheets = [];
        for (let index = 0; index < count; index++) {
          externSheets.push({
            supBook: cursor.u16(),
            firstSheet: cursor.u16(),
            lastSheet: cursor.u16()
          });
        }
        break;
      }
      case BiffId.Lbl: {
        const name = readName(cursor, strings);
        names.push(name.name);
        biff5NameScopes.push(name.ixals);
        break;
      }
      case BiffId.Protect:
        structureLocked = cursor.u16() !== 0;
        break;
      case BiffId.WinProtect:
        windowsLocked = cursor.u16() !== 0;
        break;
      case BiffId.Password:
        passwordHash = cursor.u16();
        break;
      case BiffId.Theme:
        themePayloads = [...record.fragments];
        break;
      case BiffId.ContinueFrt:
        // The rest of a `Theme` too long for one record; a `ContinueFrt` after anything else is not read here.
        if (themePayloads !== undefined && previousId === BiffId.Theme) {
          themePayloads.push(...record.fragments);
        }
        break;
      case BiffId.MsoDrawingGroup:
        // One OfficeArt stream, cut into this record, its `Continue`s and any further `MsoDrawingGroup`s.
        drawingGroup.push(...record.fragments);
        break;
      case BiffId.HFPicture:
        // The headers' and footers' drawing group: their pictures' BLIP store, apart from the sheets' drawings'.
        {
          const kind = headerFooterPictureKind(record.fragments, previousHeaderFooterPicture);
          previousHeaderFooterPicture = kind;
          if (kind === "group") {
            headerFooterGroup.push(headerFooterPictureBody(record.fragments));
          }
        }
        break;
      case BiffId.SxStreamId:
        if (!lost.includes("workbook: pivot cache")) {
          lost.push("workbook: pivot cache");
        }
        break;
      default:
        break;
    }
    if (record.id !== BiffId.ContinueFrt) {
      previousId = record.id;
    }
  }
  throw new XlsParseError(where, "the workbook globals substream has no EOF record");

  function finish(): XlsGlobals {
    if (version === 5) {
      return finishBiff5();
    }
    let ordinal = 0;
    const books: XlsSupBook[] = supBooks.map(book =>
      book.kind === "external"
        ? {
            kind: "external",
            ordinal: ++ordinal,
            path: book.path ?? "",
            sheetNames: book.sheetNames ?? [],
            externNames: book.externNames
          }
        : { kind: book.kind as "self" | "addIn" | "other", externNames: book.externNames }
    );
    if (gradientFills > 0) {
      lost.push(`workbook: ${gradientFills} gradient fill(s), read as their pattern colours`);
    }
    const theme = themePayloads === undefined ? undefined : readTheme(themePayloads);
    if (theme?.kind === "theme" && theme.builtInVersion !== undefined) {
      // As Excel states it when it saves such a workbook as `.xlsx`; a theme from the package it does not state.
      settings.workbookPr.defaultThemeVersion = String(theme.builtInVersion);
    } else if (theme?.kind === "unreadable") {
      lost.push(`workbook: theme, which could not be read: ${theme.reason}`);
    }
    return {
      version,
      strings,
      externalBooks,
      date1904,
      settings,
      ...(codePage === undefined ? {} : { codePage }),
      fonts,
      formats,
      xfs,
      styles,
      ...(palette === undefined ? {} : { palette }),
      sheets,
      sharedStrings,
      externSheets,
      supBooks: books,
      names,
      ...(filePass === undefined ? {} : { filePass }),
      ...(window === undefined ? {} : { window }),
      xfExtensions,
      structureLocked,
      windowsLocked,
      passwordHash,
      ...(drawingGroup.length === 0 ? {} : { drawingGroup: concatUint8Arrays(drawingGroup) }),
      ...(headerFooterGroup.length === 0
        ? {}
        : { headerFooterGroup: concatUint8Arrays(headerFooterGroup) }),
      ...(theme?.kind === "theme" ? { theme: theme.xml } : {}),
      lost
    };
  }

  /**
   * BIFF5's globals: the defined names refer through the globals' own `ExternSheet` table, which is resolved here,
   * once `BoundSheet` — which follows the names in BIFF5 — has named the sheets. A name is scoped to the sheet its
   * `ixals` entry names, as xlrd and LibreOffice read it: BIFF5's `itab` does not say.
   */
  function finishBiff5(): XlsGlobals {
    const sheetNames = sheets.map(sheet => sheet.name);
    const references = biff5References(biff5Table, sheetNames, undefined, externalBooks);
    const scoped = names.map((name, index): XlsRawName => {
      const { sheetIndex: _itab, ...rest } = name;
      const xti = references.externSheets[biff5NameScopes[index]! - 1];
      return xti === undefined || xti.supBook !== 0 || xti.firstSheet >= sheetNames.length
        ? rest
        : { ...rest, sheetIndex: xti.firstSheet };
    });
    return {
      version: 5,
      strings,
      text: text!,
      externalBooks,
      date1904,
      settings,
      ...(codePage === undefined ? {} : { codePage }),
      fonts,
      formats,
      xfs,
      styles,
      palette: palette ?? BIFF5_DEFAULT_PALETTE,
      sheets,
      sharedStrings: [],
      externSheets: references.externSheets,
      supBooks: references.supBooks,
      names: scoped,
      ...(filePass === undefined ? {} : { filePass }),
      ...(window === undefined ? {} : { window }),
      xfExtensions,
      structureLocked,
      windowsLocked,
      passwordHash,
      lost
    };
  }
}

/**
 * A `Lbl` record ([MS-XLS] 2.4.150), with its `ixals` — the field BIFF8 reserves and BIFF5 scopes a name by. BIFF5's
 * has the same layout, its name bytes in the code page; its filter range is not marked built in, so is recognised by
 * name, as LibreOffice recognises it.
 */
function readName(cursor: BiffCursor, strings: BiffStrings): { name: XlsRawName; ixals: number } {
  const flags = cursor.u16();
  cursor.u8();
  const length = cursor.u8();
  const formulaLength = cursor.u16();
  const ixals = cursor.u16();
  const itab = cursor.u16();
  cursor.skip(4);
  const raw = strings.uncounted(cursor, length);
  const builtIn = (flags & 0x20) !== 0 || (strings.version === 5 && raw === BIFF5_FILTER_DATABASE);
  const name = !builtIn
    ? raw
    : raw === BIFF5_FILTER_DATABASE
      ? "_xlnm._FilterDatabase"
      : `_xlnm.${BUILT_IN_NAMES[raw.charCodeAt(0)] ?? raw}`;
  const rgce = cursor.bytes(Math.min(formulaLength, cursor.remaining()));
  const extra = cursor.bytes(cursor.remaining());
  return {
    name: {
      name,
      hidden: (flags & 0x01) !== 0,
      builtIn,
      macro: (flags & 0x02) !== 0 || (flags & 0x08) !== 0,
      ...(itab === 0 ? {} : { sheetIndex: itab - 1 }),
      rgce: new Uint8Array(rgce),
      extra: new Uint8Array(extra)
    },
    ixals
  };
}

/** The name BIFF5 gives an autofilter's range: plain text, where BIFF8 has the built-in name 0x0D. */
const BIFF5_FILTER_DATABASE = "_FilterDatabase";
