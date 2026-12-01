/**
 * The workbook globals substream ([MS-XLS] 2.1.7.20.1): everything a sheet's records index into — formatting, the
 * shared-string table, the sheet list, the reference tables a 3D formula token points at, and the defined names.
 */

import { XlsParseError } from "@excel/errors";
import { BUILT_IN_NAMES } from "@excel/xls/biff/built-in-names";
import {
  BiffCursor,
  type BiffRecord,
  type BiffString,
  readSharedStringTable,
  readXlUnicodeString,
  readXlUnicodeStringNoCch
} from "@excel/xls/biff/reader";
import { BIFF8_VERSION, BiffId, BofType } from "@excel/xls/biff/record-ids";
import type { XlsExternSheet, XlsSupBook } from "@excel/xls/formula/ptg-decode";
import {
  readXlsFont,
  readXlsPalette,
  readXlsStyle,
  readXfExtension,
  readXlsXf,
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
  readonly date1904: boolean;
  readonly codePage?: number;
  readonly fonts: readonly XlsFont[];
  readonly formats: ReadonlyMap<number, string>;
  readonly xfs: readonly XlsXf[];
  readonly styles: readonly XlsStyleRecord[];
  readonly palette?: readonly string[];
  readonly sheets: readonly XlsSheetEntry[];
  readonly sharedStrings: readonly BiffString[];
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
 * @throws {XlsParseError} when the stream does not open with a BIFF8 globals `BOF`.
 */
export function readGlobals(records: Iterator<BiffRecord>, where: string): XlsGlobals {
  const first = records.next();
  if (first.done === true || first.value.id !== BiffId.Bof) {
    throw new XlsParseError(where, "the Workbook stream does not start with a BOF record");
  }
  const bof = BiffCursor.of(first.value.fragments[0], where);
  const version = bof.u16();
  const type = bof.u16();
  if (version !== BIFF8_VERSION || type !== BofType.Globals) {
    throw new XlsParseError(
      where,
      `the first substream is BIFF version 0x${version.toString(16)}, type 0x${type.toString(16)} — ` +
        "not a BIFF8 workbook globals substream"
    );
  }

  let date1904 = false;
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
  const lost: string[] = [];
  let structureLocked = false;
  let windowsLocked = false;
  let passwordHash = 0;
  const drawingGroup: Uint8Array[] = [];
  let filePass: Uint8Array | undefined;
  let window: XlsGlobals["window"];
  const xfExtensions = new Map<number, XlsXfExtension[]>();
  let gradientFills = 0;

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
      case BiffId.CodePage:
        codePage = cursor.u16();
        break;
      case BiffId.Font:
        fonts.push(readXlsFont(cursor));
        break;
      case BiffId.Format: {
        const id = cursor.u16();
        formats.set(id, readXlUnicodeString(cursor, 2));
        break;
      }
      case BiffId.XF:
        xfs.push(readXlsXf(cursor));
        break;
      case BiffId.Style:
        styles.push(readXlsStyle(cursor));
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
        const name = readXlUnicodeString(cursor, 1);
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
        } else {
          supBooks.push({ kind: "other", externNames: [] });
        }
        break;
      }
      case BiffId.ExternName: {
        const book = supBooks.at(-1);
        if (book === undefined) {
          break;
        }
        cursor.u16();
        // Both the add-in form and the external-name form put four bytes before the name.
        cursor.skip(4);
        book.externNames.push(readXlUnicodeString(cursor, 1));
        break;
      }
      case BiffId.ExternSheet: {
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
      case BiffId.Lbl:
        names.push(readName(cursor));
        break;
      case BiffId.Protect:
        structureLocked = cursor.u16() !== 0;
        break;
      case BiffId.WinProtect:
        windowsLocked = cursor.u16() !== 0;
        break;
      case BiffId.Password:
        passwordHash = cursor.u16();
        break;
      case BiffId.MsoDrawingGroup:
        // One OfficeArt stream, cut into this record, its `Continue`s and any further `MsoDrawingGroup`s.
        drawingGroup.push(...record.fragments);
        break;
      case BiffId.SxStreamId:
        if (!lost.includes("workbook: pivot cache")) {
          lost.push("workbook: pivot cache");
        }
        break;
      default:
        break;
    }
  }
  throw new XlsParseError(where, "the workbook globals substream has no EOF record");

  function finish(): XlsGlobals {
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
    if (ordinal > 0) {
      lost.push(
        `workbook: ${ordinal} external workbook link(s), which formulas name as [n] but the model does not hold`
      );
    }
    return {
      date1904,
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
      lost
    };
  }
}

/** A `Lbl` record ([MS-XLS] 2.4.150). */
function readName(cursor: BiffCursor): XlsRawName {
  const flags = cursor.u16();
  cursor.u8();
  const length = cursor.u8();
  const formulaLength = cursor.u16();
  cursor.u16();
  const itab = cursor.u16();
  cursor.skip(4);
  const raw = readXlUnicodeStringNoCch(cursor, length);
  const builtIn = (flags & 0x20) !== 0;
  const name = builtIn ? `_xlnm.${BUILT_IN_NAMES[raw.charCodeAt(0)] ?? raw}` : raw;
  const rgce = cursor.bytes(Math.min(formulaLength, cursor.remaining()));
  const extra = cursor.bytes(cursor.remaining());
  return {
    name,
    hidden: (flags & 0x01) !== 0,
    builtIn,
    macro: (flags & 0x02) !== 0 || (flags & 0x08) !== 0,
    ...(itab === 0 ? {} : { sheetIndex: itab - 1 }),
    rgce: new Uint8Array(rgce),
    extra: new Uint8Array(extra)
  };
}
