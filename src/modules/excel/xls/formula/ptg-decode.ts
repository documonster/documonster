/**
 * BIFF8 and BIFF5 formulas ([MS-XLS] 2.5.198, `Rgce` and `RgbExtra`) back to the text Excel shows for them.
 *
 * BIFF8 is BIFF12's ancestor: the token ids, the reverse-Polish order and the meaning of every token are the same, and
 * only the widths differ. So a BIFF8 stream is re-laid as BIFF12 ({@link transcodeRgce}) and decoded by the XLSB
 * decoder (`@excel/xlsb/formula/ptg`) — the mirror of the writer, which encodes through XLSB and re-lays the result
 * as BIFF8. One decoder means one reading of whitespace, implicit intersection, `_xlfn.` names and the spill operator,
 * so an `.xls` gives the text the `.xlsb` and `.xlsx` of the same workbook give.
 *
 * What the re-lay changes: a row is 16 bits rather than 32 (and BIFF8's last row and column, which mark a whole-row
 * or whole-column area, become BIFF12's); a string is a `ShortXLUnicodeString` rather than a counted UTF-16 run; an
 * array constant's and a `PtgMemArea`'s data in `RgbExtra` are laid out differently; a `PtgName` index is 16 bits
 * plus a reserved word; and the jump offsets of `PtgAttrIf`/`PtgAttrGoto`/`PtgAttrChoose` and the `cce` of a `PtgMem*`
 * token are byte counts, re-measured for the new widths. A relative token (`PtgRefN`/`PtgAreaN`, and a `PtgRef3d`
 * in a shared formula, a name or a rule) wraps round BIFF8's grid; it is resolved against the anchor here so the
 * BIFF12 offset lands on the same cell.
 *
 * BIFF5 (Excel 5.0/95) is BIFF8's ancestor in the same way, and is re-laid by the same pass. Its differences are all
 * in how a token is read: a row is 14 bits with the two relative flags above it and a column is 8 bits; the grid is
 * 16,384 rows; a name token carries twelve unused bytes and an external name twenty; a string is bytes in the
 * workbook's code page; an array constant states its size without the minus one. And a 3D reference names its sheets
 * itself rather than through a table of sheet pairs: `ixals` is negative for this workbook, whose sheets are then
 * `itabFirst` to `itabLast`, and otherwise the `ExternSheet` entry of another workbook's first sheet, with `itabLast`
 * the entry of its last. A pair no entry holds is added to the table for that formula alone (`externSheets` in the
 * result). [MS-XLS] documents none of this; the layouts are xlrd's and LibreOffice's, checked against what Excel 16
 * reads from the BIFF5 files it writes.
 */

import { ExcelUnsupportedFeatureError, XlsbParseError, XlsParseError } from "@excel/errors";
import type { CodePageText } from "@excel/xls/biff/code-page";
import { BiffCursor, readXlUnicodeString } from "@excel/xls/biff/reader";
import type { FormulaRole } from "@excel/xlsb/formula/operand-classes";
import {
  decodeFormula as decodeXlsbFormula,
  printDecoded,
  type PtgContext,
  type SupportingLink
} from "@excel/xlsb/formula/ptg";
import { NodeType, type AstNode } from "@formula/syntax/ast";
import { FUNCTION_ID_BY_NAME } from "@formula/syntax/function-table";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** An `XTI` of the `ExternSheet` record ([MS-XLS] 2.5.343): which `SupBook`, and which of its sheets. */
export interface XlsExternSheet {
  readonly supBook: number;
  readonly firstSheet: number;
  readonly lastSheet: number;
}

/** A `SupBook` record ([MS-XLS] 2.4.271) and the `ExternName` records that follow it. */
export type XlsSupBook =
  | { readonly kind: "self"; readonly externNames: readonly string[] }
  | { readonly kind: "addIn"; readonly externNames: readonly string[] }
  | {
      readonly kind: "external";
      /** One-based position among the external workbooks, which is how a formula names one: `[1]Sheet1!A1`. */
      readonly ordinal: number;
      readonly path: string;
      readonly sheetNames: readonly string[];
      readonly externNames: readonly string[];
    }
  | { readonly kind: "other"; readonly externNames: readonly string[] };

/** A defined name as a `PtgName` refers to it: by one-based position among the `Lbl` records. */
export interface XlsNameEntry {
  readonly name: string;
  /** Zero-based sheet index of a sheet-scoped name. */
  readonly sheetIndex?: number;
  /** Whether the name has no definition — a call through one is a user-defined function. */
  readonly empty?: boolean;
}

/** What a formula is decoded against. */
export interface XlsFormulaContext {
  /** Sheet names by `BoundSheet8` position. */
  readonly sheetNames: readonly string[];
  readonly externSheets: readonly XlsExternSheet[];
  readonly supBooks: readonly XlsSupBook[];
  readonly names: readonly XlsNameEntry[];
  /** The sheet the formula lives on, for a sheet-scoped name that needs no qualifier there. */
  readonly sheetIndex?: number;
  /**
   * The cell a relative token (`PtgRefN`, `PtgAreaN`) is measured from — the formula's own cell for a shared formula,
   * the anchor of the range for a rule or a validation. Zero-based.
   */
  readonly origin?: { readonly row: number; readonly col: number };
  /** What the formula is for, as the XLSB decoder takes it. Defaults to `cell`. */
  readonly role?: FormulaRole;
  /**
   * Set for a BIFF5 formula. `externSheets` then holds one entry per `ExternSheet` record of the formula's substream, in
   * order — the table a token's `ixals` indexes — and `supBooks` the workbooks those entries name.
   */
  readonly biff5?: XlsBiff5Formula;
}

/** What a BIFF5 formula needs beyond what a BIFF8 one does. */
export interface XlsBiff5Formula {
  /** The workbook's code page, which a string token and an array constant's strings are in. */
  readonly text: CodePageText;
}

/** A decoded cell formula. */
export type XlsDecodedFormula =
  | { readonly kind: "text"; readonly text: string }
  /** A `PtgExp`: the cell belongs to the shared or array formula whose master is at this zero-based cell. */
  | { readonly kind: "exp"; readonly row: number; readonly col: number }
  /** A `PtgTbl`: the cell belongs to a what-if data table, which the model does not hold. */
  | { readonly kind: "table" };

/** The rows and columns of a version's grid; relative offsets wrap round it. */
interface Grid {
  readonly rows: number;
  readonly cols: number;
}
const BIFF8_GRID: Grid = { rows: 0x10000, cols: 0x100 };
const BIFF5_GRID: Grid = { rows: 0x4000, cols: 0x100 };
/** BIFF12's last row and column, which a whole-column or whole-row area spans. */
const BIFF12_LAST_ROW = 0xfffff;
const BIFF12_LAST_COL = 0x3fff;
const BIFF12_ROW_MASK = 0xfffff;

/**
 * Decode a cell formula's `CellParsedFormula`: a lone `PtgExp` or `PtgTbl` is reported as such, anything else as
 * text.
 *
 * @throws {XlsParseError} when the tokens do not decode.
 * @throws {ExcelUnsupportedFeatureError} when they name something the decoder does not model (another workbook).
 */
export function decodeCellFormula(
  rgce: Uint8Array,
  extra: Uint8Array,
  context: XlsFormulaContext,
  where: string
): XlsDecodedFormula {
  if (rgce.length >= 5 && rgce[0] === 0x01) {
    const cursor = BiffCursor.of(rgce.subarray(1), where);
    return { kind: "exp", row: cursor.u16(), col: cursor.u16() };
  }
  if (rgce.length >= 5 && rgce[0] === 0x02) {
    return { kind: "table" };
  }
  return { kind: "text", text: decodeFormula(rgce, extra, context, where) };
}

/**
 * The text of a formula's tokens.
 *
 * @throws {XlsParseError} when a token is unknown, an operator lacks operands, or the stream does not reduce to one
 * expression.
 * @throws {ExcelUnsupportedFeatureError} when they name something the decoder does not model (another workbook).
 */
export function decodeFormula(
  rgce: Uint8Array,
  extra: Uint8Array,
  context: XlsFormulaContext,
  where: string
): string {
  const biff12 = transcodeRgce(rgce, extra, context, where);
  let decoded;
  try {
    decoded = decodeXlsbFormula(
      biff12.rgce,
      ptgContextOf(context, biff12.externSheets),
      where,
      biff12.extra
    );
  } catch (error) {
    // The decoder's own malformed-stream error, as this reader's; an unsupported feature passes through as it is.
    if (error instanceof XlsbParseError) {
      throw new XlsParseError(where, error.message.slice(`${error.part}: `.length), {
        cause: error
      });
    }
    throw error;
  }
  if ("sharedRow" in decoded) {
    throw new XlsParseError(where, "a shared-formula reference inside an expression");
  }
  callByIdNames(decoded.ast);
  return printDecoded(decoded);
}

/**
 * Whether `error` is what {@link decodeFormula} throws for a formula it cannot give text for — damaged, or naming
 * something the decoder does not model — which a reader records and moves past, keeping the cached value.
 */
export function isUndecodable(error: unknown): boolean {
  return error instanceof XlsParseError || error instanceof ExcelUnsupportedFeatureError;
}

/**
 * Rename each call BIFF8 had to route through a hidden `_xlfn.` name to the name BIFF12 calls it by.
 *
 * BIFF8's function table ends with Excel 2003, so Excel calls `IFERROR`, `SUMIFS` and every later function through a
 * `_xlfn.` defined name. Those BIFF12 has an id for are written by id in `.xlsb` and bare in `.xlsx`, so they read
 * bare; a true future function (`_xlfn.CONCAT`) has no id in either and keeps its prefix, as both containers store it.
 * The nodes are the decoder's own, renamed in place so their layout still applies.
 */
function callByIdNames(node: AstNode): void {
  if (node.type === NodeType.FunctionCall && node.name.toLowerCase().startsWith("_xlfn.")) {
    const bare = node.name.slice("_xlfn.".length).toUpperCase();
    if (FUNCTION_ID_BY_NAME.has(bare)) {
      node.name = bare;
    }
  }
  for (const value of Object.values(node)) {
    if (Array.isArray(value)) {
      for (const item of value) {
        if (Array.isArray(item)) {
          item.forEach(inner => isNode(inner) && callByIdNames(inner));
        } else if (isNode(item)) {
          callByIdNames(item);
        }
      }
    } else if (isNode(value)) {
      callByIdNames(value);
    }
  }
}

function isNode(value: unknown): value is AstNode {
  return typeof value === "object" && value !== null && "type" in value;
}

/** The XLSB decoder's view of the workbook's `ExternSheet`, `SupBook` and `Lbl` records. */
const BASE_CONTEXTS = new WeakMap<
  readonly XlsNameEntry[],
  { readonly source: XlsFormulaContext; readonly context: PtgContext }
>();

/**
 * The XLSB decoder's context for `context`, with `externSheets` — when a BIFF5 formula added entries to its table — in
 * place of the substream's own. Only the substream's table is cached: a formula's additions are its own.
 */
function ptgContextOf(
  context: XlsFormulaContext,
  externSheets: readonly XlsExternSheet[] | undefined
): PtgContext {
  const key = context.names;
  const cached = BASE_CONTEXTS.get(key);
  let base: PtgContext;
  if (
    cached === undefined ||
    cached.source.sheetNames !== context.sheetNames ||
    cached.source.externSheets !== context.externSheets ||
    cached.source.supBooks !== context.supBooks
  ) {
    base = {
      sheetNames: context.sheetNames,
      externSheets: externSheetsOf(context.externSheets),
      supportingLinks: context.supBooks.map((book): SupportingLink =>
        book.kind === "self"
          ? { kind: "self" }
          : book.kind === "addIn"
            ? { kind: "addin", names: book.externNames }
            : book.kind === "external"
              ? { kind: "external", ordinal: book.ordinal, sheetNames: book.sheetNames }
              : { kind: "external" }
      ),
      definedNames: context.names.map(entry => entry.name),
      definedNameScopes: context.names.map(entry => entry.sheetIndex),
      definedNameEmpty: context.names.map(entry => entry.empty === true)
    };
    BASE_CONTEXTS.set(key, { source: context, context: base });
  } else {
    base = cached.context;
  }
  return {
    ...base,
    ...(externSheets === undefined ? {} : { externSheets: externSheetsOf(externSheets) }),
    ...(context.sheetIndex === undefined ? {} : { sheetIndex: context.sheetIndex }),
    ...(context.origin === undefined
      ? {}
      : { origin: { row: context.origin.row, column: context.origin.col } }),
    ...(context.role === undefined ? {} : { role: context.role })
  };
}

function externSheetsOf(table: readonly XlsExternSheet[]): PtgContext["externSheets"] {
  return table.map(xti => ({
    first: sheetIndexOf(xti.firstSheet),
    last: sheetIndexOf(xti.lastSheet),
    supportingLink: xti.supBook
  }));
}

/** An `XTI` sheet field as BIFF12's signed one: 0xFFFE is workbook level (-2), 0xFFFF a deleted sheet (-1). */
function sheetIndexOf(value: number): number {
  return value >= 0xfffe ? value - 0x10000 : value;
}

/** One BIFF8 token, re-laid for BIFF12. */
interface Token {
  readonly oldStart: number;
  /** The BIFF12 bytes; a fix-up may still patch them. */
  readonly bytes: Uint8Array;
  /** Applied once every token's new position is known. */
  readonly fix?: (out: DataView, newPosition: (old: number) => number, newStart: number) => void;
}

/** A cell reference's row and its column field as BIFF8 lays them out: the relative flags in the column field. */
interface CellField {
  row: number;
  colField: number;
}

/**
 * Re-lay a BIFF8 or BIFF5 `Rgce`/`RgbExtra` pair as BIFF12 — see the module comment. `externSheets` is the formula's
 * `ExternSheet` table when a BIFF5 token needed an entry the substream's table does not hold.
 *
 * @throws {XlsParseError} when a token is unknown or the stream ends inside one.
 */
export function transcodeRgce(
  rgce: Uint8Array,
  extra: Uint8Array,
  context: Pick<
    XlsFormulaContext,
    "externSheets" | "supBooks" | "origin" | "role" | "sheetIndex" | "biff5"
  >,
  where: string
): {
  readonly rgce: Uint8Array;
  readonly extra: Uint8Array;
  readonly externSheets?: readonly XlsExternSheet[];
} {
  const view = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const tokens: Token[] = [];
  const extraKinds: ("array" | "mem")[] = [];
  const origin = context.origin;
  const biff5 = context.biff5;
  const grid = biff5 === undefined ? BIFF8_GRID : BIFF5_GRID;
  /** The `ExternSheet` table once a BIFF5 token has added an entry to it. */
  let externSheets: XlsExternSheet[] | undefined;
  let at = 0;
  const need = (count: number): void => {
    if (at + count > rgce.length) {
      throw new XlsParseError(where, "the formula's tokens end inside a token");
    }
  };
  const u16 = (offset: number): number => view.getUint16(offset, true);
  const i16 = (offset: number): number => view.getInt16(offset, true);
  /** A BIFF8 cell field at `offset`: a 16-bit row, then the column with its flags. */
  const cell8 = (offset: number): CellField => ({ row: u16(offset), colField: u16(offset + 2) });
  /** A BIFF5 row field at `offset` (14 bits of row, the flags above them) with its 8-bit column at `col`. */
  const cell5 = (offset: number, col: number): CellField => ({
    row: u16(offset) & 0x3fff,
    colField: (u16(offset) & 0xc000) | rgce[col]!
  });
  /** The version's cell field at `offset`. */
  const cellAt = (offset: number): CellField =>
    biff5 === undefined ? cell8(offset) : cell5(offset, offset + 2);
  /** The version's `RgceArea` at `offset`: two rows, then two columns. */
  const areaAt = (offset: number): [CellField, CellField] =>
    biff5 === undefined
      ? [
          { row: u16(offset), colField: u16(offset + 4) },
          { row: u16(offset + 2), colField: u16(offset + 6) }
        ]
      : [cell5(offset, offset + 4), cell5(offset + 2, offset + 5)];
  const stringToken = (text: string): Uint8Array => {
    const writer = new BinaryWriter().writeUint8(0x17).writeUint16(text.length);
    for (let index = 0; index < text.length; index++) {
      writer.writeUint16(text.charCodeAt(index));
    }
    return writer.toUint8Array();
  };

  while (at < rgce.length) {
    const start = at;
    const raw = rgce[at++]!;
    const push = (bytes: Uint8Array, fix?: Token["fix"]): void => {
      tokens.push({ oldStart: start, bytes, ...(fix === undefined ? {} : { fix }) });
    };
    const copy = (count: number): void => {
      need(count);
      at += count;
      push(rgce.slice(start, at));
    };
    // A `PtgMem*` token: its `cce` is the length of the subexpression after it, re-measured once laid out.
    const memToken = (size: number): void => {
      need(size);
      at += size;
      const cce = u16(at - 2);
      const subStart = at;
      push(rgce.slice(start, at), (out, newPosition, newStart) => {
        out.setUint16(
          newStart + size - 1,
          newPosition(subStart + cce) - newPosition(subStart),
          true
        );
      });
    };
    if (raw < 0x20) {
      switch (raw) {
        case 0x01:
        case 0x02:
          throw new XlsParseError(where, "a shared, array or table reference inside an expression");
        case 0x17: {
          // BIFF8's `ShortXLUnicodeString`, or BIFF5's counted bytes → a 16-bit count and UTF-16LE.
          need(1);
          if (biff5 === undefined) {
            need(2);
            const cursor = BiffCursor.of(rgce.subarray(at), where);
            const text = readXlUnicodeString(cursor, 1);
            at += cursor.offset();
            push(stringToken(text));
          } else {
            const count = rgce[at]!;
            need(1 + count);
            push(stringToken(biff5.text.decode(rgce.subarray(at + 1, at + 1 + count))));
            at += 1 + count;
          }
          break;
        }
        case 0x19:
          attribute();
          break;
        case 0x1c:
        case 0x1d:
          copy(1);
          break;
        case 0x1e:
          copy(2);
          break;
        case 0x1f:
          copy(8);
          break;
        default:
          if (raw >= 0x03 && raw <= 0x16) {
            push(Uint8Array.of(raw));
            break;
          }
          throw new XlsParseError(where, `unknown token 0x${raw.toString(16)}`);
      }
      continue;
    }
    if (raw > 0x7f) {
      throw new XlsParseError(where, `unknown token 0x${raw.toString(16)}`);
    }
    const base = raw & 0x1f;
    switch (base) {
      case 0x00: // PtgArray: seven unused bytes in BIFF5 and BIFF8, fourteen in BIFF12.
        need(7);
        at += 7;
        extraKinds.push("array");
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(14)]));
        break;
      case 0x01: // PtgFunc
        copy(2);
        break;
      case 0x02: // PtgFuncVar
        copy(3);
        break;
      case 0x03: {
        // PtgName: a 16-bit index, then a reserved word (BIFF8) or twelve unused bytes (BIFF5) → a 32-bit index.
        const size = biff5 === undefined ? 4 : 14;
        need(size);
        push(new BinaryWriter().writeUint8(raw).writeUint32(u16(at)).toUint8Array());
        at += size;
        break;
      }
      case 0x04: // PtgRef
      case 0x0c: {
        // PtgRefN
        const size = biff5 === undefined ? 4 : 3;
        need(size);
        const mode = base === 0x0c ? "offset" : undefined;
        push(concatUint8Arrays([Uint8Array.of(raw), cell(cellAt(at), mode)]));
        at += size;
        break;
      }
      case 0x05: // PtgArea
      case 0x0d: {
        // PtgAreaN
        const size = biff5 === undefined ? 8 : 6;
        need(size);
        const mode = base === 0x0d ? "offset" : undefined;
        push(concatUint8Arrays([Uint8Array.of(raw), area(areaAt(at), mode)]));
        at += size;
        break;
      }
      case 0x06: // PtgMemArea: unused u32, cce u16; its areas are in RgbExtra.
        extraKinds.push("mem");
        memToken(6);
        break;
      case 0x07: // PtgMemErr
      case 0x08: // PtgMemNoMem
        memToken(6);
        break;
      case 0x09: // PtgMemFunc
        memToken(2);
        break;
      case 0x0a: {
        // PtgRefErr: four unused bytes (BIFF5: three), six in BIFF12.
        const size = biff5 === undefined ? 4 : 3;
        need(size);
        at += size;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(6)]));
        break;
      }
      case 0x0b: {
        // PtgAreaErr: eight (BIFF5: six), twelve.
        const size = biff5 === undefined ? 8 : 6;
        need(size);
        at += size;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(12)]));
        break;
      }
      case 0x19: {
        // PtgNameX → ixti u16, name index u32. BIFF8: ixti u16, name index u16, reserved u16. BIFF5: `ixals` (the
        // `ExternSheet` entry, its sign saying nothing a name needs), eight unused bytes, the index, twelve unused.
        const size = biff5 === undefined ? 6 : 24;
        need(size);
        const ixti = biff5 === undefined ? u16(at) : Math.abs(i16(at)) - 1;
        const index = biff5 === undefined ? u16(at + 2) : u16(at + 10);
        requireEntry(ixti);
        push(
          new BinaryWriter().writeUint8(raw).writeUint16(ixti).writeUint32(index).toUint8Array()
        );
        at += size;
        break;
      }
      case 0x1a: {
        // PtgRef3d: the sheets (`ixti`, or BIFF5's fourteen bytes), then the cell.
        const sheets = biff5 === undefined ? 2 : 14;
        need(sheets + (biff5 === undefined ? 4 : 3));
        const ixti = biff5 === undefined ? u16(at) : biff5Sheets(at);
        const corner = cell(cellAt(at + sheets), "position");
        requireEntry(ixti);
        push(threeD(raw, ixti, corner));
        at += sheets + (biff5 === undefined ? 4 : 3);
        break;
      }
      case 0x1b: {
        // PtgArea3d
        const sheets = biff5 === undefined ? 2 : 14;
        need(sheets + (biff5 === undefined ? 8 : 6));
        const ixti = biff5 === undefined ? u16(at) : biff5Sheets(at);
        const span = area(areaAt(at + sheets), "position");
        requireEntry(ixti);
        push(threeD(raw, ixti, span));
        at += sheets + (biff5 === undefined ? 8 : 6);
        break;
      }
      case 0x1c: {
        // PtgRefErr3d
        need(biff5 === undefined ? 6 : 17);
        const ixti = biff5 === undefined ? u16(at) : biff5Sheets(at);
        push(
          concatUint8Arrays([
            Uint8Array.of(raw),
            new BinaryWriter().writeUint16(ixti).toUint8Array(),
            new Uint8Array(6)
          ])
        );
        at += biff5 === undefined ? 6 : 17;
        break;
      }
      case 0x1d: {
        // PtgAreaErr3d
        need(biff5 === undefined ? 10 : 20);
        const ixti = biff5 === undefined ? u16(at) : biff5Sheets(at);
        push(
          concatUint8Arrays([
            Uint8Array.of(raw),
            new BinaryWriter().writeUint16(ixti).toUint8Array(),
            new Uint8Array(12)
          ])
        );
        at += biff5 === undefined ? 10 : 20;
        break;
      }
      default:
        throw new XlsParseError(where, `unknown token 0x${raw.toString(16)}`);
    }
  }

  /** A 3D token, or the plain one a rule's reference to its own sheet is (see {@link ownSheet}). */
  function threeD(raw: number, ixti: number, body: Uint8Array): Uint8Array {
    return ownSheet(ixti)
      ? concatUint8Arrays([Uint8Array.of(raw - 0x16), body])
      : concatUint8Arrays([
          Uint8Array.of(raw),
          new BinaryWriter().writeUint16(ixti).toUint8Array(),
          body
        ]);
  }

  function attribute(): void {
    const start = at - 1;
    need(1);
    const flags = rgce[at]!;
    if ((flags & 0x40) !== 0) {
      // PtgAttrSpace / PtgAttrSpaceSemi: type and count, the same in both.
      need(3);
      at += 3;
      tokens.push({ oldStart: start, bytes: rgce.slice(start, at) });
      return;
    }
    need(3);
    if ((flags & 0x04) !== 0) {
      // PtgAttrChoose: the count, then count + 1 offsets measured from the start of the offset table.
      const count = u16(at + 1);
      const tableStart = at + 3;
      at = tableStart;
      need((count + 1) * 2);
      const offsets: number[] = [];
      for (let index = 0; index <= count; index++) {
        offsets.push(u16(tableStart + index * 2));
      }
      at = tableStart + (count + 1) * 2;
      tokens.push({
        oldStart: start,
        bytes: rgce.slice(start, at),
        fix: (out, newPosition, newStart) => {
          offsets.forEach((offset, index) => {
            out.setUint16(
              newStart + 4 + index * 2,
              newPosition(tableStart + offset) - (newStart + 4),
              true
            );
          });
        }
      });
      return;
    }
    if ((flags & 0x3b) === 0 && flags !== 0) {
      throw new XlsParseError(where, `unknown PtgAttr flags 0x${flags.toString(16)}`);
    }
    const offset = u16(at + 1);
    at += 3;
    const end = at;
    // `PtgAttrIf` and `PtgAttrGoto` jump a distance measured from their own end.
    const jumps = (flags & 0x0a) !== 0;
    tokens.push({
      oldStart: start,
      bytes: rgce.slice(start, end),
      ...(jumps
        ? {
            fix: (out: DataView, newPosition: (old: number) => number, newStart: number) => {
              out.setUint16(newStart + 2, newPosition(end + offset) - (newStart + 4), true);
            }
          }
        : {})
    });
  }

  /**
   * A 3D token's `ixti` must name an `ExternSheet` entry. One whose sheet was deleted (0xFFFF) is kept as it is: the
   * BIFF12 decoder reads it as `#REF!A1`, the reference Excel shows, with the coordinates the token still holds.
   */
  function requireEntry(ixti: number): void {
    if ((externSheets ?? context.externSheets)[ixti] === undefined) {
      throw new XlsParseError(where, `ExternSheet entry ${ixti} does not exist`);
    }
  }

  /**
   * The entry a BIFF5 3D token at `offset` names: `ixals`, eight unused bytes, `itabFirst`, `itabLast`. See the module
   * comment. An entry for this workbook's sheets is found or added; a deleted sheet is 0xFFFF there, as in BIFF8.
   */
  function biff5Sheets(offset: number): number {
    const ixals = i16(offset);
    const itabFirst = u16(offset + 10);
    const itabLast = u16(offset + 12);
    if (ixals < 0) {
      const self = context.supBooks.findIndex(book => book.kind === "self");
      if (self < 0) {
        throw new XlsParseError(
          where,
          "a reference into this workbook, which no ExternSheet names"
        );
      }
      return entryFor({ supBook: self, firstSheet: itabFirst, lastSheet: itabLast });
    }
    const first = context.externSheets[ixals - 1];
    if (first === undefined) {
      throw new XlsParseError(where, `ExternSheet entry ${ixals} does not exist`);
    }
    if (itabLast === ixals || itabLast === 0) {
      return ixals - 1;
    }
    const last = context.externSheets[itabLast - 1];
    if (last === undefined || last.supBook !== first.supBook) {
      throw new XlsParseError(
        where,
        `a 3D reference from ExternSheet entry ${ixals} to entry ${itabLast}, which are not sheets of one workbook`
      );
    }
    return entryFor({
      supBook: first.supBook,
      firstSheet: first.firstSheet,
      lastSheet: last.lastSheet
    });
  }

  /** The index of an entry equal to `entry`, added to this formula's table when the substream's has none. */
  function entryFor(entry: XlsExternSheet): number {
    const table = externSheets ?? context.externSheets;
    const found = table.findIndex(
      candidate =>
        candidate.supBook === entry.supBook &&
        candidate.firstSheet === entry.firstSheet &&
        candidate.lastSheet === entry.lastSheet
    );
    if (found >= 0) {
      return found;
    }
    externSheets ??= [...context.externSheets];
    externSheets.push(entry);
    return externSheets.length - 1;
  }

  /**
   * Whether a 3D token in a conditional format or a validation names the sheet the rule is on. BIFF8 writes every
   * reference of such a rule in 3D form — Excel stores the colour-scale threshold `$A$1` as `PtgRef3d` through its own
   * sheet's entry — and shows it unqualified, as its XLSX of the same rule stores it; BIFF12 writes the plain token.
   */
  function ownSheet(ixti: number): boolean {
    const role = context.role;
    if (role !== "conditional" && role !== "validation" && role !== "list") {
      return false;
    }
    const xti = (externSheets ?? context.externSheets)[ixti];
    return (
      xti !== undefined &&
      context.supBooks[xti.supBook]?.kind === "self" &&
      xti.firstSheet === xti.lastSheet &&
      xti.firstSheet === context.sheetIndex
    );
  }

  /**
   * One row and `ColRelU` resolved to positions on the version's grid: a relative axis of an `offset` or `position`
   * token, with an anchor, is an offset that wraps round the grid ([MS-XLS] 2.5.200 `RgceLocRel`).
   */
  function resolve(
    { row, colField }: CellField,
    mode: "offset" | "position" | undefined
  ): { row: number; col: number; flags: number } {
    const flags = colField & 0xc000;
    const signedRow = row >= grid.rows / 2 ? row - grid.rows : row;
    let resolvedRow = row;
    let col = colField & 0x3fff;
    if (mode !== undefined && origin !== undefined) {
      if ((flags & 0x8000) !== 0) {
        resolvedRow = (origin.row + signedRow + grid.rows) % grid.rows;
      }
      if ((flags & 0x4000) !== 0) {
        const low = colField & 0xff;
        col = (origin.col + (low >= 0x80 ? low - 0x100 : low) + grid.cols) % grid.cols;
      }
    } else if (mode === "offset") {
      // No anchor: the offsets are carried over as BIFF12 offsets, and the decoder reports the missing anchor.
      if ((flags & 0x8000) !== 0) {
        resolvedRow = signedRow & BIFF12_ROW_MASK;
      }
      if ((flags & 0x4000) !== 0) {
        const low = colField & 0xff;
        col = (low >= 0x80 ? low - 0x100 : low) & BIFF12_LAST_COL;
      }
    }
    return { row: resolvedRow, col, flags };
  }

  /** A resolved corner as BIFF12 writes it: a position, or for an `offset` token an offset from the anchor. */
  function corner(
    position: { row: number; col: number; flags: number },
    mode: "offset" | "position" | undefined
  ): { row: number; colField: number } {
    if (mode !== "offset" || origin === undefined) {
      return { row: position.row, colField: position.flags | position.col };
    }
    return {
      row:
        (position.flags & 0x8000) !== 0
          ? (position.row - origin.row) & BIFF12_ROW_MASK
          : position.row,
      colField:
        position.flags |
        ((position.flags & 0x4000) !== 0
          ? (position.col - origin.col) & BIFF12_LAST_COL
          : position.col)
    };
  }

  function cell(field: CellField, mode: "offset" | "position" | undefined) {
    const { row: r, colField: c } = corner(resolve(field, mode), mode);
    return new BinaryWriter().writeUint32(r).writeUint16(c).toUint8Array();
  }

  /** `RgceArea`: two rows, then two columns. The version's full extent becomes BIFF12's. */
  function area(
    [firstField, lastField]: [CellField, CellField],
    mode: "offset" | "position" | undefined
  ): Uint8Array {
    const first = resolve(firstField, mode);
    const last = resolve(lastField, mode);
    if (first.row === 0 && last.row === grid.rows - 1) {
      last.row = BIFF12_LAST_ROW;
    }
    if (first.col === 0 && last.col === grid.cols - 1) {
      last.col = BIFF12_LAST_COL;
    }
    const a = corner(first, mode);
    const b = corner(last, mode);
    return new BinaryWriter()
      .writeUint32(a.row)
      .writeUint32(b.row)
      .writeUint16(a.colField)
      .writeUint16(b.colField)
      .toUint8Array();
  }

  const newStarts: number[] = [];
  let size = 0;
  for (const token of tokens) {
    newStarts.push(size);
    size += token.bytes.length;
  }
  const newPosition = (old: number): number => {
    if (old >= rgce.length) {
      return size + (old - rgce.length);
    }
    let low = 0;
    let high = tokens.length - 1;
    while (low < high) {
      const middle = (low + high + 1) >> 1;
      if (tokens[middle]!.oldStart <= old) {
        low = middle;
      } else {
        high = middle - 1;
      }
    }
    const token = tokens[low]!;
    // A position inside a token keeps its distance from the token's start: only the function tokens are aimed into
    // (a `PtgAttrGoto` lands one byte before the end of its call), and those are the same width in every version.
    return newStarts[low]! + Math.min(old - token.oldStart, token.bytes.length - 1);
  };
  const out = new Uint8Array(size);
  tokens.forEach((token, index) => out.set(token.bytes, newStarts[index]!));
  const outView = new DataView(out.buffer);
  tokens.forEach((token, index) => token.fix?.(outView, newPosition, newStarts[index]!));
  return {
    rgce: out,
    extra: transcodeExtra(extra, extraKinds, biff5, where),
    ...(externSheets === undefined ? {} : { externSheets })
  };
}

/**
 * The `RgbExtra` structures, in token order: a `PtgExtraArray` ([MS-XLS] 2.5.199 → MS-XLSB 2.5.98.41) for each array
 * constant, a `PtgExtraMem` for each `PtgMemArea`. Anything after them is kept as it is — a `PtgExp`'s column, for one.
 *
 * BIFF5 states an array's column and row counts as they are (a column count of 0 meaning 256) where BIFF8 stores them
 * less one, spells a string element as counted bytes, and gives a `PtgMemArea`'s ranges 8-bit columns.
 */
function transcodeExtra(
  extra: Uint8Array,
  kinds: readonly ("array" | "mem")[],
  biff5: XlsBiff5Formula | undefined,
  where: string
): Uint8Array {
  if (kinds.length === 0) {
    return extra;
  }
  const cursor = BiffCursor.of(extra, `${where} (extra data)`);
  const out = new BinaryWriter();
  for (const kind of kinds) {
    if (kind === "mem") {
      const count = cursor.u16();
      out.writeUint32(count);
      for (let index = 0; index < count; index++) {
        const firstRow = cursor.u16();
        const lastRow = cursor.u16();
        const firstCol = biff5 === undefined ? cursor.u16() : cursor.u8();
        const lastCol = biff5 === undefined ? cursor.u16() : cursor.u8();
        out.writeUint32(firstRow).writeUint32(lastRow).writeUint32(firstCol).writeUint32(lastCol);
      }
      continue;
    }
    const columnField = cursor.u8();
    const rowField = cursor.u16();
    const columns = biff5 === undefined ? columnField + 1 : columnField === 0 ? 256 : columnField;
    const rows = biff5 === undefined ? rowField + 1 : rowField;
    out.writeUint32(rows).writeUint32(columns);
    for (let index = 0; index < rows * columns; index++) {
      const type = cursor.u8();
      switch (type) {
        case 0x01:
          out.writeUint8(0x00).writeFloat64(cursor.f64());
          break;
        case 0x02: {
          const text =
            biff5 === undefined
              ? readXlUnicodeString(cursor, 2)
              : biff5.text.decode(cursor.bytes(cursor.u8()));
          out.writeUint8(0x01).writeUint16(text.length);
          for (let char = 0; char < text.length; char++) {
            out.writeUint16(text.charCodeAt(char));
          }
          break;
        }
        case 0x04:
          out.writeUint8(0x02).writeUint8(cursor.u8());
          cursor.skip(7);
          break;
        case 0x10:
          out.writeUint8(0x04).writeUint8(cursor.u8()).writeZeros(3);
          cursor.skip(7);
          break;
        default:
          // 0x00 is `SerNil`, an empty element, which no formula text can spell and Excel does not write.
          throw new XlsParseError(where, `unknown array value type 0x${type.toString(16)}`);
      }
    }
  }
  return concatUint8Arrays([out.toUint8Array(), cursor.bytes(cursor.remaining())]);
}
