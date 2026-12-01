/**
 * BIFF8 formulas ([MS-XLS] 2.5.198, `Rgce` and `RgbExtra`) back to the text Excel shows for them.
 *
 * BIFF8 is BIFF12's ancestor: the token ids, the reverse-Polish order and the meaning of every token are the same, and
 * only the widths differ. So a BIFF8 stream is re-laid as BIFF12 ({@link transcodeBiff8Rgce}) and decoded by the XLSB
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
 */

import { ExcelUnsupportedFeatureError, XlsbParseError, XlsParseError } from "@excel/errors";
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
}

/** A decoded cell formula. */
export type XlsDecodedFormula =
  | { readonly kind: "text"; readonly text: string }
  /** A `PtgExp`: the cell belongs to the shared or array formula whose master is at this zero-based cell. */
  | { readonly kind: "exp"; readonly row: number; readonly col: number }
  /** A `PtgTbl`: the cell belongs to a what-if data table, which the model does not hold. */
  | { readonly kind: "table" };

/** BIFF8's last row and column. */
const BIFF8_LAST_ROW = 0xffff;
const BIFF8_LAST_COL = 0xff;
/** BIFF12's, which a whole-column or whole-row area spans. */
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
  const biff12 = transcodeBiff8Rgce(rgce, extra, context, where);
  let decoded;
  try {
    decoded = decodeXlsbFormula(biff12.rgce, ptgContextOf(context), where, biff12.extra);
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

function ptgContextOf(context: XlsFormulaContext): PtgContext {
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
      externSheets: context.externSheets.map(xti => ({
        first: sheetIndexOf(xti.firstSheet),
        last: sheetIndexOf(xti.lastSheet),
        supportingLink: xti.supBook
      })),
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
    ...(context.sheetIndex === undefined ? {} : { sheetIndex: context.sheetIndex }),
    ...(context.origin === undefined
      ? {}
      : { origin: { row: context.origin.row, column: context.origin.col } }),
    ...(context.role === undefined ? {} : { role: context.role })
  };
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

/**
 * Re-lay a BIFF8 `Rgce`/`RgbExtra` pair as BIFF12 — see the module comment.
 *
 * @throws {XlsParseError} when a token is unknown or the stream ends inside one.
 */
export function transcodeBiff8Rgce(
  rgce: Uint8Array,
  extra: Uint8Array,
  context: Pick<XlsFormulaContext, "externSheets" | "supBooks" | "origin" | "role" | "sheetIndex">,
  where: string
): { readonly rgce: Uint8Array; readonly extra: Uint8Array } {
  const view = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const tokens: Token[] = [];
  const extraKinds: ("array" | "mem")[] = [];
  const origin = context.origin;
  let at = 0;
  const need = (count: number): void => {
    if (at + count > rgce.length) {
      throw new XlsParseError(where, "the formula's tokens end inside a token");
    }
  };
  const u16 = (offset: number): number => view.getUint16(offset, true);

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
          // `ShortXLUnicodeString` → a 16-bit count and UTF-16LE.
          need(2);
          const cursor = BiffCursor.of(rgce.subarray(at), where);
          const text = readXlUnicodeString(cursor, 1);
          at += cursor.offset();
          const writer = new BinaryWriter().writeUint8(0x17).writeUint16(text.length);
          for (let index = 0; index < text.length; index++) {
            writer.writeUint16(text.charCodeAt(index));
          }
          push(writer.toUint8Array());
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
      case 0x00: // PtgArray: seven unused bytes in BIFF8, fourteen in BIFF12.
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
        // PtgName: a 16-bit index and a reserved word → a 32-bit index.
        need(4);
        push(new BinaryWriter().writeUint8(raw).writeUint32(u16(at)).toUint8Array());
        at += 4;
        break;
      }
      case 0x04: // PtgRef
        need(4);
        push(concatUint8Arrays([Uint8Array.of(raw), cell(u16(at), u16(at + 2), undefined)]));
        at += 4;
        break;
      case 0x05: // PtgArea
        need(8);
        push(concatUint8Arrays([Uint8Array.of(raw), area(at, undefined)]));
        at += 8;
        break;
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
      case 0x0a: // PtgRefErr: four unused bytes, six in BIFF12.
        need(4);
        at += 4;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(6)]));
        break;
      case 0x0b: // PtgAreaErr: eight, twelve.
        need(8);
        at += 8;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(12)]));
        break;
      case 0x0c: // PtgRefN
        need(4);
        push(concatUint8Arrays([Uint8Array.of(raw), cell(u16(at), u16(at + 2), "offset")]));
        at += 4;
        break;
      case 0x0d: // PtgAreaN
        need(8);
        push(concatUint8Arrays([Uint8Array.of(raw), area(at, "offset")]));
        at += 8;
        break;
      case 0x19: {
        // PtgNameX: ixti u16, name index u16, reserved u16 → ixti u16, name index u32.
        need(6);
        push(
          new BinaryWriter()
            .writeUint8(raw)
            .writeUint16(u16(at))
            .writeUint32(u16(at + 2))
            .toUint8Array()
        );
        at += 6;
        break;
      }
      case 0x1a: {
        // PtgRef3d
        need(6);
        const ixti = u16(at);
        const corner = cell(u16(at + 2), u16(at + 4), "position");
        push(
          deletedSheet(ixti)
            ? concatUint8Arrays([Uint8Array.of(raw + 2), rgce.slice(at, at + 2), new Uint8Array(6)])
            : ownSheet(ixti)
              ? concatUint8Arrays([Uint8Array.of(raw - 0x16), corner])
              : concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), corner])
        );
        at += 6;
        break;
      }
      case 0x1b: {
        // PtgArea3d
        need(10);
        const ixti = u16(at);
        const span = area(at + 2, "position");
        push(
          deletedSheet(ixti)
            ? concatUint8Arrays([
                Uint8Array.of(raw + 2),
                rgce.slice(at, at + 2),
                new Uint8Array(12)
              ])
            : ownSheet(ixti)
              ? concatUint8Arrays([Uint8Array.of(raw - 0x16), span])
              : concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), span])
        );
        at += 10;
        break;
      }
      case 0x1c: // PtgRefErr3d
        need(6);
        push(concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), new Uint8Array(6)]));
        at += 6;
        break;
      case 0x1d: // PtgAreaErr3d
        need(10);
        push(concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), new Uint8Array(12)]));
        at += 10;
        break;
      default:
        throw new XlsParseError(where, `unknown token 0x${raw.toString(16)}`);
    }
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

  /** Whether a 3D token's `ixti` names a sheet of this workbook that no longer exists: BIFF12 spells it `PtgRefErr3d`. */
  function deletedSheet(ixti: number): boolean {
    const xti = context.externSheets[ixti];
    if (xti === undefined) {
      throw new XlsParseError(where, `ExternSheet entry ${ixti} does not exist`);
    }
    return (
      context.supBooks[xti.supBook]?.kind === "self" &&
      (xti.firstSheet === 0xffff || xti.lastSheet === 0xffff)
    );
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
    const xti = context.externSheets[ixti];
    return (
      xti !== undefined &&
      context.supBooks[xti.supBook]?.kind === "self" &&
      xti.firstSheet === xti.lastSheet &&
      xti.firstSheet === context.sheetIndex
    );
  }

  /**
   * One BIFF8 row and `ColRelU` resolved to BIFF8 positions: a relative axis of an `offset` or `position` token, with
   * an anchor, is an offset that wraps round BIFF8's grid ([MS-XLS] 2.5.200 `RgceLocRel`).
   */
  function resolve(
    row: number,
    colField: number,
    mode: "offset" | "position" | undefined
  ): { row: number; col: number; flags: number } {
    const flags = colField & 0xc000;
    let resolvedRow = row;
    let col = colField & 0x3fff;
    if (mode !== undefined && origin !== undefined) {
      if ((flags & 0x8000) !== 0) {
        resolvedRow = (origin.row + (row >= 0x8000 ? row - 0x10000 : row) + 0x10000) % 0x10000;
      }
      if ((flags & 0x4000) !== 0) {
        const low = colField & 0xff;
        col = (origin.col + (low >= 0x80 ? low - 0x100 : low) + 0x100) % 0x100;
      }
    } else if (mode === "offset") {
      // No anchor: the offsets are carried over as BIFF12 offsets, and the decoder reports the missing anchor.
      if ((flags & 0x8000) !== 0) {
        resolvedRow = (row >= 0x8000 ? row - 0x10000 : row) & BIFF12_ROW_MASK;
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

  function cell(row: number, colField: number, mode: "offset" | "position" | undefined) {
    const { row: r, colField: c } = corner(resolve(row, colField, mode), mode);
    return new BinaryWriter().writeUint32(r).writeUint16(c).toUint8Array();
  }

  /** `RgceArea`: two rows, then two columns. BIFF8's full extent becomes BIFF12's. */
  function area(offset: number, mode: "offset" | "position" | undefined): Uint8Array {
    const first = resolve(u16(offset), u16(offset + 4), mode);
    const last = resolve(u16(offset + 2), u16(offset + 6), mode);
    if (first.row === 0 && last.row === BIFF8_LAST_ROW) {
      last.row = BIFF12_LAST_ROW;
    }
    if (first.col === 0 && last.col === BIFF8_LAST_COL) {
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
    // (a `PtgAttrGoto` lands one byte before the end of its call), and those are the same width in both versions.
    return newStarts[low]! + Math.min(old - token.oldStart, token.bytes.length - 1);
  };
  const out = new Uint8Array(size);
  tokens.forEach((token, index) => out.set(token.bytes, newStarts[index]!));
  const outView = new DataView(out.buffer);
  tokens.forEach((token, index) => token.fix?.(outView, newPosition, newStarts[index]!));
  return { rgce: out, extra: transcodeExtra(extra, extraKinds, where) };
}

/**
 * The `RgbExtra` structures, in token order: a `PtgExtraArray` ([MS-XLS] 2.5.199 → MS-XLSB 2.5.98.41) for each array
 * constant, a `PtgExtraMem` for each `PtgMemArea`. Anything after them is kept as it is — a `PtgExp`'s column, for one.
 */
function transcodeExtra(
  extra: Uint8Array,
  kinds: readonly ("array" | "mem")[],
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
        const firstCol = cursor.u16();
        const lastCol = cursor.u16();
        out.writeUint32(firstRow).writeUint32(lastRow).writeUint32(firstCol).writeUint32(lastCol);
      }
      continue;
    }
    const columns = cursor.u8() + 1;
    const rows = cursor.u16() + 1;
    out.writeUint32(rows).writeUint32(columns);
    for (let index = 0; index < rows * columns; index++) {
      const type = cursor.u8();
      switch (type) {
        case 0x01:
          out.writeUint8(0x00).writeFloat64(cursor.f64());
          break;
        case 0x02: {
          const text = readXlUnicodeString(cursor, 2);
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
