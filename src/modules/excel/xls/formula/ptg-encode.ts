/**
 * Formula text → BIFF8 `Rgce` and `RgbExtra` ([MS-XLS] 2.5.198).
 *
 * ## Why this transcodes the BIFF12 encoder's output rather than walking the tree itself
 *
 * A BIFF8 token stream is the same reverse-polish program as a BIFF12 one: the same token identifiers, the same
 * operand classes, the same control tokens (`PtgAttrIf`, `PtgAttrChoose`, `PtgAttrGoto`, `PtgAttrSum`, the volatile
 * `PtgAttrSemi`) and the same display tokens (`PtgParen`, `PtgAttrSpace`). What differs is only the *width* of a few
 * payloads — a row is 16 bits rather than 32, a column 8 rather than 14, a string literal has an 8-bit count and an
 * option byte, a name index is 16 bits followed by two reserved bytes, an array constant's dimensions and values are
 * laid out differently — and the limits those widths imply.
 *
 * The hard part of encoding a formula is everything that is the *same*: which class each operand takes (Excel shows
 * `#VALUE!` for `=A1+B1` written in the reference class), which jumps an `IF` needs and where they point, where the
 * author's whitespace goes. `@excel/xlsb/formula/ptg` has that, verified token for token against Excel's own XLSB.
 * Writing a second walker for BIFF8 would be a second implementation of all of it, free to drift; so the BIFF12
 * stream is produced by that encoder and then re-laid token by token, with every byte offset the stream holds about
 * itself — jump distances, `PtgMem*` lengths — recomputed for the narrower layout.
 *
 * ## Functions BIFF8 cannot name with an `iftab`
 *
 * BIFF8's `Ftab` ends at `RTD` (379). Everything later is called the way Excel 2007 writes it to an `.xls`:
 *
 * - **Analysis ToolPak functions** (384–476 in the BIFF12 table, `EOMONTH`, `NETWORKDAYS`, …) were an add-in in the
 *   BIFF8 era, and an `.xls` calls them through `PtgNameX` into an add-in `SupBook`'s `ExternName` list.
 * - **Everything else** (`IFERROR`, `SUMIFS`, the `CUBE*` family, every true future function) is a `PtgName` to a
 *   hidden `_xlfn.` macro name, then `PtgFuncVar` with `iftab` 0x00FF — the same shape BIFF12 uses for future
 *   functions, which is why the BIFF12 encoder is asked to write them as `_xlfn.` calls in the first place.
 *
 * Both are planned before any formula is encoded ({@link parseBiff8Formula} reports what a formula needs), because
 * a name index has to be stable across the whole workbook.
 *
 * ## Failure
 *
 * Anything without a BIFF8 form — a structured reference, a reference past row 65,536 or column IV, a string literal
 * over 255 characters, a dynamic-array operator — throws `ExcelUnsupportedFeatureError` naming it. The caller writes
 * the cell's cached value and reports the formula.
 */
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { isLambdaParameter, toFileFormula } from "@excel/utils/future-functions";
import { shortXlUnicodeString } from "@excel/xls/biff/writer";
import { builtInId, type FormulaRole } from "@excel/xlsb/formula/operand-classes";
import {
  encodeFormulaAst,
  futureFunctionStubName,
  isUserFunction,
  type PtgContext
} from "@excel/xlsb/formula/ptg";
import { NodeType, type AstNode } from "@formula/syntax/ast";
import type { FormulaLayout } from "@formula/syntax/layout";
import { parseWithLayout } from "@formula/syntax/parser";
import { tokenizeWithGaps } from "@formula/syntax/tokenizer";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** Rows and columns a BIFF8 sheet has. */
export const BIFF8_MAX_ROWS = 65_536;
export const BIFF8_MAX_COLUMNS = 256;

/** The last `iftab` BIFF8's `Ftab` defines — `RTD`. */
const LAST_BIFF8_FUNCTION_ID = 379;
/** The Analysis ToolPak's range in the BIFF12 `Ftab`: an add-in in BIFF8. The `CUBE*` ids inside it are not. */
const ANALYSIS_TOOLPAK_IDS = { first: 384, last: 476 } as const;

/** The BIFF12 limits a whole-row or whole-column reference is pinned to, and the BIFF8 ones they become. */
const XLSB_LAST_ROW = 0xfffff;
const XLSB_LAST_COLUMN = 0x3fff;

/**
 * The longest token stream a BIFF8 formula holds: [MS-XLS] `CellParsedFormula.cce` "MUST be less than or equal to
 * 1800". Applied to every formula encoded here — names, conditional formats and validations as well — since a
 * longer one is beyond what Excel 97–2003 builds anywhere.
 */
const BIFF8_MAX_FORMULA_BYTES = 1800;
/**
 * Excel 97–2003's limits on a function call: thirty arguments, and functions nested at most seven levels inside the
 * outermost one. Excel's own "Save as Excel 97–2003" does not write a formula over either — its compatibility
 * checker says such formulas "will not be saved and will be converted to #VALUE! errors" — so neither does this.
 * Measured with Excel for Mac 16 saving as Excel 97–2004: `SUM` of 30 arguments and eight nested `ABS` calls
 * survive, 31 arguments and nine nested calls are written as `#VALUE!`.
 */
const BIFF8_MAX_ARGUMENTS = 30;
const BIFF8_MAX_NESTING = 7;

/** How BIFF8 calls a function. */
type Biff8FunctionRoute = "native" | "addin" | "macro";

/** A formula parsed for BIFF8, and what its calls need from the workbook. */
interface Biff8FormulaPlan {
  readonly ast: AstNode;
  readonly layout: FormulaLayout;
  /** `_xlfn.` macro names the formula calls through — hidden `Lbl` records. */
  readonly macroNames: readonly string[];
  /** Analysis ToolPak functions the formula calls, by their bare name — add-in `ExternName` records. */
  readonly addinNames: readonly string[];
}

/** What a BIFF8 formula is encoded against. */
export interface Biff8FormulaContext {
  /**
   * The BIFF12 encoder's context. Its `definedNames` are the workbook's `Lbl` records in order, followed by one
   * `_xlfn.` entry per add-in function — those trailing entries are never written as names; {@link addins} turns a
   * `PtgName` to one into the `PtgNameX` BIFF8 needs.
   */
  readonly ptg: PtgContext;
  /** One-based index into `ptg.definedNames` → the `PtgNameX` that replaces a `PtgName` to it. */
  readonly addins: ReadonlyMap<number, { readonly ixti: number; readonly index: number }>;
}

/** An encoded BIFF8 formula. */
export interface Biff8Formula {
  readonly rgce: Uint8Array;
  readonly extra: Uint8Array;
  /**
   * Whether a reference to another sheet has a relative axis. Such a reference stores a position, so it means what
   * it says only where the formula is read as positions — not in a data validation, whose relative axes are offsets.
   */
  readonly relative3d?: boolean;
}

/** How `name` (as written in a formula) is called in BIFF8. */
function biff8FunctionRoute(name: string): Biff8FunctionRoute {
  const id = builtInId(name);
  if (id === undefined) {
    return "macro";
  }
  if (id <= LAST_BIFF8_FUNCTION_ID) {
    return "native";
  }
  return id >= ANALYSIS_TOOLPAK_IDS.first &&
    id <= ANALYSIS_TOOLPAK_IDS.last &&
    !name.toUpperCase().startsWith("CUBE")
    ? "addin"
    : "macro";
}

/**
 * Parse `text` for BIFF8: the tree the BIFF12 encoder will be handed — every call BIFF8 cannot name by `iftab`
 * spelled as the `_xlfn.` call that routes it through a name — and the names it needs.
 */
export function parseBiff8Formula(text: string): Biff8FormulaPlan {
  const { tokens, gaps } = tokenizeWithGaps(toFileFormula(text));
  gaps[0] = "";
  const { ast, layout } = parseWithLayout(tokens, gaps);
  const macroNames = new Set<string>();
  const addinNames = new Set<string>();
  visit(ast, node => {
    if (node.type === NodeType.UnaryOp && (node.op === "@" || node.op === "#")) {
      macroNames.add(node.op === "@" ? "_xlfn.SINGLE" : "_xlfn.ANCHORARRAY");
      return;
    }
    if (node.type !== NodeType.FunctionCall) {
      return;
    }
    if (isUserFunction(node.name) || isLambdaParameter(node.name)) {
      return;
    }
    const route = biff8FunctionRoute(node.name);
    if (route === "native") {
      return;
    }
    // Renamed in place: the tree is this call's own, and the layout is keyed by node identity, so it still applies.
    const bare = node.name.toUpperCase();
    node.name = futureFunctionStubName(node.name);
    if (route === "addin") {
      addinNames.add(bare);
    } else {
      macroNames.add(node.name);
    }
  });
  return { ast, layout, macroNames: [...macroNames], addinNames: [...addinNames] };
}

/** The `_xlfn.` name an add-in function is routed through in the BIFF12 encoder's name list. */
export function addinStubName(bare: string): string {
  return futureFunctionStubName(bare);
}

/** Encode a parsed formula for BIFF8. */
function encodeBiff8Plan(
  plan: Biff8FormulaPlan,
  context: Biff8FormulaContext,
  where: string,
  role?: FormulaRole
): Biff8Formula {
  checkCallLimits(plan.ast, where);
  const encoded = encodeFormulaAst(
    plan.ast,
    role === undefined ? context.ptg : { ...context.ptg, role },
    where,
    plan.layout
  );
  const formula = transcodeRgce(encoded.rgce, encoded.extra, context.addins, where);
  if (formula.rgce.length > BIFF8_MAX_FORMULA_BYTES) {
    unsupported(
      where,
      `a formula of ${formula.rgce.length} bytes, more than the ${BIFF8_MAX_FORMULA_BYTES} an .xls formula holds`
    );
  }
  return formula;
}

/** Refuse a call over {@link BIFF8_MAX_ARGUMENTS} arguments or nested deeper than {@link BIFF8_MAX_NESTING}. */
function checkCallLimits(ast: AstNode, where: string): void {
  const walk = (node: AstNode, depth: number): void => {
    let inner = depth;
    if (node.type === NodeType.FunctionCall) {
      if (node.args.length > BIFF8_MAX_ARGUMENTS) {
        unsupported(
          where,
          `${node.name.replace(/^_xlfn\./i, "")} with ${node.args.length} arguments, more than the ${BIFF8_MAX_ARGUMENTS} Excel 97–2003 allows`
        );
      }
      inner = depth + 1;
      if (inner > BIFF8_MAX_NESTING + 1) {
        unsupported(
          where,
          `functions nested more than ${BIFF8_MAX_NESTING} levels deep, more than Excel 97–2003 allows`
        );
      }
    }
    forEachChild(node, child => walk(child, inner));
  };
  walk(ast, 0);
}

/** Encode formula text for BIFF8 — {@link parseBiff8Formula} then {@link encodeBiff8Plan}. */
export function encodeBiff8Formula(
  text: string,
  context: Biff8FormulaContext,
  where: string,
  role?: FormulaRole
): Biff8Formula {
  return encodeBiff8Plan(parseBiff8Formula(text), context, where, role);
}

/** A formula's `PtgExp` — the token a cell of an array formula holds in place of its expression. */
export function encodePtgExp(row: number, column: number): Uint8Array {
  return new BinaryWriter().writeUint8(0x01).writeUint16(row).writeUint16(column).toUint8Array();
}

function visit(node: AstNode, callback: (node: AstNode) => void): void {
  callback(node);
  forEachChild(node, child => visit(child, callback));
}

function forEachChild(node: AstNode, callback: (child: AstNode) => void): void {
  for (const value of Object.values(node)) {
    if (Array.isArray(value)) {
      for (const item of value) {
        if (Array.isArray(item)) {
          item.forEach(inner => isNode(inner) && callback(inner));
        } else if (isNode(item)) {
          callback(item);
        }
      }
    } else if (isNode(value)) {
      callback(value);
    }
  }
}

function isNode(value: unknown): value is AstNode {
  return typeof value === "object" && value !== null && "type" in value;
}

function unsupported(where: string, what: string): never {
  throw new ExcelUnsupportedFeatureError(`Write XLS formula at ${where}`, what);
}

// =============================================================================
// Transcoding
// =============================================================================

/** One BIFF12 token, re-laid for BIFF8. */
interface Token {
  readonly oldStart: number;
  readonly oldEnd: number;
  /** The BIFF8 bytes; a fix-up below may still patch them. */
  readonly bytes: Uint8Array;
  /** Applied once every token's new position is known. */
  readonly fix?: (bytes: DataView, newPosition: (old: number) => number, newStart: number) => void;
}

/**
 * Re-lay a BIFF12 `Rgce`/`RgbExtra` pair as BIFF8 — see the module comment.
 *
 * `addins` turns a `PtgName` to an add-in stub into the `PtgNameX` an `.xls` calls it through.
 */
export function transcodeRgce(
  rgce: Uint8Array,
  extra: Uint8Array,
  addins: ReadonlyMap<number, { readonly ixti: number; readonly index: number }>,
  where: string
): Biff8Formula {
  const view = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const tokens: Token[] = [];
  /** The `RgbExtra` structures in token order: arrays and mem areas each have one. */
  const extraKinds: ("array" | "mem")[] = [];
  let relative3d = false;
  let at = 0;
  const need = (count: number): void => {
    if (at + count > rgce.length) {
      unsupported(where, "a token stream that ends inside a token");
    }
  };
  while (at < rgce.length) {
    const start = at;
    const raw = rgce[at++]!;
    const push = (bytes: Uint8Array, fix?: Token["fix"]): void => {
      tokens.push({ oldStart: start, oldEnd: at, bytes, ...(fix === undefined ? {} : { fix }) });
    };
    const copy = (count: number): void => {
      need(count);
      at += count;
      push(rgce.slice(start, at));
    };
    // A `PtgMem*` token: its `cce` is the length of the subexpression after it, re-measured once laid out.
    const memToken = (ptg: number, size: number, cce: number): void => {
      const subStart = at;
      const bytes = new Uint8Array(1 + size);
      bytes[0] = ptg;
      push(bytes, (out, newPosition, newStart) => {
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
          unsupported(where, raw === 0x01 ? "a shared-formula reference" : "a data table");
          break;
        case 0x17: {
          need(2);
          const length = view.getUint16(at, true);
          need(2 + length * 2);
          let text = "";
          for (let index = 0; index < length; index++) {
            text += String.fromCharCode(view.getUint16(at + 2 + index * 2, true));
          }
          at += 2 + length * 2;
          if (length > 0xff) {
            unsupported(where, "a string literal longer than 255 characters");
          }
          push(concatUint8Arrays([Uint8Array.of(0x17), shortXlUnicodeString(text)]));
          break;
        }
        case 0x18:
          unsupported(where, "a structured reference");
          break;
        case 0x19:
          transcodeAttribute();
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
          unsupported(where, `token 0x${raw.toString(16)}`);
      }
      continue;
    }
    const tokenClass = raw & 0x60;
    const base = raw & 0x1f;
    switch (base) {
      case 0x00: // PtgArray: fourteen unused bytes in BIFF12, seven in BIFF8.
        need(14);
        at += 14;
        extraKinds.push("array");
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(7)]));
        break;
      case 0x01: {
        need(2);
        const id = view.getUint16(at, true) & 0x7fff;
        checkFunction(id, where);
        copy(2);
        break;
      }
      case 0x02: {
        need(3);
        // BIFF8's `cparams` is seven bits, the eighth being `fPrompt`.
        if (rgce[at]! > 0x7f) {
          unsupported(where, `a call with ${rgce[at]} arguments, more than BIFF8 can count`);
        }
        const id = view.getUint16(at + 1, true) & 0x7fff;
        if (id !== 0xff) {
          checkFunction(id, where);
        }
        copy(3);
        break;
      }
      case 0x03: {
        need(4);
        const index = view.getUint32(at, true);
        at += 4;
        const addin = addins.get(index);
        if (addin !== undefined) {
          push(
            new BinaryWriter()
              .writeUint8(0x19 | tokenClass)
              .writeUint16(addin.ixti)
              .writeUint16(addin.index)
              .writeUint16(0)
              .toUint8Array()
          );
          break;
        }
        if (index > 0xffff) {
          unsupported(where, "a defined name past the 65,535th");
        }
        push(new BinaryWriter().writeUint8(raw).writeUint16(index).writeUint16(0).toUint8Array());
        break;
      }
      case 0x04: // PtgRef
        need(6);
        push(
          new BinaryWriter()
            .writeUint8(raw)
            .writeUint16(row(view.getUint32(at, true), false, where))
            .writeUint16(column(view.getUint16(at + 4, true), false, where))
            .toUint8Array()
        );
        at += 6;
        break;
      case 0x05: // PtgArea
        need(12);
        push(concatUint8Arrays([Uint8Array.of(raw), area(view, at, where)]));
        at += 12;
        break;
      case 0x06: // PtgMemArea: unused u32, cce u16; its areas are in RgbExtra.
      case 0x07: // PtgMemErr
      case 0x08: // PtgMemNoMem
        need(6);
        if (base === 0x06) {
          extraKinds.push("mem");
        }
        at += 6;
        memToken(raw, 6, view.getUint16(at - 2, true));
        break;
      case 0x09: // PtgMemFunc: cce u16
        need(2);
        at += 2;
        memToken(raw, 2, view.getUint16(at - 2, true));
        break;
      case 0x0a: // PtgRefErr: six unused bytes in BIFF12, four in BIFF8.
        need(6);
        at += 6;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(4)]));
        break;
      case 0x0b: // PtgAreaErr: twelve, eight.
        need(12);
        at += 12;
        push(concatUint8Arrays([Uint8Array.of(raw), new Uint8Array(8)]));
        break;
      case 0x0c: // PtgRefN
        need(6);
        push(
          new BinaryWriter()
            .writeUint8(raw)
            .writeBytes(
              relativeCorner(view.getUint32(at, true), view.getUint16(at + 4, true), where)
            )
            .toUint8Array()
        );
        at += 6;
        break;
      case 0x0d: {
        // PtgAreaN
        need(12);
        const first = relativeCorner(view.getUint32(at, true), view.getUint16(at + 8, true), where);
        const last = relativeCorner(
          view.getUint32(at + 4, true),
          view.getUint16(at + 10, true),
          where
        );
        push(
          concatUint8Arrays([
            Uint8Array.of(raw),
            first.subarray(0, 2),
            last.subarray(0, 2),
            first.subarray(2, 4),
            last.subarray(2, 4)
          ])
        );
        at += 12;
        break;
      }
      case 0x19: {
        // PtgNameX: ixti u16, name index u32 → ixti u16, name index u16, reserved u16.
        need(6);
        const ixti = view.getUint16(at, true);
        const index = view.getUint32(at + 2, true);
        if (index > 0xffff) {
          unsupported(where, "a defined name past the 65,535th");
        }
        at += 6;
        push(
          new BinaryWriter()
            .writeUint8(raw)
            .writeUint16(ixti)
            .writeUint16(index)
            .writeUint16(0)
            .toUint8Array()
        );
        break;
      }
      case 0x1a: // PtgRef3d
        need(8);
        relative3d ||= (view.getUint16(at + 6, true) & 0xc000) !== 0;
        push(
          new BinaryWriter()
            .writeUint8(raw)
            .writeUint16(view.getUint16(at, true))
            .writeUint16(row(view.getUint32(at + 2, true), false, where))
            .writeUint16(column(view.getUint16(at + 6, true), false, where))
            .toUint8Array()
        );
        at += 8;
        break;
      case 0x1b: // PtgArea3d
        need(14);
        relative3d ||=
          ((view.getUint16(at + 10, true) | view.getUint16(at + 12, true)) & 0xc000) !== 0;
        push(
          concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), area(view, at + 2, where)])
        );
        at += 14;
        break;
      case 0x1c: // PtgRefErr3d
        need(8);
        push(concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), new Uint8Array(4)]));
        at += 8;
        break;
      case 0x1d: // PtgAreaErr3d
        need(14);
        push(concatUint8Arrays([Uint8Array.of(raw), rgce.slice(at, at + 2), new Uint8Array(8)]));
        at += 14;
        break;
      default:
        unsupported(where, `token 0x${raw.toString(16)}`);
    }
  }

  function transcodeAttribute(): void {
    const start = at - 1;
    need(1);
    const flags = rgce[at]!;
    if ((flags & 0x40) !== 0) {
      // PtgAttrSpace / PtgAttrSpaceSemi: type and count, the same two bytes in both.
      need(3);
      at += 3;
      tokens.push({ oldStart: start, oldEnd: at, bytes: rgce.slice(start, at) });
      return;
    }
    if ((flags & 0x04) !== 0) {
      // PtgAttrChoose: the count, then count + 1 offsets measured from the start of the offset table.
      need(3);
      const count = view.getUint16(at + 1, true);
      need(3 + (count + 1) * 2);
      const tableStart = at + 3;
      const offsets: number[] = [];
      for (let index = 0; index <= count; index++) {
        offsets.push(view.getUint16(tableStart + index * 2, true));
      }
      at = tableStart + (count + 1) * 2;
      tokens.push({
        oldStart: start,
        oldEnd: at,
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
    if ((flags & 0x80) !== 0 || (flags & 0x3b) === 0) {
      unsupported(where, `the attribute token 0x${flags.toString(16)}`);
    }
    need(3);
    const offset = view.getUint16(at + 1, true);
    at += 3;
    const end = at;
    // `PtgAttrIf` and `PtgAttrGoto` jump a distance measured from their own end; the others carry nothing positional.
    const jumps = (flags & 0x0a) !== 0;
    tokens.push({
      oldStart: start,
      oldEnd: end,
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

  // Lay the tokens out, then apply the fix-ups against the final positions.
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
    // A position inside a token keeps its distance from the token's start. Only the function tokens are aimed into
    // (a `PtgAttrGoto` lands one byte before the end of its call), and those are the same width in both versions.
    return newStarts[low]! + Math.min(old - token.oldStart, token.bytes.length - 1);
  };
  const out = new Uint8Array(size);
  tokens.forEach((token, index) => out.set(token.bytes, newStarts[index]!));
  const outView = new DataView(out.buffer);
  tokens.forEach((token, index) => token.fix?.(outView, newPosition, newStarts[index]!));
  return {
    rgce: out,
    extra: transcodeExtra(extra, extraKinds, where),
    ...(relative3d ? { relative3d } : {})
  };
}

function checkFunction(id: number, where: string): void {
  if (id > LAST_BIFF8_FUNCTION_ID) {
    unsupported(where, `function ${id}, which BIFF8 has no id for`);
  }
}

/** A BIFF12 row as a BIFF8 one; `lastOfArea` lets the sheet's last row map onto BIFF8's last. */
function row(value: number, lastOfArea: boolean, where: string): number {
  if (lastOfArea && value === XLSB_LAST_ROW) {
    return BIFF8_MAX_ROWS - 1;
  }
  if (value >= BIFF8_MAX_ROWS) {
    unsupported(where, `a reference to row ${value + 1}, past the 65,536 rows of an .xls sheet`);
  }
  return value;
}

/** A BIFF12 `ColRelShort` as a BIFF8 `ColRelU`: the two flags kept, the column narrowed to eight bits. */
function column(value: number, lastOfArea: boolean, where: string): number {
  const flags = value & 0xc000;
  const index = value & 0x3fff;
  if (lastOfArea && index === XLSB_LAST_COLUMN) {
    return flags | (BIFF8_MAX_COLUMNS - 1);
  }
  if (index >= BIFF8_MAX_COLUMNS) {
    unsupported(where, `a reference to column ${index + 1}, past column IV of an .xls sheet`);
  }
  return flags | index;
}

/** A BIFF12 `RgceArea` (four rows/columns) as a BIFF8 one. A whole row or column stays whole. */
function area(view: DataView, at: number, where: string): Uint8Array {
  const firstRow = view.getUint32(at, true);
  const lastRow = view.getUint32(at + 4, true);
  const firstColumn = view.getUint16(at + 8, true);
  const lastColumn = view.getUint16(at + 10, true);
  const wholeColumn = firstRow === 0 && lastRow === XLSB_LAST_ROW;
  const wholeRow = (firstColumn & 0x3fff) === 0 && (lastColumn & 0x3fff) === XLSB_LAST_COLUMN;
  return new BinaryWriter()
    .writeUint16(row(firstRow, false, where))
    .writeUint16(row(lastRow, wholeColumn, where))
    .writeUint16(column(firstColumn, false, where))
    .writeUint16(column(lastColumn, wholeRow, where))
    .toUint8Array();
}

/**
 * One corner of a relative (`PtgRefN`/`PtgAreaN`) reference: a relative axis is an offset, which BIFF12 stores
 * wrapped at 20 bits (rows) and 14 bits (columns) and BIFF8 at 16 and 8.
 */
function relativeCorner(rowValue: number, columnValue: number, where: string): Uint8Array {
  const rowRelative = (columnValue & 0x8000) !== 0;
  const columnRelative = (columnValue & 0x4000) !== 0;
  const rowOffset = rowRelative ? signExtend(rowValue, 20) : rowValue;
  const columnOffset = columnRelative ? signExtend(columnValue & 0x3fff, 14) : columnValue & 0x3fff;
  if (rowRelative ? Math.abs(rowOffset) >= BIFF8_MAX_ROWS : rowOffset >= BIFF8_MAX_ROWS) {
    unsupported(where, "a relative reference past the rows of an .xls sheet");
  }
  if (
    columnRelative ? Math.abs(columnOffset) >= BIFF8_MAX_COLUMNS : columnOffset >= BIFF8_MAX_COLUMNS
  ) {
    unsupported(where, "a relative reference past the columns of an .xls sheet");
  }
  return new BinaryWriter()
    .writeUint16(rowOffset & 0xffff)
    .writeUint16((columnValue & 0xc000) | (columnOffset & 0xff))
    .toUint8Array();
}

function signExtend(value: number, bits: number): number {
  const sign = 1 << (bits - 1);
  return (value & (sign - 1)) - (value & sign);
}

/**
 * The `RgbExtra` structures, re-laid in token order: a `PtgExtraArray` per array constant and a `PtgExtraMem` per
 * `PtgMemArea`.
 */
function transcodeExtra(
  extra: Uint8Array,
  kinds: readonly ("array" | "mem")[],
  where: string
): Uint8Array {
  if (kinds.length === 0) {
    return new Uint8Array(0);
  }
  const view = new DataView(extra.buffer, extra.byteOffset, extra.byteLength);
  const out = new BinaryWriter();
  let at = 0;
  const need = (count: number): void => {
    if (at + count > extra.length) {
      unsupported(where, "an RgbExtra shorter than its tokens");
    }
  };
  for (const kind of kinds) {
    if (kind === "mem") {
      need(4);
      const count = view.getUint32(at, true);
      at += 4;
      need(count * 16);
      out.writeUint16(count);
      for (let index = 0; index < count; index++) {
        const base = at + index * 16;
        const wholeColumn =
          view.getUint32(base, true) === 0 && view.getUint32(base + 4, true) === XLSB_LAST_ROW;
        const wholeRow =
          view.getUint32(base + 8, true) === 0 &&
          view.getUint32(base + 12, true) === XLSB_LAST_COLUMN;
        out
          .writeUint16(row(view.getUint32(base, true), false, where))
          .writeUint16(row(view.getUint32(base + 4, true), wholeColumn, where))
          .writeUint16(column(view.getUint32(base + 8, true), false, where))
          .writeUint16(column(view.getUint32(base + 12, true), wholeRow, where));
      }
      at += count * 16;
      continue;
    }
    need(8);
    const rows = view.getUint32(at, true);
    const columns = view.getUint32(at + 4, true);
    at += 8;
    if (rows < 1 || columns < 1 || rows > BIFF8_MAX_ROWS || columns > BIFF8_MAX_COLUMNS) {
      unsupported(where, `an array constant of ${rows}×${columns}`);
    }
    out.writeUint8(columns - 1).writeUint16(rows - 1);
    for (let index = 0; index < rows * columns; index++) {
      need(1);
      const kindByte = extra[at++]!;
      switch (kindByte) {
        case 0x00:
          need(8);
          out.writeUint8(0x01).writeBytes(extra.slice(at, at + 8));
          at += 8;
          break;
        case 0x01: {
          need(2);
          const length = view.getUint16(at, true);
          need(2 + length * 2);
          let text = "";
          for (let char = 0; char < length; char++) {
            text += String.fromCharCode(view.getUint16(at + 2 + char * 2, true));
          }
          at += 2 + length * 2;
          const high = [...text].some(char => char.charCodeAt(0) > 0xff);
          out
            .writeUint8(0x02)
            .writeUint16(text.length)
            .writeUint8(high ? 1 : 0);
          for (let char = 0; char < text.length; char++) {
            if (high) {
              out.writeUint16(text.charCodeAt(char));
            } else {
              out.writeUint8(text.charCodeAt(char));
            }
          }
          break;
        }
        case 0x02:
          need(1);
          out.writeUint8(0x04).writeUint8(extra[at]!).writeZeros(7);
          at += 1;
          break;
        case 0x04:
          need(4);
          out.writeUint8(0x10).writeUint8(extra[at]!).writeZeros(7);
          at += 4;
          break;
        default:
          unsupported(where, `an array element of kind 0x${kindByte.toString(16)}`);
      }
    }
  }
  return out.toUint8Array();
}
