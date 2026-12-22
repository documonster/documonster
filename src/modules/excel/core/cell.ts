import type { ColumnData } from "@excel/core/column";
import { dataValidationAdd, dataValidationFind } from "@excel/core/data-validations";
import {
  definedNamesAddCell,
  definedNamesGetNamesEx,
  definedNamesRemoveAllNames,
  definedNamesRemoveEx
} from "@excel/core/defined-names";
import type { ValueType, FormulaType } from "@excel/core/enums";
import { Enums } from "@excel/core/enums";
import type { LinkValueKind, SheetHyperlink } from "@excel/core/hyperlink";
import {
  carriesLinkOnValue,
  linkDestination,
  linkFromDestination,
  setCellLink,
  sheetLinkAt
} from "@excel/core/hyperlink";
import { findMergeAt, sheetMerges } from "@excel/core/merge-index";
import { isNoteData, noteCreate, noteFromModel, noteModel } from "@excel/core/note";
import type { NoteData } from "@excel/core/note";
import type { RowData } from "@excel/core/row";
import {
  EMPTY_CELL_STYLE,
  invalidateSharedCellStyle,
  sharedCellContainer,
  sharedCellFacet
} from "@excel/core/style-sharing";
import {
  isTemporalPlainValue,
  partsToTemporal,
  temporalKindOf,
  temporalRefusal,
  temporalToParts
} from "@excel/core/temporal";
import type { TemporalKind, TemporalPlainValue } from "@excel/core/temporal";
import type { Workbook } from "@excel/core/workbook";
import type { Worksheet } from "@excel/core/worksheet";
import { ExcelArgumentError, ExcelError, ExcelInvalidValueTypeError } from "@excel/errors";
import type {
  Style,
  DecodedAddress,
  NumFmt,
  Font,
  Alignment,
  Protection,
  Borders,
  Fill,
  CellRichTextValue,
  CellErrorValue,
  DataValidationRule,
  CellValue,
  CellValueInput,
  CellHyperlinkValue,
  CellHyperlinkValueInput,
  CellFormulaHyperlinkValue,
  CellCheckboxValue,
  RichText
} from "@excel/types";
import type { DateFormatKind } from "@excel/utils/cell-format";
import { dateFormatKind, getCellDisplayLayout, getCellDisplayText } from "@excel/utils/cell-format";
import { colCache } from "@excel/utils/col-cache";
import { copyPlain } from "@excel/utils/copy-plain";
import { copyKeptValues, copyStyle, copyStyleFacet } from "@excel/utils/copy-style";
import { shownCodeOfNumFmtId } from "@excel/utils/display-locale";
import type { ExcelDisplayLocale } from "@excel/utils/display-locale";
import { basedOnFormat, withInheritedFacets } from "@excel/utils/inherited-format";
import { numFmtCode } from "@excel/utils/num-fmt-code";
import { assignNumFmtId, numFmtIdOf, unrecognizedNumFmtId } from "@excel/utils/num-fmt-id";
import { slideFormula } from "@excel/utils/shared-formula";
import { isStoredOrdinaryFormula, markStoredOrdinaryFormula } from "@excel/utils/stored-formulas";
import type { ExcelDateTimeParts } from "@utils/excel-serial";
import {
  isExcelPhantomDay,
  partsToSerial,
  partsToUtcDate,
  serialToParts,
  utcDateToParts
} from "@utils/excel-serial";
import type { NumberFormatLayout } from "@utils/number-format-render";
import type { DeepReadonly } from "@utils/types";
import { UNRECOGNIZED_KEY } from "@utils/unrecognized-values";
import { excelToDate } from "@utils/utils";

export type FormulaResult = string | number | boolean | Date | CellErrorValue;

export interface FormulaValueData {
  shareType?: string;
  ref?: string;
  formula?: string;
  sharedFormula?: string;
  result?: FormulaResult;
  date1904?: boolean;
  isDynamicArray?: boolean;
}

export interface NoteText {
  text: string;
  font?: Partial<Font>;
}

export interface NoteConfig {
  texts?: NoteText[];
  margins?: { insetmode?: string; inset?: number[] };
  protection?: { locked?: string; lockText?: string };
  editAs?: string;
  /** The box's anchor as a file stated it (a VML `x:Anchor`), kept as read; nothing writes it — `left` and `top` do. */
  anchor?: string;
  /** The box's width in points; absent, a new note's. */
  width?: number;
  /** The box's height in points; absent, a new note's. */
  height?: number;
  /**
   * Where the box's left edge is, in points from the left edge of the note's cell — negative to its left. Absent
   * (with `top`), the box is where Excel puts a new note's: a column right of the cell, a row above it. Measured from
   * the cell, so the box moves with its cell when rows or columns are inserted, as Excel moves it.
   */
  left?: number;
  /** Where the box's top edge is, in points from the top of the note's cell — negative above it. See `left`. */
  top?: number;
}

export interface NoteModel {
  type: string;
  note: NoteConfig;
  author?: string;
}

export interface CellModel {
  address: string;
  type: ValueType;
  value?:
    | number
    | string
    | boolean
    | Date
    | CellRichTextValue
    | CellErrorValue
    | CellHyperlinkValue;
  style?: Partial<Style>;
  comment?: NoteModel;
  text?: string;
  hyperlink?: string;
  tooltip?: string;
  master?: string;
  shareType?: string;
  ref?: string;
  formula?: string;
  sharedFormula?: string;
  result?: FormulaResult;
  richText?: CellRichTextValue | RichText[];
  sharedString?: number;
  error?: CellErrorValue;
  rawValue?: unknown;
  isDynamicArray?: boolean;
}

// Internal interface for Value type objects (value-boxing representation).
interface ICellValue {
  model: CellModel;
  value: CellValue;
  type: ValueType;
  effectiveType: ValueType;
  address: string;
  formula?: string;
  result?: FormulaResult;
  formulaType?: FormulaType;
  hyperlink?: string;
  master?: CellData;
  text?: string;
  release(): void;
  toCsvString(): string;
  toString(): string;
  isMergedTo?(master: CellData): boolean;
}

/** @deprecated Use `CellValue`. Removed in 1.0. */
export type CellValueType = CellValue;
/** @deprecated Use `CellValueInput`. Removed in 1.0. */
export type CellValueInputType = CellValueInput;

/**
 * The style facets that are objects, and therefore the ones that can be shared by
 * reference or need copying. `numFmt` and `styleName` are primitives.
 */
const OBJECT_FACETS = ["font", "alignment", "protection", "border", "fill"] as const;

function hasOwnKeys(v: unknown): boolean {
  return !!v && (typeof v !== "object" || Object.keys(v as object).length > 0);
}

function flattenRichText(runs: readonly RichText[]): string {
  let out = "";
  for (const run of runs) {
    if (run && typeof run.text === "string") {
      out += run.text;
    }
  }
  return out;
}

interface NormalizedHyperlink extends CellHyperlinkValue {
  text: string;
  hyperlink: string;
}

function normalizeHyperlinkValue(value: CellHyperlinkValueInput): NormalizedHyperlink {
  let text: string;
  let richText: RichText[] | undefined;
  if (Array.isArray(value.richText) && value.richText.length > 0) {
    richText = value.richText;
    text = flattenRichText(richText);
  } else {
    text = typeof value.text === "string" ? value.text : "";
  }
  const out: NormalizedHyperlink = {
    text,
    hyperlink: typeof value.hyperlink === "string" ? value.hyperlink : ""
  };
  if (richText) {
    out.richText = richText;
  }
  if (typeof value.tooltip === "string" && value.tooltip.length > 0) {
    out.tooltip = value.tooltip;
  }
  return out;
}

const Types = Enums.ValueType;

/**
 * Plain-data cell record. The entire state of a cell — no class. All
 * operations are free functions in the {@link Cell} namespace. The `_value`
 * field holds an internal value-boxing object (the polymorphic Value
 * representation); it is an implementation detail not exposed to consumers.
 */
export interface CellData {
  row: RowData;
  column: ColumnData;
  address: string;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _value: ICellValue;
  /**
   * The cell's effective style.
   *
   * Its object facets (`font`, `border`, `fill`, `alignment`, `protection`) may be
   * **shared and frozen** — a cell covered by a styled row or column points at one
   * snapshot of that owner's facets rather than holding a copy, so a large sheet does
   * not pay for the same style once per cell. Read them freely; do not mutate them,
   * which throws.
   *
   * To change a facet, go through `Cell.setStyle` / `Cell.set*`, or take a copy the
   * cell owns from `Cell.getStyle` / `Cell.get*` and mutate that. See
   * `core/style-sharing.ts` for the full contract.
   */
  style: Partial<Style>;
  /**
   * @internal Set while `style`'s facet objects may be shared — with the row or
   * column snapshot the cell inherited from, with sibling cells sharing that same
   * snapshot, or with a caller who passed the facet to a setter. Handing a facet
   * out then has to give the cell its own copy first; see {@link cellOwnStyle}.
   */
  _sharedStyle?: boolean;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _mergeCount: number;
  /** @deprecated Internal state, not part of the API. Removed from the published type in 1.0. */
  _comment?: NoteData;
  /**
   * Internal ownership marker for a formula spill ghost.
   * @deprecated Internal state, not part of the API. Removed from the published type in 1.0.
   */
  _formulaGhostOwner?: string;
}

/** Whether a row's or column's own style sets anything: whether it has a format of its own. */
export function styleHasFormat(style: Partial<Style> | undefined): boolean {
  return (
    style !== undefined &&
    (style.styleName !== undefined ||
      style.numFmt !== undefined ||
      numFmtIdOf(style) !== undefined ||
      hasOwnKeys(style.font) ||
      hasOwnKeys(style.fill) ||
      hasOwnKeys(style.border) ||
      hasOwnKeys(style.alignment) ||
      hasOwnKeys(style.protection))
  );
}

const NO_STYLE: Partial<Style> = Object.freeze({});

/**
 * The style a cell the sheet does not hold has, given its row's and its column's: **the row's, whole, when the row has
 * a format, else the column's** — what Excel shows such a cell in. Taking each facet from the row and the rest from
 * the column showed a cell under a bold row and a yellow column as both, where Excel shows it bold and unfilled. A
 * cell at such an intersection that has both is one the sheet holds: the row and column setters create it as Excel
 * does when either is formatted over the other (`coverFormattedColumns`, `coverFormattedRows`).
 */
export function mergeCellStyle(
  rowStyle: Partial<Style>,
  colStyle: Partial<Style>,
  style: Partial<Style>
): Partial<Style> {
  if (styleHasFormat(rowStyle)) {
    colStyle = NO_STYLE;
  }
  const styleName = (rowStyle && rowStyle.styleName) || (colStyle && colStyle.styleName);
  if (styleName) {
    style.styleName = styleName;
  }
  // A built-in format named by its id is the owner's format as much as a code is — see `num-fmt-id.ts` — so it
  // takes the code's place in the order: the row's, then the column's.
  const rowNumFmt = rowStyle && rowStyle.numFmt;
  const rowKeptId = rowNumFmt ? undefined : numFmtIdOf(rowStyle);
  const numFmt = rowNumFmt || (rowKeptId === undefined && colStyle && colStyle.numFmt);
  if (numFmt) {
    style.numFmt = numFmt;
  } else {
    const builtInId = rowKeptId ?? numFmtIdOf(colStyle);
    if (builtInId !== undefined) {
      assignNumFmtId(style, builtInId);
    }
  }
  // Object facets are taken from the owner's shared snapshot rather than deep-copied
  // per cell — see `style-sharing.ts`. Callers mark the cell `_sharedStyle`.
  //
  // Written out per facet rather than as a loop over a key list on purpose. This runs
  // once per cell created — the hottest path in the library — and a loop reads
  // `rowStyle[key]` through a variable, which V8 cannot inline the way it inlines
  // `rowStyle.font`. Measured on 20k `Cell.setValue` calls into unstyled rows and
  // columns, the loop cost 46% over this.
  if (hasOwnKeys(rowStyle.font)) {
    style.font = sharedCellFacet(rowStyle, "font");
  } else if (hasOwnKeys(colStyle.font)) {
    style.font = sharedCellFacet(colStyle, "font");
  }
  if (hasOwnKeys(rowStyle.alignment)) {
    style.alignment = sharedCellFacet(rowStyle, "alignment");
  } else if (hasOwnKeys(colStyle.alignment)) {
    style.alignment = sharedCellFacet(colStyle, "alignment");
  }
  if (hasOwnKeys(rowStyle.border)) {
    style.border = sharedCellFacet(rowStyle, "border");
  } else if (hasOwnKeys(colStyle.border)) {
    style.border = sharedCellFacet(colStyle, "border");
  }
  if (hasOwnKeys(rowStyle.fill)) {
    style.fill = sharedCellFacet(rowStyle, "fill");
  } else if (hasOwnKeys(colStyle.fill)) {
    style.fill = sharedCellFacet(colStyle, "fill");
  }
  if (hasOwnKeys(rowStyle.protection)) {
    style.protection = sharedCellFacet(rowStyle, "protection");
  } else if (hasOwnKeys(colStyle.protection)) {
    style.protection = sharedCellFacet(colStyle, "protection");
  }
  return style;
}

/**
 * Cell namespace — free functions over the plain-data {@link CellData}.
 * Replaces the former `Cell` class.
 */
export const CellTypes = Types;

export function cellCreate(row: RowData, column: ColumnData, address: string): CellData {
  if (!row || !column) {
    throw new ExcelError("A Cell needs a Row");
  }
  colCache.validateAddress(address);
  // `mergeCellStyle` builds and returns the cell's own style object in one pass, so
  // we set it directly rather than allocating a throwaway `{}` literal first.
  const cell = {
    row,
    column,
    address,
    style: mergeCellStyle(row.style, column.style, {}),
    // Declared here rather than assigned conditionally so every cell keeps one
    // hidden class. `mergeCellStyle` may have pointed a facet at the row's or
    // column's shared snapshot; the flag only claims it *may* have, and
    // `cellOwnStyle` is a cheap no-op when it did not.
    _sharedStyle: true,
    _mergeCount: 0,
    // Every field a cell is later given is declared up front. A property added after the literal does not fit the
    // object V8 allocated for it and costs a separate backing store — 40 bytes for every cell of a loaded sheet,
    // because `_value` is always assigned below and `cellSetModel` always assigns `_formulaGhostOwner`.
    _value: undefined as unknown as CellData["_value"],
    _comment: undefined,
    _formulaGhostOwner: undefined
  } as CellData;
  cell._value = Value.create(Types.Null, cell);
  return cell;
}

export function cellWorksheet(c: CellData): Worksheet {
  return c.row.worksheet;
}

export function cellWorkbook(c: CellData): Workbook {
  return c.row.worksheet._workbook;
}

export function cellDestroy(c: CellData): void {
  c.style = undefined!;
  c._value = undefined!;
  c.row = undefined!;
  c.column = undefined!;
  c.address = undefined!;
}

export function cellNumFmt(c: CellData): string | NumFmt | undefined {
  return c.style.numFmt;
}

/** Set the cell's number format code — `undefined` clears it — which replaces a built-in id it held. */
export function cellSetNumFmt(c: CellData, value: string | NumFmt | undefined): void {
  setFacet(ownStyleContainer(c), "numFmt", value);
}

export function cellFont(c: CellData): Partial<Font> | undefined {
  return c.style.font;
}

export function cellSetFont(c: CellData, value: Partial<Font> | undefined): void {
  ownStyleContainer(c).font = value;
  if (value !== null && typeof value === "object") {
    // Stored by reference, so the caller still holds it — see {@link cellSetStyle}.
    c._sharedStyle = true;
  }
}

export function cellAlignment(c: CellData): Partial<Alignment> | undefined {
  return c.style.alignment;
}

export function cellSetAlignment(c: CellData, value: Partial<Alignment> | undefined): void {
  ownStyleContainer(c).alignment = value;
  if (value !== null && typeof value === "object") {
    // Stored by reference, so the caller still holds it — see {@link cellSetStyle}.
    c._sharedStyle = true;
  }
}

export function cellBorder(c: CellData): Partial<Borders> | undefined {
  return c.style.border;
}

export function cellSetBorder(c: CellData, value: Partial<Borders> | undefined): void {
  ownStyleContainer(c).border = value;
  if (value !== null && typeof value === "object") {
    // Stored by reference, so the caller still holds it — see {@link cellSetStyle}.
    c._sharedStyle = true;
  }
}

export function cellFill(c: CellData): Fill | undefined {
  return c.style.fill;
}

export function cellSetFill(c: CellData, value: Fill | undefined): void {
  ownStyleContainer(c).fill = value;
  if (value !== null && typeof value === "object") {
    // Stored by reference, so the caller still holds it — see {@link cellSetStyle}.
    c._sharedStyle = true;
  }
}

export function cellProtection(c: CellData): Partial<Protection> | undefined {
  return c.style.protection;
}

export function cellSetProtection(c: CellData, value: Partial<Protection> | undefined): void {
  ownStyleContainer(c).protection = value;
  if (value !== null && typeof value === "object") {
    // Stored by reference, so the caller still holds it — see {@link cellSetStyle}.
    c._sharedStyle = true;
  }
}

/**
 * Give the cell its own style *container*, so it can be written to.
 *
 * A cell whose style came wholly from one source — every cell that loaded with a given
 * `styleId` — points at one shared container rather than holding a copy of it, which
 * is worth ~85 bytes per cell. The container is frozen, and **that is also the marker**:
 * no second flag is needed, and any write that forgets to come through here throws
 * instead of rewriting every cell that shares it.
 *
 * Only the container is unshared. The facets inside it stay shared until
 * {@link cellOwnStyle}, because replacing one facet is no reason to copy the rest.
 */
function ownStyleContainer(c: CellData): Partial<Style> {
  if (Object.isFrozen(c.style)) {
    c.style = { ...c.style };
  }
  return c.style;
}

/**
 * Give the cell its own copy of any facet it may be sharing, then return its style.
 *
 * This is the boundary that keeps "style isolation" true while cells share facets:
 * a facet may be shared with the row/column snapshot it was inherited from, with
 * sibling cells sharing that snapshot, or with a caller who handed it to a setter —
 * so anything that lets a caller reach a facet must come through here first.
 * `surface/` calls it on every reader that returns a facet; core internals and the
 * writers read `c.style` directly and never materialise, which is what keeps a
 * styled sheet's memory flat.
 *
 * Idempotent and allocation-free once the cell owns its facets.
 */
export function cellOwnStyle(c: CellData): Partial<Style> {
  if (c._sharedStyle) {
    c._sharedStyle = false;
    const style = ownStyleContainer(c);
    for (const key of OBJECT_FACETS) {
      const facet = style[key];
      if (facet) {
        style[key] = copyStyleFacet(key, facet) as never;
      }
    }
    copyKeptValues(style);
  }
  return ownStyleContainer(c);
}

/**
 * Give the cell the built-in number format `id` in place of a code — see `num-fmt-id.ts`. It is the cell's own
 * format, so a code or an id it held, or inherited from its row or column, is replaced.
 */
function cellAssignNumFmtId(c: CellData, id: number): void {
  replaceNumFmtById(ownStyleContainer(c), id);
}

/** Make the built-in `id` the number format of `style`, in place of the code or id it had. */
function replaceNumFmtById(style: Partial<Style>, id: number): void {
  delete style.numFmt;
  delete style.numFmtId;
  assignNumFmtId(style, id);
}

/**
 * Read the cell's full style record (numFmt / font / alignment / border / fill /
 * protection) **without** materialising it. Internal readers and the writers use
 * this; a public reader must use {@link cellOwnStyle}.
 */
export function cellGetStyle(c: CellData): Partial<Style> {
  return c.style;
}

/**
 * Merge a partial style into the cell's existing style. Its number format is its code or its built-in id
 * (`numFmtId`, or an unknown one a read set aside — see `num-fmt-id.ts`), whichever it states, and replaces the
 * cell's: a style `Cell.findStyle` handed out gives another cell the same format.
 */
export function cellSetStyle(c: CellData, style: Partial<Style>): void {
  if (style.numFmt !== undefined) {
    setFacet(ownStyleContainer(c), "numFmt", style.numFmt);
  } else {
    const builtInId = numFmtIdOf(style);
    if (builtInId !== undefined) {
      cellAssignNumFmtId(c, builtInId);
    }
  }
  if (style.styleName !== undefined) {
    ownStyleContainer(c).styleName = style.styleName;
  }
  // Object facets are stored by reference, so the caller — and any other cell set
  // from the same object — still holds them, and the cell has to be marked as
  // sharing. Before that flag existed, setting two cells from one style object
  // aliased them permanently: mutating `Cell.getStyle(a).font` changed the other
  // cell *and* the caller's object.
  //
  // Only mark when an object facet is actually stored. Marking unconditionally
  // meant that a `numFmt`-only update re-shared the cell, so the *next* read
  // re-copied facets the cell already owned privately — silently detaching a
  // reference the caller was still holding from an earlier `Cell.getStyle`.
  for (const key of OBJECT_FACETS) {
    const facet = style[key];
    if (facet !== undefined) {
      ownStyleContainer(c)[key] = facet as never;
      if (facet !== null && typeof facet === "object") {
        c._sharedStyle = true;
      }
    }
  }
}

/**
 * Point a cell's facet at `value` without copying it, and mark the cell as sharing.
 *
 * This is the row/column propagation path — once per cell per facet — and `value` is
 * the owner's shared snapshot, so every cell in a styled column ends up pointing at
 * one object instead of holding its own copy. {@link cellOwnStyle} separates a cell
 * again the moment a caller can reach the facet.
 *
 * The generic `K` keeps the key and value types linked — a widened `keyof Style` loop
 * variable would collapse the index type to the intersection of all facet types and
 * break assignment.
 */
export function setFacetShared<K extends keyof Style>(
  cell: CellData,
  key: K,
  value: Style[K] | undefined
): void {
  setFacet(ownStyleContainer(cell), key, value);
  cell._sharedStyle = true;
}

/**
 * Merge a partial style into a row's or column's own style, `owner`, and into every cell it already covers, which
 * `eachCell` visits — the body `rowSetStyle` and `columnSetStyle` share. Only what `style` states is applied. Its
 * number format is its code or its built-in id (`numFmtId`, or an unknown one a read set aside — `num-fmt-id.ts`),
 * which replaces the owner's and each cell's, so a style `Row.getStyle` handed out gives the same format back. The
 * set-aside values are not a facet, and are not copied over the owner's.
 *
 * The owner holds each facet by reference; the cells share one snapshot of it (`style-sharing.ts`), so a column of
 * 200k cells stores one copy rather than 200k. The cells are walked once for every facet, not once per facet.
 */
export function ownerSetStyle(
  owner: Partial<Style>,
  style: Partial<Style>,
  eachCell: (visit: (cell: CellData) => void) => void
): void {
  const keys = (Object.keys(style) as (keyof Style)[]).filter(
    k =>
      (k as string) !== UNRECOGNIZED_KEY &&
      style[k] !== undefined &&
      // Where `style` states both, the code is its format, as `cellSetStyle` takes it.
      !(k === "numFmtId" && style.numFmt !== undefined)
  );
  // An unknown built-in id a read set aside is not a key: it is set as the format, as `numFmtId` is.
  const builtInId =
    style.numFmt === undefined && style.numFmtId === undefined
      ? unrecognizedNumFmtId(style)
      : undefined;
  if (keys.length === 0 && builtInId === undefined) {
    return;
  }
  for (const k of keys) {
    setFacet(owner, k, style[k]);
  }
  if (builtInId !== undefined) {
    replaceNumFmtById(owner, builtInId);
  }
  invalidateSharedCellStyle(owner);
  const shared = keys.map(k => sharedCellFacet(owner, k));
  eachCell(cell => {
    for (let i = 0; i < keys.length; i++) {
      setFacetShared(cell, keys[i], shared[i]);
    }
    if (builtInId !== undefined) {
      cellAssignNumFmtId(cell, builtInId);
    }
  });
}

/**
 * Assign a single style facet onto `target` by reference (no clone). Companion
 * to {@link setFacetCloned}; the generic `K` exists for the same reason — to
 * keep the key/value index types linked across a `keyof Style` assignment.
 *
 * `numFmt` and `numFmtId` are one setting in two forms (`num-fmt-id.ts`): a code, cleared or not, replaces an id,
 * and an id replaces a code. Every setter comes through here, so a style the setters made never holds both; one
 * edited in place may, and then its code is its format.
 */
export function setFacet<K extends keyof Style>(
  target: Partial<Style>,
  key: K,
  value: Style[K] | undefined
): void {
  target[key] = value;
  if (key === "numFmt") {
    delete target.numFmtId;
  } else if (key === "numFmtId" && value !== undefined) {
    delete target.numFmt;
  }
}

export function cellCol(c: CellData): number {
  return c.column.number;
}

export function cellAbsoluteAddress(c: CellData): string {
  return `$${colCache.n2l(c.column.number)}$${c.row.number}`;
}

export function cellType(c: CellData): ValueType {
  return shownValue(c).type;
}

/**
 * The cell's value as it is stored, without the link a reader sees on it ({@link shownValue}) — for an edit that moves
 * values while the sheet's links move on their own (a splice), or that treats a linked formula as the formula it is.
 */
export function cellStoredValue(c: CellData): CellValue {
  return c._value.value;
}

/** The type of {@link cellStoredValue}: a linked text or formula cell is `String`, `RichText` or `Formula`. */
export function cellStoredType(c: CellData): ValueType {
  return c._value.type;
}

export function cellEffectiveType(c: CellData): ValueType {
  return shownValue(c).effectiveType;
}

export function cellToCsvString(c: CellData): string {
  return shownValue(c).toCsvString();
}

export function cellGetValue(c: CellData): CellValue {
  return shownValue(c).value;
}

/**
 * The cell's value as a public reader hands it out — the caller's own copy. {@link cellGetValue} is the stored value
 * itself, for the library's own reads; handing that out let an edit to a returned rich-text run, `Date` or error
 * object change the cell with none of `Cell.setValue`'s checks, while a hyperlink, formula or checkbox value was
 * already a fresh object — so whether an edit reached the cell depended on the kind of value.
 */
export function cellReadValue(c: CellData): CellValue {
  return ownValue(shownValue(c).value);
}

/**
 * The value box a reader sees. A cell's link is the sheet's (`WorksheetData._hyperlinks`), and the box the cell stores
 * is its plain value; a text or ordinary-formula cell under a link over that cell alone reads as the `{ text, hyperlink }`
 * form the cell model has always had (see `core/hyperlink.ts`), built here for the read. A sheet without links pays a
 * field check.
 */
function shownValue(c: CellData): ICellValue {
  const value = c._value;
  const links = c.row?.worksheet?._hyperlinks;
  if (links === undefined) {
    return value;
  }
  const type = value.type;
  if (type !== Types.String && type !== Types.RichText && type !== Types.Formula) {
    return value;
  }
  const link = cellCarriedLink(c);
  return link === undefined ? value : linkedValue(c, link);
}

/**
 * The sheet link `c`'s value reads as carrying ({@link carriesLinkOnValue}): one over `c` alone, when `c` holds text
 * or an ordinary formula. The link's own shape is asked first, so the value — whose formula case looks for
 * shared-formula dependents across the sheet — is only examined for a link a value could carry at all.
 */
export function cellCarriedLink(c: CellData): SheetHyperlink | undefined {
  const link = sheetLinkAt(c.row?.worksheet?._hyperlinks, c.row.number, c.column.number);
  return link !== undefined &&
    carriesLinkOnValue(link, "text") &&
    carriesLinkOnValue(link, storedValueKind(c))
    ? link
    : undefined;
}

/** What a cell's stored value is, for {@link carriesLinkOnValue}. */
function storedValueKind(c: CellData): LinkValueKind {
  const value = c._value;
  switch (value.type) {
    case Types.String: {
      // A JSON cell reports itself as a string too, holding the object.
      const v = value.value;
      return typeof v === "string" && v !== "" ? "text" : "other";
    }
    case Types.RichText:
      return "text";
    case Types.Formula: {
      const model = value.model as { shareType?: string; sharedFormula?: string };
      // A shared or array formula's cells cannot read as a `{ formula, hyperlink }` value: the master would stop being
      // a formula cell its dependents can name, and a member has no formula of its own to carry.
      return model.shareType === undefined &&
        model.sharedFormula === undefined &&
        !isSharedMaster(c)
        ? "formula"
        : "other";
    }
    default:
      return "other";
  }
}

/**
 * Whether some other cell of the sheet is a shared-formula dependent of `cell`. A master read from a file says so
 * itself (`shareType`); one made with `Cell.setValue(…, { sharedFormula })` does not, so its dependents are looked up.
 */
function isSharedMaster(cell: CellData): boolean {
  return sharedFollowers(cell, true).length > 0;
}

/**
 * A sheet's shared-formula dependents by the address of the master they name — what `WorksheetData._sharedFollowers`
 * holds. An entry is added wherever a cell is given such a value and never updated after, so it is checked against the
 * cell before it is trusted ({@link isLiveFollower}). `size` counts the entries; when it reaches `compactAt` every
 * entry is checked and the dead ones dropped, and the next threshold is twice what survived — so the index stays within
 * a constant factor of the sheet's live dependents, at a constant cost per entry added.
 */
export interface SharedFollowerIndex {
  readonly masters: Map<string, Set<CellData>>;
  size: number;
  compactAt: number;
}

/** Below this many entries the index is never compacted: checking them all would cost more than keeping them. */
const MIN_COMPACT_AT = 1024;

/** What a sheet keeps rows in: a document sheet's `_rows`, or a streaming writer's rows not yet written. */
interface RowStore {
  _rows?: readonly (RowData | undefined)[] | null;
  findRow?: (rowNumber: number) => RowData | undefined;
  _sharedFollowers?: SharedFollowerIndex;
}

/**
 * Row `rowNumber` of `ws`, if the sheet holds it. A streaming writer keeps only the rows it has not written, in an
 * array that does not start at row 1, so it is asked; a streaming reader keeps none.
 */
function heldRow(ws: RowStore, rowNumber: number): RowData | undefined {
  return typeof ws.findRow === "function" ? ws.findRow(rowNumber) : ws._rows?.[rowNumber - 1];
}

/**
 * Where the master a shared formula's dependent names (`sharedFormula`) is, or `undefined` when the text is not one
 * cell's address. A column and a row, each optionally anchored by one `$`, in either case and with leading zeros
 * allowed: `$B$1`, `B$1`, `b1` and `B01` all name `B1`, and `address` is that cell's own address. `Cell.setValue`
 * refuses what this does not read, and a dependent stores the address it gives ({@link sharedMasterAddress}) — one
 * reading for both, because the two used to differ: validation stripped every `$` and decoded the rest leniently, so
 * `B$$1` and `B01` were accepted and then stored as given, where no writer found the master.
 */
function sharedMasterPosition(
  text: string
): { row: number; col: number; address: string } | undefined {
  // Every dependent a file holds names its master canonically, so that form is read without building anything.
  let address = text;
  if (colCache.decodePlainRow(text) === 0) {
    const cell = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text);
    if (cell === null) {
      return undefined;
    }
    address = `${cell[1].toUpperCase()}${Number(cell[2])}`;
  }
  // The canonical reading checks both parts against the sheet's bounds, and refuses row 0.
  const row = colCache.decodePlainRow(address);
  return row === 0 ? undefined : { row, col: colCache.decodeCol(address), address };
}

/**
 * A shared formula's master address as the cell's own address, as {@link sharedMasterPosition} reads it. A dependent
 * stores it in this form, because every reader of it — the writers, a structural edit, the dependents' index — takes
 * it as the master's address and compares it with `cell.address`. Text that is not a cell address is kept as it is,
 * for the writers to report: a file, or `Cell.setModel`, can still carry one.
 */
function sharedMasterAddress(text: string): string {
  return sharedMasterPosition(text)?.address ?? text;
}

/**
 * Record that `c` names the master at `key` — a canonical address, {@link sharedMasterAddress}'s — in its sheet's
 * {@link SharedFollowerIndex}. Finding a master's dependents then costs their number rather than the sheet's size:
 * searching the sheet made every write over a formula cell scan every row below it.
 */
function noteSharedFollower(c: CellData, key: string): void {
  const ws = c.row?.worksheet as RowStore | undefined;
  // A streaming reader holds no rows, and keeping its cells here would keep every row it has read alive.
  if (ws === undefined || (typeof ws.findRow !== "function" && !Array.isArray(ws._rows))) {
    return;
  }
  const index = (ws._sharedFollowers ??= {
    masters: new Map(),
    size: 0,
    compactAt: MIN_COMPACT_AT
  });
  // Before `c` is added: a constructor calls this before the cell holds the value naming the master, so a compaction
  // that saw `c` would find it still holding its old value and drop it.
  if (index.size >= index.compactAt) {
    compactSharedFollowers(ws, index);
  }
  let cells = index.masters.get(key);
  if (cells === undefined) {
    cells = new Set();
    index.masters.set(key, cells);
  }
  const before = cells.size;
  cells.add(c);
  index.size += cells.size - before;
}

/**
 * Drop every entry of `index` that is no longer true. A structural edit gives each dependent of a moved fill a new
 * value naming the master's new place and drops the cells it moved them out of, so without this every insertion above a
 * fill left a dead entry per dependent, keeping the dropped cell alive.
 */
function compactSharedFollowers(ws: RowStore, index: SharedFollowerIndex): void {
  for (const [key, cells] of index.masters) {
    for (const cell of cells) {
      if (!isLiveFollower(ws, cell, key)) {
        cells.delete(cell);
      }
    }
    if (cells.size === 0) {
      index.masters.delete(key);
    }
  }
  index.size = 0;
  for (const cells of index.masters.values()) {
    index.size += cells.size;
  }
  index.compactAt = Math.max(MIN_COMPACT_AT, index.size * 2);
}

/**
 * Whether `cell` is still on `ws` and still names the master at `key`. A stored `sharedFormula` is canonical — every
 * path that stores one goes through {@link sharedMasterAddress} — so it is compared as it is.
 */
function isLiveFollower(ws: RowStore, cell: CellData, key: string): boolean {
  const value = cell._value;
  return (
    value !== undefined &&
    value.type === Types.Formula &&
    (value.model as { sharedFormula?: string }).sharedFormula === key &&
    isHeldCell(ws, cell)
  );
}

/** Whether `cell` is the cell `ws` holds at its place — not one a write or a structural edit has since replaced. */
function isHeldCell(ws: RowStore, cell: CellData): boolean {
  const row = cell.row;
  return (
    row !== undefined &&
    heldRow(ws, row.number) === row &&
    row.cells[cell.column.number - 1] === cell
  );
}

/**
 * Drop the index entries of masters in `row`, which a streaming writer has just written: they can no longer be
 * changed, so their dependents need never be found, and the entries would keep written rows alive.
 */
export function forgetSharedMastersIn(row: RowData): void {
  const index = (row.worksheet as RowStore)._sharedFollowers;
  if (index !== undefined) {
    for (const cell of row.cells) {
      const cells = cell === undefined ? undefined : index.masters.get(cell.address);
      if (cells !== undefined) {
        index.size -= cells.size;
        index.masters.delete(cell!.address);
      }
    }
  }
}

/**
 * The cells of `cell`'s sheet that are shared-formula dependents of it — those below it or to its right whose
 * `sharedFormula` names it. With `first`, the search stops at the first one.
 */
function sharedFollowers(cell: CellData, first = false): CellData[] {
  const ws = cell.row.worksheet as RowStore;
  const index = ws._sharedFollowers;
  const key = cell.address;
  const candidates = index?.masters.get(key);
  if (candidates === undefined) {
    return [];
  }
  const top = cell.row.number;
  const left = cell.column.number;
  const found: CellData[] = [];
  for (const other of candidates) {
    if (
      isLiveFollower(ws, other, key) &&
      (other.row.number > top || (other.row.number === top && other.column.number > left))
    ) {
      found.push(other);
      if (first) {
        return found;
      }
    } else {
      candidates.delete(other);
      index!.size--;
    }
  }
  if (candidates.size === 0) {
    index!.masters.delete(key);
  }
  return found;
}

/**
 * Give each shared-formula dependent of `c` the formula it reads as now, as a formula of its own, so that replacing
 * what `c` holds leaves them as they were — as Excel does when the first cell of a fill is typed over. A dependent
 * stores only its master's address and slides whatever formula the master holds at the time it is read, so without
 * this a value over the master left its dependents with no formula at all (which no writer can save) and a formula
 * over it silently changed theirs.
 *
 * `next` is what replaces `c`'s value, when it is known. One that is itself a shared master (`{ formula, shareType:
 * "shared", ref }`, the form that declares a fill) keeps the dependents its `ref` covers: they are the fill it names, and
 * follow its formula — so writing a master's own value back changes nothing.
 */
export function cellDetachSharedFollowers(c: CellData, next?: unknown): void {
  const fill = cellFindSharedFill(c);
  if (fill !== undefined) {
    detachSharedFill(fill, next);
  }
}

/**
 * A shared fill as {@link cellFindSharedFill} found it, for {@link detachSharedFill}: its master's formula and address,
 * and each dependent with the value it held then.
 */
export interface SharedFill {
  readonly ws: Worksheet;
  readonly formula: string;
  readonly master: string;
  readonly followers: readonly { readonly cell: CellData; readonly value: CellData["_value"] }[];
}

/**
 * The fill `c` is the master of, or `undefined` when nothing names it — the first half of
 * {@link cellDetachSharedFollowers}, for an edit that replaces `c` together with the cells around it (`Row.setValues`):
 * the dependents are found while `c` still holds its formula, and {@link detachSharedFill} is called once the new values
 * are in place, with what now replaces `c`. Finding them afterwards found a dependent the edit had just written as the
 * new master's, and gave it the old master's formula.
 */
export function cellFindSharedFill(c: CellData): SharedFill | undefined {
  const stored = c._value;
  const formula =
    stored.type === Types.Formula ? (stored.model as { formula?: string }).formula : undefined;
  if (!formula) {
    return undefined;
  }
  const found = sharedFollowers(c);
  if (found.length === 0) {
    return undefined;
  }
  return {
    ws: c.row.worksheet,
    formula,
    master: c.address,
    followers: found.map(cell => ({ cell, value: cell._value }))
  };
}

/**
 * Give each dependent of `fill` its own formula, unless `next` — what now replaces the master — declares a fill whose
 * `ref` covers it. A dependent the edit replaced since the fill was found, or moved off the sheet, is left as the edit
 * wrote it; so is one `keep` names (a streaming writer's, in the row it writes with their master).
 */
export function detachSharedFill(
  fill: SharedFill,
  next?: unknown,
  keep?: (follower: CellData) => boolean
): void {
  const kept = sharedMasterRange(next);
  for (const { cell, value } of fill.followers) {
    if (cell._value !== value || !isHeldCell(fill.ws as RowStore, cell) || keep?.(cell) === true) {
      continue;
    }
    const row = cell.row.number;
    const col = cell.column.number;
    if (
      kept === undefined ||
      row < kept.top ||
      row > kept.bottom ||
      col < kept.left ||
      col > kept.right
    ) {
      giveOwnFormula(cell, slideFormula(fill.formula, fill.master, cell.address));
    }
  }
}

/**
 * The cells a value declaring a shared formula's master covers (its `ref`), or `undefined` for any other value. A
 * `ref` with no `shareType` declares one too — exceljs's form, which the writers read as `"shared"` — while
 * `shareType: "array"`, or a dynamic array's `isDynamicArray: true`, is an array formula, not a fill.
 */
function sharedMasterRange(
  value: unknown
): { top: number; left: number; bottom: number; right: number } | undefined {
  if (typeof value !== "object" || value === null) {
    return undefined;
  }
  const { formula, shareType, ref, isDynamicArray } = value as {
    formula?: unknown;
    shareType?: unknown;
    ref?: unknown;
    isDynamicArray?: unknown;
  };
  if (
    typeof formula !== "string" ||
    formula === "" ||
    (shareType !== "shared" && shareType !== undefined) ||
    (shareType === undefined && isDynamicArray === true) ||
    typeof ref !== "string"
  ) {
    return undefined;
  }
  const ends = ref.split(":").map(sharedMasterPosition);
  if (ends.length > 2 || ends.some(end => end === undefined)) {
    return undefined;
  }
  const [a, b] = [ends[0]!, ends[ends.length - 1]!];
  return {
    top: Math.min(a.row, b.row),
    left: Math.min(a.col, b.col),
    bottom: Math.max(a.row, b.row),
    right: Math.max(a.col, b.col)
  };
}

/**
 * Give `c`, if it is a shared formula's dependent, the formula it reads as now, as a formula of its own — for an edit
 * that moves it while leaving its formula's text alone, after which it would read its master from somewhere else.
 */
export function cellUnshareFormula(c: CellData): void {
  const stored = c._value;
  if (
    stored.type === Types.Formula &&
    (stored.model as { sharedFormula?: string }).sharedFormula !== undefined
  ) {
    const formula = cellFormula(c);
    if (formula) {
      giveOwnFormula(c, formula);
    }
  }
}

function giveOwnFormula(c: CellData, formula: string): void {
  const own: FormulaValueData = { ...(cellStoredValue(c) as FormulaValueData), formula };
  delete own.sharedFormula;
  c._value = Value.create(Types.Formula, c, own as CellValueInput);
}

/** `c`'s stored value with `link` on it, as the `{ text, hyperlink }` box a reader sees. */
function linkedValue(c: CellData, link: SheetHyperlink): ICellValue {
  const hyperlink = linkDestination(link);
  const tooltip = link.tooltip === undefined ? {} : { tooltip: link.tooltip };
  const stored = c._value;
  let value: CellHyperlinkValueInput | CellFormulaHyperlinkValue;
  if (stored.type === Types.String) {
    value = { text: stored.value as string, hyperlink, ...tooltip };
  } else if (stored.type === Types.RichText) {
    value = { richText: (stored.value as CellRichTextValue).richText, hyperlink, ...tooltip };
  } else {
    const model = stored.model as { formula?: string; result?: FormulaResult };
    value = {
      formula: model.formula,
      ...(model.result === undefined ? {} : { result: model.result }),
      hyperlink,
      ...tooltip
    } as CellFormulaHyperlinkValue;
  }
  return Value.create(Types.Hyperlink, c, value);
}

/**
 * Whether `c`'s sheet keeps its cells' links itself. Every worksheet does except a streaming writer's, which writes a
 * row once and keeps no sheet-wide list a link could be split in: its cells hold a `{ text, hyperlink }` value as it
 * was given (`Stream.WorksheetWriter` refuses one inside a range link instead).
 */
function holdsLinksOnSheet(c: CellData): boolean {
  const ws = c.row?.worksheet as { _commitRow?: unknown } | undefined;
  return ws !== undefined && typeof ws._commitRow !== "function";
}

/**
 * Store a `{ text, hyperlink }` (or `{ formula, hyperlink }`) value just given to `c` as what it is on a worksheet:
 * the plain text, rich text or formula, and a sheet link over `c` that replaces the one covering it (a link over a
 * range gives the cell up). Any other value leaves the cell's link alone — a link is an annotation, so typing over a
 * linked cell keeps it, as in Excel.
 */
function storeValueLink(c: CellData): void {
  const stored = c._value;
  if (!(stored instanceof HyperlinkValue) || !holdsLinksOnSheet(c)) {
    return;
  }
  const model = stored.model as HyperlinkValueModel & { formula?: string; result?: FormulaResult };
  const plain: CellValueInput =
    model.formula !== undefined
      ? ((model.result === undefined
          ? { formula: model.formula }
          : { formula: model.formula, result: model.result }) as CellValueInput)
      : model.richText !== undefined && model.richText.length > 0
        ? { richText: model.richText }
        : (model.text ?? "");
  c._value = Value.create(Value.getType(plain), c, plain);
  if (model.hyperlink !== undefined && model.hyperlink !== "") {
    setCellLink(c.row.worksheet, {
      ref: c.address,
      ...linkFromDestination(model.hyperlink),
      ...(model.tooltip === undefined || model.tooltip === "" ? {} : { tooltip: model.tooltip })
    });
  }
}

/** `value`, or a copy of it when it is an object. */
export function ownValue<T>(value: T): T {
  return typeof value === "object" && value !== null ? copyPlain(value) : value;
}

/**
 * The default number format for a date cell of a known kind.
 *
 * **The number format is where the kind is stored.** A cell holding a `Date` with no `numFmt` is written with
 * Excel's built-in short date, 14 (see `StylesXform`), whatever it contains — so a time-of-day renders as
 * `12-30-1899` and a date-time silently drops its time. That the three need different formats is the second
 * thing `Date` could not express, and the reason this is worth more than a type change: nothing in the value
 * told the writer which of the three it had.
 *
 * All three are given one, including `"date"`. Leaving that case to inherit the short date was tried first, to keep
 * a caller moving from `new Date(...)` to `PlainDate` from finding their formatting changed — but the format is
 * the *only* record of the kind, so an unformatted cell reads back as `"dateTime"` and a `PlainDate` did not
 * survive its own round trip. A new input type has no existing behaviour to preserve; a value that comes back
 * as what it went in as matters more than matching the default of the type it replaces.
 */
function defaultNumFmtFor(kind: TemporalKind): string {
  switch (kind) {
    case "date":
      return "yyyy-mm-dd";
    case "time":
      return "hh:mm:ss";
    case "dateTime":
      return "yyyy-mm-dd hh:mm:ss";
  }
}

/**
 * A `Date` or a Temporal `Plain*`, as the `Date` the model stores.
 *
 * The `Date` is passed through untouched — its UTC fields are already the library's convention — while a
 * Temporal value is *built* into that convention rather than reinterpreted into it, which is why it cannot be
 * got wrong.
 *
 * The nullish case is not defensive padding: `Value.create` is also reached from `cellSetModel`, which boxes a
 * date cell before it has a value and fills `model.value` in afterwards. The original assignment was unchecked,
 * so this has to be exactly as permissive — and saying so in the signature is better than casting it away.
 */
function toCivilDate<T extends Date | TemporalPlainValue | null | undefined>(
  value: T,
  date1904: boolean
): T extends Date | TemporalPlainValue ? Date : T {
  type Result = T extends Date | TemporalPlainValue ? Date : T;
  if (value === null || value === undefined || value instanceof Date) {
    return value as Result;
  }
  return partsToUtcDate(temporalToParts(value, date1904)) as Result;
}

/**
 * The workbook's date system, from a cell.
 *
 * Needed at *assignment* time, not just at write time, because a time-of-day is anchored on the calendar date
 * that is serial 0 — and that date differs between the two epochs. Reached through the row's worksheet, which is
 * the only link a `CellData` has; a cell not yet attached to a workbook falls back to the 1900 system, which is
 * also what the writers default to.
 */
export function cellDate1904(cell: CellData): boolean {
  const workbook = cell.row?.worksheet?._workbook as
    | { properties?: { date1904?: boolean } }
    | undefined;
  return workbook?.properties?.date1904 === true;
}

export function cellSetValue(c: CellData, v: CellValueInput): void {
  if (cellType(c) === Types.Merge) {
    cellSetValue(c._value.master!, v);
    return;
  }
  checkCellValue(v);
  cellDetachSharedFollowers(c, v);
  replaceValue(c, v);
}

/**
 * {@link cellSetValue} for a structural edit, which plans a shared formula as a group — its master and dependents are
 * rewritten or moved together — so the master's dependents must keep pointing at it.
 */
export function cellReplaceValue(c: CellData, v: CellValueInput): void {
  if (cellType(c) === Types.Merge) {
    cellReplaceValue(c._value.master!, v);
    return;
  }
  checkCellValue(v);
  replaceValue(c, v);
}

function replaceValue(c: CellData, v: CellValueInput): void {
  c._formulaGhostOwner = undefined;
  c._value.release();
  c._value = Value.create(Value.getType(v), c, v);
  storeValueLink(c);
  const kind = temporalKindOf(v);
  if (kind !== undefined && c.style.numFmt === undefined && numFmtIdOf(c.style) === undefined) {
    // Only when the cell has none of its own — a code or a built-in id: an explicit format the caller set is theirs,
    // and a value assignment is not the place to overrule it.
    ownStyleContainer(c).numFmt = defaultNumFmtFor(kind);
  }
}

/**
 * Where a cell value was given — the public call and the argument path — so its refusal names them: `where` starts the
 * message (`Row.add`) and `field` is the path from the parameter name (`values[2]`), extended into a malformed shape
 * (`values[2].richText[0].text`).
 */
export interface CellValueSite {
  where: string;
  field: string;
}

/** The refused value's `field`: the site's argument (or `value`) followed by the path into the value. */
function siteField(at: CellValueSite | undefined, path: string): string {
  const base = at?.field ?? "value";
  return path === "" ? base : path.startsWith("[") ? `${base}${path}` : `${base}.${path}`;
}

function refuseValue(
  at: CellValueSite | undefined,
  valueType: string,
  path: string,
  message: string
): never {
  const field = siteField(at, path);
  throw new ExcelInvalidValueTypeError(
    valueType,
    at ? `${at.where}: ${field}: ${message}` : message,
    {
      field
    }
  );
}

/**
 * Refuse a value no cell can hold, at the call that supplied it. With `at`, the error names the call and the
 * argument; every refusal is an {@link ExcelInvalidValueTypeError}, which is an `ExcelArgumentError`.
 *
 * A number that is not finite has no representation in a workbook — Excel has no `NaN` or `Infinity` — and was
 * accepted, kept in memory, and written as an empty cell, so the value disappeared without a word. The same holds for
 * a formula's cached result. Functions, symbols and bigints fell through to the JSON value type, where
 * `JSON.stringify` either returns nothing to write or throws an untyped `TypeError` from inside the library.
 */
export function checkCellValue(v: unknown, at?: CellValueSite): void {
  if (typeof v === "number") {
    if (!Number.isFinite(v)) {
      refuseValue(
        at,
        "number",
        "",
        `A cell cannot hold ${v}: a workbook has no representation for it. ` +
          `Write an error value such as { error: "#NUM!" } instead.`
      );
    }
    return;
  }
  if (typeof v === "function" || typeof v === "symbol" || typeof v === "bigint") {
    refuseValue(
      at,
      typeof v,
      "",
      `A cell cannot hold a ${typeof v}` +
        (typeof v === "bigint" ? "; convert it to a number or a string first." : ".")
    );
  }
  if (isInvalidDate(v)) {
    // Written as a serial of `NaN`, which the writer refuses — far from the call that put it here.
    refuseValue(at, "date", "", "A cell cannot hold an invalid Date.");
  }
  // An `Instant` reaching the model would be stored as `[object Object]`; naming it and the one call that fixes it is
  // worth more than either guessing a timezone or failing later and elsewhere.
  const refusal = temporalRefusal(v);
  if (refusal !== undefined) {
    refuseValue(at, String((v as object)[Symbol.toStringTag]), "", refusal);
  }
  if (typeof v === "object" && v !== null && !(v instanceof Date)) {
    checkValueShape(v as Record<string, unknown>, at);
  }
  if (typeof v === "object" && v !== null && "result" in v) {
    checkResult((v as { result?: unknown }).result, at, "result");
  }
}

/**
 * One row's values for an append — a list (by column), an object (by column key), or nothing for an empty row — each
 * value checked as {@link checkCellValue} checks it, before the row exists. A bare number or string used to add an
 * empty row and lose the value, and a refused value used to leave a half-written row behind. `Row.add` and the
 * streaming writer's `addRow` share it, so both refuse the same rows with the same words.
 */
export function checkRowValues(where: string, values: unknown, argument = "values"): void {
  if (values === null || values === undefined) {
    return;
  }
  if (typeof values !== "object" || values instanceof Date) {
    throw new ExcelArgumentError(
      argument,
      `${where}: ${argument} must be an array of cell values, an object keyed by column key, or nothing; got ${typeof values}.`
    );
  }
  for (const [key, value] of Object.entries(values)) {
    checkCellValue(value, {
      where,
      field: Array.isArray(values) ? `${argument}[${key}]` : `${argument}.${key}`
    });
  }
}

/** A list of rows for a batch append, every row checked by {@link checkRowValues} before the first is added. */
export function checkRowList(where: string, list: unknown): asserts list is readonly unknown[] {
  if (!Array.isArray(list)) {
    throw new ExcelArgumentError(
      "values",
      `${where}: values must be an array of rows; got ${typeof list}.`
    );
  }
  list.forEach((values, i) => checkRowValues(where, values, `values[${i}]`));
}

/**
 * Excel's error literals, as the formula tokenizer knows them (`formula/syntax/tokenizer.ts`). A cell holding any other
 * `#…` text as an error was written as `t="e"` with a value Excel does not have.
 */
const ERROR_LITERALS: ReadonlySet<string> = new Set([
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
  "#FIELD!",
  "#BLOCKED!",
  "#CONNECT!",
  "#BUSY!",
  "#UNKNOWN!"
]);

function refuseShape(
  at: CellValueSite | undefined,
  argument: string,
  expected: string,
  value: unknown
): never {
  const shown =
    typeof value === "string"
      ? JSON.stringify(value)
      : Array.isArray(value)
        ? "an array"
        : value === null || typeof value !== "object"
          ? String(value)
          : "an object";
  const field = siteField(at, argument);
  throw new ExcelInvalidValueTypeError(
    Array.isArray(value) ? "array" : value === null ? "null" : typeof value,
    at
      ? `${at.where}: ${field} must be ${expected}, got ${shown}.`
      : `A cell value's ${argument} must be ${expected}, got ${shown}.`,
    { field }
  );
}

/**
 * A value of a known shape is checked as that shape. The shape is declared by its key — `richText`, `formula`,
 * `sharedFormula`, `hyperlink`, `error`, `checkbox` — so a malformed one is refused instead of being stored as the JSON
 * text of the object, or failing only when the workbook is written. An object with none of those keys is stored as
 * JSON text, as it always was.
 */
function checkValueShape(v: Record<string, unknown>, at: CellValueSite | undefined): void {
  if (isTemporalPlainValue(v)) {
    return;
  }
  if ("richText" in v) {
    const runs = v.richText;
    if (!Array.isArray(runs)) {
      refuseShape(at, "richText", "an array of runs", runs);
    }
    runs.forEach((run: unknown, i) => {
      if (typeof run !== "object" || run === null || Array.isArray(run)) {
        refuseShape(at, `richText[${i}]`, "a run ({ text, font? })", run);
      }
      const { text, font } = run as { text?: unknown; font?: unknown };
      if (typeof text !== "string") {
        refuseShape(at, `richText[${i}].text`, "a string", text);
      }
      if (
        font !== undefined &&
        (typeof font !== "object" || font === null || Array.isArray(font))
      ) {
        refuseShape(at, `richText[${i}].font`, "an object", font);
      }
    });
  }
  if ("hyperlink" in v) {
    if (typeof v.hyperlink !== "string") {
      refuseShape(at, "hyperlink", "a string", v.hyperlink);
    }
    for (const key of ["text", "tooltip"]) {
      if (v[key] !== undefined && typeof v[key] !== "string") {
        refuseShape(at, key, "a string", v[key]);
      }
    }
  }
  for (const key of ["formula", "sharedFormula"]) {
    if (key in v && v[key] !== undefined && (typeof v[key] !== "string" || v[key] === "")) {
      // A number is a formula too (`<f>5</f>`) where `fillFormula` takes one; a cell value's formula is text.
      refuseShape(at, key, "a non-empty string", v[key]);
    }
  }
  if ("error" in v && !("formula" in v) && !("sharedFormula" in v)) {
    if (typeof v.error !== "string" || !ERROR_LITERALS.has(v.error)) {
      refuseShape(at, "error", `one of ${[...ERROR_LITERALS].join(", ")}`, v.error);
    }
  }
  if ("checkbox" in v && typeof v.checkbox !== "boolean") {
    refuseShape(at, "checkbox", "a boolean", v.checkbox);
  }
}

/**
 * Hands {@link checkSharedFormulaWrites} one value a call is about to write: the place it will hold once the call is
 * done, and the argument naming it (`values[2][0]`).
 */
export type LayCellWrite = (row: number, col: number, value: unknown, field: string) => void;

/**
 * The cell a sheet will hold at `row`, `col` once a call is done, where the call writes nothing — for a call that moves
 * or clears cells as well as writing them. `undefined` when no cell will be there.
 */
export type CellAfterCall = (row: number, col: number) => CellData | undefined;

/** What {@link checkSharedFormulaWrites} checks. */
export interface SharedFormulaWrites {
  /** The public call, which starts a refusal's message. */
  readonly where: string;
  /** What the call was given — a value, or arrays and records of them — and how deep its values are in it. */
  readonly values: unknown;
  readonly depth: number;
  /** The cells the call leaves where it writes nothing; by default the ones the sheet holds. */
  readonly after?: CellAfterCall;
}

/**
 * Whether `input` holds a shared formula's dependent — a value, or arrays and records of them `depth` levels deep, as
 * the calls that write many cells take them (`Range.setValues`'s rows of values are 2 deep). The depth is the caller's
 * because only it knows where its values are: searching past them went on into every formula value's own fields.
 */
function containsSharedFormula(input: unknown, depth: number): boolean {
  if (typeof input !== "object" || input === null || input instanceof Date) {
    return false;
  }
  if (typeof (input as { sharedFormula?: unknown }).sharedFormula === "string") {
    return true;
  }
  if (depth === 0) {
    return false;
  }
  // Loops rather than `some` over `Object.values`: this runs over every value a bulk write is given, and allocating an
  // array per value was most of its cost.
  if (Array.isArray(input)) {
    for (let i = 0; i < input.length; i++) {
      const item: unknown = input[i];
      if (typeof item === "object" && item !== null && containsSharedFormula(item, depth - 1)) {
        return true;
      }
    }
    return false;
  }
  for (const key in input) {
    const item = (input as Record<string, unknown>)[key];
    if (
      typeof item === "object" &&
      item !== null &&
      Object.prototype.hasOwnProperty.call(input, key) &&
      containsSharedFormula(item, depth - 1)
    ) {
      return true;
    }
  }
  return false;
}

/**
 * Refuse a shared formula's dependent among `writes` whose master no writer could find, before any of them is made.
 *
 * The master must come before the dependent — above it, or to its left in the same row — because that is where every
 * writer looks for it, and it must hold an ordinary formula: not a hyperlink, not an array formula, and not another
 * cell's shared formula, which no format can chain. It is either a value the same call writes earlier (a fill written
 * in one `Row.add`, `Range.setValues` or `Table.add`), or the cell the sheet holds there — `after` says which cell that
 * is for a call that also moves or clears cells. Anything else used to fail only when the workbook was written, or was
 * written without the dependent's formula, and a value refused by `Cell.setValue` was accepted by every other call.
 *
 * `lay` hands over every value the call writes, where it will be ({@link LayCellWrite}) — the call's own placement
 * rules, so the check cannot place a value differently from the write. It runs only when `values` holds a dependent,
 * which nearly no call does, so a call writing none lays nothing out.
 */
export function checkSharedFormulaWrites(
  ws: Worksheet,
  writes: SharedFormulaWrites,
  lay: (write: LayCellWrite) => void
): void {
  if (!containsSharedFormula(writes.values, writes.depth)) {
    return;
  }
  const after: CellAfterCall =
    writes.after ?? ((row, col) => heldRow(ws as RowStore, row)?.cells[col - 1]);
  // Where a write lands: a value written to a merged cell other than the merge's first goes to the first
  // (`cellSetValue`), so a master "written" there left the address its dependents name without a formula.
  // A covered slot the sheet holds no cell for is merged all the same (`findMergeMaster` in `core/worksheet-core`); a
  // caller's `after` answers for it (with `readCell`) in the sheet it describes, and the sheet as it is answers here.
  const merges = writes.after === undefined ? sheetMerges(ws) : undefined;
  const land = (row: number, col: number): { row: number; col: number } => {
    const cell = after(row, col);
    if (cell === undefined) {
      const merge = merges && findMergeAt(merges, row, col)?.range;
      return merge === undefined ? { row, col } : { row: merge.top, col: merge.left };
    }
    const master = cellType(cell) === Types.Merge ? cell._value.master : undefined;
    return master === undefined
      ? { row, col }
      : { row: master.row.number, col: master.column.number };
  };
  const placeKey = (row: number, col: number): number => row * 16385 + col;
  const laid: { row: number; col: number; value: unknown; field: string }[] = [];
  const planned = new Map<number, unknown>();
  lay((row, col, value, field) => {
    const place = land(row, col);
    laid.push({ ...place, value, field });
    planned.set(placeKey(place.row, place.col), value);
  });
  for (const { row, col, value, field } of laid) {
    const text =
      typeof value === "object" && value !== null
        ? (value as { sharedFormula?: unknown }).sharedFormula
        : undefined;
    if (typeof text !== "string") {
      continue;
    }
    const master = sharedMasterPosition(text);
    const before =
      master !== undefined && (master.row < row || (master.row === row && master.col < col));
    // A master inside a merge but not its first cell holds nothing: whatever is written there lands elsewhere.
    const landing = master === undefined ? undefined : land(master.row, master.col);
    const landsThere =
      landing !== undefined && landing.row === master!.row && landing.col === master!.col;
    const key = master === undefined ? 0 : placeKey(master.row, master.col);
    const holdsFormula =
      before &&
      landsThere &&
      (planned.has(key)
        ? isOrdinaryFormulaValue(planned.get(key))
        : holdsOrdinaryFormula(after(master!.row, master!.col)));
    if (!holdsFormula) {
      refuseShape(
        { where: writes.where, field },
        "sharedFormula",
        "the address of a cell above or to the left of this one that holds an ordinary formula",
        text
      );
    }
  }
}

/** Whether a value about to be written can be a shared formula's master — see {@link checkSharedFormulaWrites}. */
function isOrdinaryFormulaValue(value: unknown): boolean {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const v = value as {
    formula?: unknown;
    sharedFormula?: unknown;
    shareType?: unknown;
    hyperlink?: unknown;
  };
  return (
    typeof v.formula === "string" &&
    v.formula !== "" &&
    v.sharedFormula === undefined &&
    v.shareType !== "array" &&
    v.hyperlink === undefined
  );
}

/** Whether a cell the sheet holds can be a shared formula's master — see {@link checkSharedFormulaWrites}. */
function holdsOrdinaryFormula(cell: CellData | undefined): boolean {
  // `cellType`, the type a reader sees, so a formula under a link reads as the hyperlink it is.
  if (cell === undefined || cellType(cell) !== Types.Formula) {
    return false;
  }
  const model = cell._value.model as { formula?: string; shareType?: string };
  return model.formula !== undefined && model.formula !== "" && model.shareType !== "array";
}

/**
 * {@link checkSharedFormulaWrites} for a single value about to be set at `row`, `col` of `ws`, before the cell exists.
 * At the boundary only: inside a structural edit a member can be moved before its master is.
 */
export function checkSharedFormulaAt(
  ws: Worksheet,
  row: number,
  col: number,
  v: unknown,
  at?: CellValueSite
): void {
  checkSharedFormulaWrites(
    ws,
    { where: at?.where ?? "Cell.setValue", values: v, depth: 0 },
    write => write(row, col, v, at?.field ?? "value")
  );
}

function isInvalidDate(v: unknown): boolean {
  return v instanceof Date && Number.isNaN(v.getTime());
}

/** Refuse a formula's cached result no cell can hold. With `at`, the error names the call and the argument. */
export function checkFormulaResult(result: unknown, at?: CellValueSite): void {
  checkResult(result, at, "");
}

function checkResult(result: unknown, at: CellValueSite | undefined, path: string): void {
  if (typeof result === "number" && !Number.isFinite(result)) {
    refuseValue(
      at,
      "number",
      path,
      `A formula result cannot be ${result}: a workbook has no representation for it. ` +
        `Use an error value such as { error: "#NUM!" } instead.`
    );
  }
  if (isInvalidDate(result)) {
    refuseValue(at, "date", path, "A formula result cannot be an invalid Date.");
  }
  // A result is a value a formula can produce — a scalar, a date or an error. Anything else (`{}`) failed only when the
  // workbook was written.
  const expected = "a number, a string, a boolean, a Date or an error value";
  // The path into a cell value (`result`), or — for a result given on its own — the argument itself.
  const name = path !== "" ? path : at ? "" : "result";
  if (typeof result === "object" && result !== null && !(result instanceof Date)) {
    const error = (result as { error?: unknown }).error;
    if (typeof error !== "string" || !ERROR_LITERALS.has(error)) {
      refuseShape(at, name, expected, result);
    }
  } else if (
    typeof result === "function" ||
    typeof result === "symbol" ||
    typeof result === "bigint"
  ) {
    refuseShape(at, name, expected, result);
  }
}

/** Upper bound for each calendar field. `day` is checked against the month once the month is known. */
const FIELD_LIMITS: Readonly<Record<string, readonly [number, number]>> = {
  month: [1, 12],
  day: [1, 31],
  hour: [0, 23],
  minute: [0, 59],
  second: [0, 59],
  millisecond: [0, 999]
};

/** Days in each 1-based month of a year, with the Gregorian leap rule. */
function daysInMonth(year: number, month: number): number {
  if (month === 2) {
    return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0 ? 29 : 28;
  }
  return month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31;
}

/**
 * Reject calendar fields that do not name a day, rather than carrying them.
 *
 * **`partsToSerial` carries and this does not, and the difference is deliberate.** Internal month arithmetic —
 * `EDATE`, coupon stepping — depends on `{ month: 13 }` meaning next January and `{ day: 0 }` meaning the end of
 * the previous month, so the conversion stays permissive. A public setter inheriting that meant
 * `{ year: 2024, month: 2, day: 31 }` became March 2 in silence, `{ hour: 99 }` moved the date four days, and
 * `{ year: NaN }` wrote `NaN` into the file — a workbook Excel cannot open, from a call that reported success.
 *
 * Excel's fictitious 1900-02-29 is refused too, and for a reason worth stating: a cell's value is stored as a
 * `Date`, and no `Date` names that day. Accepting it would store 1900-03-01 — serial 61 — while reporting
 * success, which is worse than saying so. The serial arithmetic in `@utils/excel-serial` does model it, and the
 * formula engine reads it correctly (`MONTH(60)` is 2, `DAY(60)` is 29), because those work on serials and
 * never pass a date through a `Date`.
 */
export function validateDateParts(parts: Partial<ExcelDateTimeParts>, date1904: boolean): void {
  const fail = (message: string): never => {
    throw new ExcelInvalidValueTypeError("date parts", message);
  };
  const entries = Object.entries(parts) as [keyof ExcelDateTimeParts, number | undefined][];
  if (entries.every(([, value]) => value === undefined)) {
    fail("no fields given; supply at least a date (year, month, day) or a time (hour, minute, …)");
  }
  for (const [name, value] of entries) {
    if (value === undefined) {
      continue;
    }
    if (!Number.isInteger(value)) {
      fail(`${name} must be an integer, received ${String(value)}`);
    }
    const limits = FIELD_LIMITS[name];
    if (limits !== undefined && (value < limits[0] || value > limits[1])) {
      fail(`${name} must be between ${limits[0]} and ${limits[1]}, received ${String(value)}`);
    }
  }
  const { year, month, day } = parts;
  if (year === undefined && (month !== undefined || day !== undefined)) {
    fail("a date needs a year when month or day is given");
  }
  if (year !== undefined && month !== undefined && day !== undefined) {
    if (isExcelPhantomDay({ year, month, day } as ExcelDateTimeParts, date1904)) {
      fail(
        "1900-02-29 is Excel's fictitious leap day (serial 60) and no JavaScript Date names it, so a cell " +
          "cannot hold it — storing it would silently write 1900-03-01 instead. Use 1900-03-01 or 1900-02-28."
      );
    }
    const limit = daysInMonth(year, month);
    if (day > limit) {
      fail(`${year}-${String(month).padStart(2, "0")} has ${limit} days, received day ${day}`);
    }
  }
}

/**
 * Set a date cell from plain calendar fields, saying which kind of date cell it is.
 *
 * The runtime-independent half of the Temporal surface, and the one that works everywhere. `Cell.setValue` with
 * a `Temporal.PlainTime` needs Node 26 or Chrome 144; this needs nothing, and
 * `Cell.setDateParts(sheet, "A1", { hour: 9, minute: 30 }, "time")` is the same cell.
 *
 * It exists as its own function rather than as another shape `setValue` accepts because a bare object cannot be
 * told apart from a value a caller means to store as JSON — `{ year: 2024, month: 1, day: 15 }` is a plausible
 * record — and quietly reinterpreting one as a date would be a new instance of the ambiguity this whole change
 * removes. A Temporal value is safe to detect because it carries a brand and a shape.
 *
 * Fields are validated; see {@link validateDateParts} for why this refuses what `partsToSerial` accepts.
 *
 * @param kind - Which kind of date cell, which decides the default number format. Inferred from the fields
 *   present when omitted: time fields only means `"time"`, a date with a non-zero time means `"dateTime"`.
 */
export function cellSetDateParts(
  c: CellData,
  parts: Partial<ExcelDateTimeParts>,
  kind?: TemporalKind
): void {
  const date1904 = cellDate1904(c);
  validateDateParts(parts, date1904);
  const hasDate = parts.year !== undefined;
  // A value with no date fields is a time of day, and a time of day is the fraction of a day left over from
  // serial 0 — whose calendar date is 1899-12-31 under the 1900 epoch but 1904-01-01 under the 1904 one.
  // Hard-coding either writes a negative serial into the other kind of workbook, which Excel shows as `######`.
  const zero = serialToParts(0, date1904);
  const filled: ExcelDateTimeParts = {
    year: parts.year ?? zero.year,
    month: parts.month ?? (hasDate ? 1 : zero.month),
    day: parts.day ?? (hasDate ? 1 : zero.day),
    hour: parts.hour ?? 0,
    minute: parts.minute ?? 0,
    second: parts.second ?? 0,
    millisecond: parts.millisecond ?? 0
  };
  const hasTime =
    filled.hour !== 0 || filled.minute !== 0 || filled.second !== 0 || filled.millisecond !== 0;
  const resolved: TemporalKind = kind ?? (hasDate ? (hasTime ? "dateTime" : "date") : "time");
  // Through the serial, not through `partsToUtcDate`, so Excel's fictitious 1900-02-29 survives: it has a
  // serial (60) but no `Date`, and building one would silently move it to March 1.
  cellSetValue(c, excelToDate(partsToSerial(filled, date1904), date1904));
  if (c.style.numFmt === undefined && numFmtIdOf(c.style) === undefined) {
    ownStyleContainer(c).numFmt = defaultNumFmtFor(resolved);
  }
}

/**
 * The date in a cell, as calendar fields — or `undefined` if the cell holds no date.
 *
 * **What `Date` could not tell you, and what a caller most often actually wants.** A date cell's fields are the
 * spreadsheet's own; asking a `Date` for them requires knowing that the answer is in its *UTC* fields, and every
 * caller who used `getFullYear()` instead of `getUTCFullYear()` read the wrong day somewhere on Earth. These
 * fields have no timezone to get wrong.
 *
 * Works on every supported runtime, unlike {@link cellGetTemporal}, and `Temporal.PlainDate.from(parts)` turns
 * one into the other in a line — which is why this, not the Temporal accessor, is the primitive.
 *
 * A formula cell reports the fields of its cached result when that result is a date.
 */
export function cellGetDateParts(c: CellData): ExcelDateTimeParts | undefined {
  const value = cellGetValue(c);
  // `cellResult` rather than a structural `"result" in value` test: a formula cell's cached value has an
  // accessor, and re-deriving it here would be a second opinion about what a formula cell is.
  const date = value instanceof Date ? value : cellResult(c);
  return date instanceof Date ? utcDateToParts(date) : undefined;
}

/**
 * What kind of date cell this is, according to its number format.
 *
 * The number format is the *only* record of the distinction — a serial does not carry it and neither does the
 * `Date` the model stores — which is precisely why a time-of-day round-tripped through this library used to
 * come back looking like a date in 1899.
 *
 * `undefined` means the cell holds no date at all. `"unknown"` means it does, but its format does not say which
 * kind — an unformatted cell, a `General` one, or one wearing a plain number format. `"duration"` means the
 * format is an elapsed-time one such as `[h]:mm:ss`, where the serial is a length of time and not a moment.
 *
 * The reading of the format itself lives in `dateFormatKind`, beside `isTimeOnlyFormat` and
 * `isDateDisplayFormat`, so that this file does not become a fifth place with an opinion about number formats.
 */
export function cellDateKind(c: CellData): DateFormatKind | undefined {
  if (cellGetDateParts(c) === undefined) {
    return undefined;
  }
  return dateFormatKind(numFmtCode(c.style.numFmt));
}

/**
 * The date in a cell as a Temporal `Plain*` value, chosen by the cell's number format.
 *
 * A `PlainDate` for a date-formatted cell, a `PlainTime` for a time-formatted one, a `PlainDateTime` for one
 * carrying both — the distinction `Date` cannot hold, recovered from the only place the file records it.
 *
 * **A cell whose format does not settle the question is read as a `PlainDateTime`**, which is the reading that
 * discards nothing, and `Cell.getDateKind` reports `"unknown"` so a caller can tell the two apart. Pass `kind`
 * to decide it yourself.
 *
 * **An elapsed-time format is refused.** `[h]:mm:ss` over serial 1.5 means thirty-six hours, and there is no
 * civil date that means that; manufacturing a `PlainDateTime` in 1899 for it was worse than saying so. The
 * refusal names `getDateParts`, which still works.
 *
 * **Throws where Temporal is absent**, rather than degrading to a `Date`: a function whose return type changes
 * with the runtime is worse than one that says it cannot run. Node 26+, Chrome 144+, Firefox 139+, Bun 1.4+ or
 * Deno 2.7+; this package adds no polyfill. Use {@link cellGetDateParts} for the same value everywhere.
 *
 * @param kind - Override the format's verdict. Required to read a `"duration"` cell as a civil value.
 */
export function cellGetTemporal(c: CellData, kind?: TemporalKind): TemporalPlainValue | undefined {
  const parts = cellGetDateParts(c);
  if (parts === undefined) {
    return undefined;
  }
  if (kind !== undefined) {
    return partsToTemporal(parts, kind, cellDate1904(c));
  }
  const detected = cellDateKind(c);
  if (detected === "duration") {
    throw new ExcelInvalidValueTypeError(
      "duration",
      "this cell's number format is an elapsed-time one, so its serial is a length of time rather than a " +
        "calendar value and has no Temporal Plain* equivalent. Use Cell.getDateParts, or pass an explicit " +
        "kind to read it as a civil value anyway."
    );
  }
  // `"unknown"` reads as a date-time: it is the only one of the three that keeps both halves of the serial.
  return partsToTemporal(
    parts,
    detected === undefined || detected === "unknown" ? "dateTime" : detected,
    cellDate1904(c)
  );
}

export function cellAddMergeRef(c: CellData): void {
  c._mergeCount++;
}

export function cellReleaseMergeRef(c: CellData): void {
  c._mergeCount--;
}

export function cellIsMerged(c: CellData): boolean {
  // A master's count is of the merged cells the sheet holds, and a covered slot holding nothing of its own has none
  // (see `findMergeMaster` in `core/worksheet-core`), so the sheet's merges — keyed by master address — answer for it.
  return (
    c._mergeCount > 0 ||
    cellType(c) === Types.Merge ||
    sheetMerges(c.row.worksheet)?.[c.address] !== undefined
  );
}

export function cellMerge(c: CellData, master: CellData, ignoreStyle?: boolean): void {
  // The cell's own value is discarded, as a value written over it would be.
  cellDetachSharedFollowers(c);
  c._formulaGhostOwner = undefined;
  c._value.release();
  c._value = Value.create(Types.Merge, c, master);
  if (!ignoreStyle) {
    c.style = (copyStyle(master.style) as Partial<Style>) ?? {};
    c._sharedStyle = false;
  }
}

/**
 * Make a new cell the sheet does not hold read as one of `master`'s merged cells — the answer for a covered slot no
 * cell stands for. The master does not count it: nothing will release it.
 */
export function cellShowMerged(c: CellData, master: CellData): void {
  c._value = new MergeValue(c, master, false) as unknown as ICellValue;
}

export function cellUnmerge(c: CellData): void {
  c._formulaGhostOwner = undefined;
  if (cellType(c) === Types.Merge) {
    c._value.release();
    c._value = Value.create(Types.Null, c);
    c.style = mergeCellStyle(c.row.style, c.column.style, { ...c.style });
    c._sharedStyle = true;
  }
}

export function cellIsMergedTo(c: CellData, master: CellData): boolean {
  if (c._value.type !== Types.Merge) {
    return false;
  }
  return c._value.isMergedTo ? c._value.isMergedTo(master) : false;
}

export function cellMaster(c: CellData): CellData {
  if (cellType(c) === Types.Merge) {
    return c._value.master!;
  }
  return c;
}

export function cellIsHyperlink(c: CellData): boolean {
  return shownValue(c).type === Types.Hyperlink;
}

/**
 * The cell's link destination, in the single-string form (`"https://…"` or `"#Sheet2!A1"`): the one its value
 * carries, or else the one the sheet holds over it — a link over a number, a date or a range (see `core/hyperlink`).
 */
export function cellHyperlink(c: CellData): string | undefined {
  // A streaming writer's cell still holds its link on the value — see `holdsLinksOnSheet`.
  const own = c._value.hyperlink;
  if (own !== undefined) {
    return own;
  }
  const link = sheetLinkAt(c.row?.worksheet?._hyperlinks, c.row.number, c.column.number);
  return link === undefined ? undefined : linkDestination(link);
}

export function cellNote(c: CellData): string | NoteConfig | undefined {
  if (!c._comment) {
    return undefined;
  }
  return c._comment.note;
}

export function cellSetNote(c: CellData, note: string | NoteConfig, author?: string): void {
  // A copy, as a validation rule is: the caller's configuration used to become the cell's, so editing it afterwards
  // changed the note.
  c._comment = noteCreate(ownValue(note), author);
}

export function cellComment(c: CellData): NoteData | undefined {
  return c._comment;
}

export function cellSetComment(c: CellData, comment: NoteData | NoteConfig | undefined): void {
  if (comment === undefined) {
    c._comment = undefined;
  } else if (isNoteData(comment)) {
    c._comment = comment;
  } else {
    c._comment = noteCreate(comment);
  }
}

export function cellText(c: CellData): string {
  return shownValue(c).toString();
}

/** The cell's text as it is shown in `locale` — see {@link cellShownStyle}. */
export function cellDisplayText(c: CellData, locale?: ExcelDisplayLocale): string {
  return getCellDisplayText(cellShownView(c, locale));
}

/** {@link cellDisplayText}, with where its number format fills the cell (`*x`), for a renderer that knows its width. */
export function cellDisplayLayout(c: CellData, locale?: ExcelDisplayLocale): NumberFormatLayout {
  return getCellDisplayLayout(cellShownView(c, locale));
}

/**
 * The format the cell is shown in: its own facets, and for each it leaves out, its named style's — or, a cell of no
 * named style, the workbook's default format's (`Workbook.getDefaultStyle`) — as the writers give it
 * (`inherited-format.ts`). What display, measurement and export use; `Cell.findStyle` answers with the cell's own.
 *
 * Not the default font, which a renderer is given as its default rather than stamped on every cell: a caller's
 * `defaultFontFamily` still applies where the workbook has none of its own.
 *
 * `locale` is whose display it is, for a number format the file leaves to the reader's locale (`display-locale.ts`).
 */
export function cellShownStyle(c: CellData, locale?: ExcelDisplayLocale): Partial<Style> {
  return shownStyleOf(
    c.style,
    c.row?.worksheet?._workbook,
    c._value.effectiveType === Types.Date,
    locale
  );
}

/**
 * {@link cellShownStyle} for a style that is not a cell's own — the one a cell the sheet does not hold would have.
 * `isDate` is whether the value shown is a date, which takes only a date's number format.
 *
 * A number format kept by its built-in id is shown with the code Excel in `locale` gives that id
 * (`shownCodeOfNumFmtId`); the style the cell holds keeps the id, and that is what is written.
 */
export function shownStyleOf(
  style: Partial<Style>,
  workbook: object | undefined,
  isDate = false,
  locale?: ExcelDisplayLocale
): Partial<Style> {
  const holder = workbook as
    | { _defaultStyle?: Partial<Style>; _cellStyles?: ReadonlyMap<string, Partial<Style>> }
    | undefined;
  const inherited = basedOnFormat(style.styleName, holder?._cellStyles, holder?._defaultStyle);
  const shown = inherited === undefined ? style : withInheritedFacets(style, inherited, isDate);
  const builtInId = shown.numFmt ? undefined : numFmtIdOf(shown);
  const code = builtInId === undefined ? undefined : shownCodeOfNumFmtId(builtInId, locale);
  return code === undefined ? shown : { ...shown, numFmt: code };
}

/** The number format the cell is shown in — see {@link cellShownStyle}. */
export function cellShownNumFmt(
  c: CellData,
  locale?: ExcelDisplayLocale
): string | NumFmt | undefined {
  return cellShownStyle(c, locale).numFmt || undefined;
}

/** {@link cellView}, with the number format the cell is shown in — see {@link cellShownNumFmt}. */
export function cellShownView(c: CellData, locale?: ExcelDisplayLocale): CellView {
  return Object.defineProperty(cellView(c), "numFmt", { get: () => cellShownNumFmt(c, locale) });
}

const HTML_ESCAPE_MAP: Record<string, string> = {
  '"': "&quot;",
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;"
};
const HTML_ESCAPE_RE = /["&<>]/g;

export function cellHtml(c: CellData): string {
  return cellText(c).replace(HTML_ESCAPE_RE, ch => HTML_ESCAPE_MAP[ch]);
}

/**
 * A read-only projection of a cell handle: the fields a `CellData` does not
 * expose directly (`value`, `text` and the effective type live behind the
 * internal `_value` box).
 *
 * Every property is a live getter, so reading it reflects the cell's current
 * state. The properties themselves cannot be assigned, but `font` / `alignment`
 * are the cell's **live style objects** — the same references `Cell.getFont` /
 * `Cell.getStyle` return, so writing into them mutates the cell. Copy before
 * editing (`{ ...view.font }`), and write through `Cell.set*` or the `Stream`
 * handle operations.
 *
 * (These facets are deliberately not deeply readonly: every style getter in the
 * library hands back a live reference, and read-modify-write —
 * `Cell.setStyle(ws, a, { ...Cell.getStyle(ws, b) })` — is a supported pattern.
 * Freezing one projection while the rest stay live would be inconsistent.)
 */
export interface CellView {
  readonly value: CellValue;
  readonly numFmt: string | NumFmt | undefined;
  readonly text: string;
  /** The workbook's date system, which turning a `Date` value back into the serial it displays needs. */
  readonly date1904: boolean;
  readonly effectiveType: ValueType;
  /**
   * The cell's font — the object it *shares* with every other cell its row or column
   * styled, deliberately not copied so that iterating a sheet stays allocation-free.
   *
   * `DeepReadonly` because it is genuinely immutable, not merely unassignable: the
   * shared facet is frozen, so `view.font.bold = true` throws at runtime. A shallow
   * `readonly` said only that `view.font` could not be replaced and let the nested
   * write compile, which meant the type promised something the object did not honour.
   *
   * To change the font, use `Cell.setFont` / the `Stream` handle setters; to obtain a
   * mutable copy the cell owns, use `Cell.getFont` or `Cell.getStyle`.
   */
  readonly font: DeepReadonly<Partial<Font>> | undefined;
  /** The cell's alignment. Shared and frozen — see {@link CellView.font}. */
  readonly alignment: DeepReadonly<Partial<Alignment>> | undefined;
  /** The cell's fill. Shared and frozen — see {@link CellView.font}. `Workbook.resolveColor` says what its colours show. */
  readonly fill: DeepReadonly<Fill> | undefined;
  /** The cell's borders. Shared and frozen — see {@link CellView.font}. */
  readonly border: DeepReadonly<Partial<Borders>> | undefined;
}

export function cellView(c: CellData): CellView {
  return {
    get value() {
      return shownValue(c).value;
    },
    get numFmt() {
      return c.style.numFmt;
    },
    get text() {
      return shownValue(c).toString();
    },
    get date1904() {
      return cellDate1904(c);
    },
    get effectiveType() {
      return shownValue(c).effectiveType;
    },
    get font() {
      return c.style.font;
    },
    get alignment() {
      return c.style.alignment;
    },
    get fill() {
      return c.style.fill;
    },
    get border() {
      return c.style.border;
    }
  };
}

export function cellToString(c: CellData): string {
  return cellText(c);
}

export function cellFormula(c: CellData): string | undefined {
  return shownValue(c).formula;
}

export function cellResult(c: CellData): FormulaResult | undefined {
  return shownValue(c).result;
}

/**
 * Set a formula cell's computed result. A linked formula is a plain formula cell — its link is the sheet's — so it is
 * computed like any other and keeps its link.
 */
export function cellSetResult(c: CellData, value: FormulaResult | undefined): void {
  checkFormulaResult(value);
  if (c._value.type === Types.Formula) {
    c._value.result = value;
  } else if (c._value instanceof HyperlinkValue && c._value.hasFormula) {
    // A streaming writer's linked formula, which still holds its link on the value.
    c._value.setResult(value);
  }
}

export function cellFormulaType(c: CellData): FormulaType {
  return shownValue(c).formulaType ?? Enums.FormulaType.None;
}

export function cellFullAddress(c: CellData): DecodedAddress {
  const { worksheet } = c.row;
  return {
    sheetName: worksheet._name,
    address: c.address,
    row: c.row.number,
    col: c.column.number
  };
}

export function cellName(c: CellData): string {
  return cellNames(c)[0];
}

export function cellSetName(c: CellData, value: string): void {
  cellSetNames(c, [value]);
}

export function cellNames(c: CellData): string[] {
  return definedNamesGetNamesEx(cellWorkbook(c)._definedNames, cellFullAddress(c));
}

export function cellSetNames(c: CellData, value: string[]): void {
  const definedNames = cellWorkbook(c)._definedNames;
  definedNamesRemoveAllNames(definedNames, cellFullAddress(c));
  value.forEach(name => {
    definedNamesAddCell(definedNames, cellFullAddress(c), name);
  });
}

export function cellAddName(c: CellData, name: string): void {
  definedNamesAddCell(cellWorkbook(c)._definedNames, cellFullAddress(c), name);
}

export function cellRemoveName(c: CellData, name: string): boolean {
  return definedNamesRemoveEx(cellWorkbook(c)._definedNames, cellFullAddress(c), name);
}

export function cellDataValidation(c: CellData): DataValidationRule | undefined {
  return dataValidationFind(cellWorksheet(c).dataValidations, c.address);
}

export function cellSetDataValidation(c: CellData, value: DataValidationRule): void {
  dataValidationAdd(cellWorksheet(c).dataValidations, c.address, value);
}

/**
 * The cell's round-trip model: its value model with the cell's style and note.
 *
 * A new outer object, so reading writes nothing into the cell. It used to assign `style` and `comment` onto the
 * stored value model, and a note removed after that — or after the first save, which reads every cell's model —
 * stayed behind in it and came back in the next file.
 */
export function cellGetModel(c: CellData): CellModel {
  const stored = shownValue(c).model as CellModel;
  const { comment: _stale, ...model } = stored;
  const out: CellModel = { ...model, style: c.style };
  if (c._comment) {
    out.comment = noteModel(c._comment);
  }
  // What is known about the stored model by identity is known about this one: the writers ask it of the model they
  // are handed.
  if (isStoredOrdinaryFormula(stored)) {
    markStoredOrdinaryFormula(out);
  }
  return out;
}

export function cellSetModel(c: CellData, value: CellModel): void {
  c._formulaGhostOwner = undefined;
  c._value.release();
  // A model written before rich text had a type of its own says `String` and holds the runs.
  const richText =
    value.type === Types.String &&
    typeof value.value === "object" &&
    value.value !== null &&
    Array.isArray((value.value as { richText?: unknown }).richText);
  let model = richText ? { ...value, type: Types.RichText } : value;
  const master =
    model.type === Types.Formula && typeof model.sharedFormula === "string"
      ? sharedMasterAddress(model.sharedFormula)
      : undefined;
  if (master !== undefined && master !== model.sharedFormula) {
    model = { ...model, sharedFormula: master };
  }
  c._value = Value.create(model.type, c);
  c._value.model = model;
  if (master !== undefined) {
    noteSharedFollower(c, master);
  }
  storeValueLink(c);
  if (value.comment) {
    switch (value.comment.type) {
      case "note":
        c._comment = noteFromModel(value.comment);
        break;
    }
  }
  if (value.style) {
    // Share the model's whole style *container*, not just its facets. The read path
    // hands the same style model to every cell carrying a given `styleId`
    // (`StylesXform.getStyleModel` caches one per id), so one container and one set of
    // facet snapshots covers all of them — loading a 200k-cell sheet with a single
    // logical style cost 110 MB of duplicated style objects before this.
    //
    // The container is frozen, which both enforces the sharing and marks it: a write
    // has to come through `ownStyleContainer` and a missed one throws. `_sharedStyle`
    // separately marks the facets inside it.
    c.style = sharedCellContainer(value.style);
    c._sharedStyle = true;
  } else {
    c.style = EMPTY_CELL_STYLE;
    c._sharedStyle = false;
  }
}

// =============================================================================
// Internal Value Types (value-boxing representation; not exposed)

interface NullValueModel {
  address: string;
  type: number;
}
interface NumberValueModel {
  address: string;
  type: number;
  value: number;
}
interface StringValueModel {
  address: string;
  type: number;
  value: string;
}
interface DateValueModel {
  address: string;
  type: number;
  value: Date;
}
interface BooleanValueModel {
  address: string;
  type: number;
  value: boolean;
}
interface HyperlinkValueModel {
  address: string;
  type: number;
  text?: string;
  richText?: RichText[];
  hyperlink?: string;
  tooltip?: string;
}
interface MergeValueModel {
  address: string;
  type: number;
  master?: string;
}
interface FormulaValueModel {
  address: string;
  type: number;
  shareType?: string;
  ref?: string;
  formula?: string;
  sharedFormula?: string;
  result?: FormulaResult;
  isDynamicArray?: boolean;
}
interface SharedStringValueModel {
  address: string;
  type: number;
  value: number;
}
interface RichTextValueModel {
  address: string;
  type: number;
  value: CellRichTextValue;
}
interface ErrorValueModel {
  address: string;
  type: number;
  value: CellErrorValue;
}
interface JSONValueModel {
  address: string;
  type: number;
  value: string;
  rawValue: unknown;
}

class NullValue {
  declare public model: NullValueModel;
  constructor(cell: CellData) {
    this.model = { address: cell.address, type: Types.Null };
  }
  get value(): null {
    return null;
  }
  set value(_value: unknown) {}
  get type(): ValueType {
    return Types.Null;
  }
  get effectiveType(): ValueType {
    return Types.Null;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return "";
  }
  release(): void {}
  toString(): string {
    return "";
  }
}

class NumberValue {
  declare public model: NumberValueModel;
  constructor(cell: CellData, value: number) {
    this.model = { address: cell.address, type: Types.Number, value };
  }
  get value(): number {
    return this.model.value;
  }
  set value(value: number) {
    this.model.value = value;
  }
  get type(): ValueType {
    return Types.Number;
  }
  get effectiveType(): ValueType {
    return Types.Number;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.model.value.toString();
  }
  release(): void {}
  toString(): string {
    return this.model.value.toString();
  }
}

class StringValue {
  declare public model: StringValueModel;
  constructor(cell: CellData, value: string) {
    this.model = { address: cell.address, type: Types.String, value };
  }
  get value(): string {
    return this.model.value;
  }
  set value(value: string) {
    this.model.value = value;
  }
  get type(): ValueType {
    return Types.String;
  }
  get effectiveType(): ValueType {
    return Types.String;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return `"${this.model.value.replace(/"/g, '""')}"`;
  }
  release(): void {}
  toString(): string {
    return this.model.value;
  }
}

class RichTextValue {
  declare public model: RichTextValueModel;
  // Stored as a copy: the caller's object used to be the cell's, so editing it afterwards — or giving it to two
  // cells — changed what the cell wrote.
  constructor(cell: CellData, value: CellRichTextValue) {
    // The model says rich text, so a model read back (`Cell.getModel` → `Cell.setModel`, a save and a read) makes a
    // rich-text cell again; it said `String`, and the round trip turned the cell into a string cell holding runs.
    this.model = { address: cell.address, type: Types.RichText, value: ownValue(value) };
  }
  get value(): CellRichTextValue {
    return this.model.value;
  }
  set value(value: CellRichTextValue) {
    this.model.value = ownValue(value);
  }
  toString(): string {
    return this.model.value.richText.map(t => t.text).join("");
  }
  get type(): ValueType {
    return Types.RichText;
  }
  get effectiveType(): ValueType {
    return Types.RichText;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  get text(): string {
    return this.toString();
  }
  toCsvString(): string {
    return `"${this.text.replace(/"/g, '""')}"`;
  }
  release(): void {}
}

class DateValue {
  declare public model: DateValueModel;
  constructor(cell: CellData, value: Date | TemporalPlainValue) {
    // Normalised at the door, so the model holds exactly one representation of a date. Letting a Temporal value
    // through would put it in front of every consumer of `CellValue` — thirty-odd call sites that test
    // `instanceof Date` — and `CellValue` deliberately did not grow to warn them.
    this.model = {
      address: cell.address,
      type: Types.Date,
      // A Date is mutable: stored as given, the caller's later `setDate` changed the cell.
      value: ownValue(toCivilDate(value, cellDate1904(cell)))
    };
  }
  get value(): Date {
    return this.model.value;
  }
  set value(value: Date) {
    this.model.value = ownValue(value);
  }
  get type(): ValueType {
    return Types.Date;
  }
  get effectiveType(): ValueType {
    return Types.Date;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.model.value.toISOString();
  }
  release(): void {}
  toString(): string {
    return this.model.value.toString();
  }
}

class HyperlinkValue {
  declare public model: HyperlinkValueModel;
  constructor(cell: CellData, value?: CellHyperlinkValueInput | CellFormulaHyperlinkValue) {
    this.model = { address: cell.address, type: Types.Hyperlink };
    if (value) {
      if ("formula" in value && typeof value.formula === "string") {
        const fh = value as CellFormulaHyperlinkValue;
        this.model.hyperlink = fh.hyperlink ?? "";
        if (fh.tooltip !== undefined) {
          this.model.tooltip = fh.tooltip;
        }
        (this.model as HyperlinkValueModel & { formula?: string; result?: FormulaResult }).formula =
          fh.formula;
        this.setResult(fh.result);
        return;
      }
      const normalized = normalizeHyperlinkValue(value as CellHyperlinkValueInput);
      this.model.text = normalized.text;
      this.model.hyperlink = normalized.hyperlink;
      if (normalized.richText) {
        this.model.richText = normalized.richText;
      }
      if (normalized.tooltip !== undefined) {
        this.model.tooltip = normalized.tooltip;
      }
    }
  }
  get value(): CellHyperlinkValue {
    const out: CellHyperlinkValue = {
      text: this.model.text ?? "",
      hyperlink: this.model.hyperlink ?? ""
    };
    if (this.model.richText && this.model.richText.length > 0) {
      out.richText = this.model.richText;
    }
    if (this.model.tooltip !== undefined) {
      out.tooltip = this.model.tooltip;
    }
    // A hyperlink computed by a formula (`=HYPERLINK(…)`) carries the formula too, so the value can be set on
    // another cell — a copy, a moved row — without the formula being dropped and the link frozen as text.
    const computed = this.model as HyperlinkValueModel & {
      formula?: string;
      result?: FormulaResult;
    };
    if (computed.formula !== undefined) {
      Object.assign(out, {
        formula: computed.formula,
        ...(computed.result === undefined ? {} : { result: computed.result })
      });
    }
    return out;
  }
  set value(value: CellHyperlinkValueInput) {
    const normalized = normalizeHyperlinkValue(value);
    this.model.text = normalized.text;
    this.model.hyperlink = normalized.hyperlink;
    if (normalized.richText) {
      this.model.richText = normalized.richText;
    } else {
      delete this.model.richText;
    }
    if (normalized.tooltip !== undefined) {
      this.model.tooltip = normalized.tooltip;
    } else {
      delete this.model.tooltip;
    }
  }
  get text(): string | undefined {
    return this.model.text;
  }
  set text(value: string | undefined) {
    if (this.model.richText) {
      delete this.model.richText;
    }
    this.model.text = value;
  }
  get richText(): RichText[] | undefined {
    return this.model.richText;
  }
  set richText(value: RichText[] | undefined) {
    if (Array.isArray(value) && value.length > 0) {
      this.model.richText = value;
      this.model.text = flattenRichText(value);
    } else {
      delete this.model.richText;
    }
  }
  get hyperlink(): string | undefined {
    return this.model.hyperlink;
  }
  set hyperlink(value: string | undefined) {
    this.model.hyperlink = value;
  }
  /** Whether the link is computed by a formula (`{ formula, hyperlink }`), whose result {@link setResult} updates. */
  get hasFormula(): boolean {
    return (this.model as { formula?: string }).formula !== undefined;
  }
  /** A computed link's result, and the text it displays. */
  setResult(result: FormulaResult | undefined): void {
    const model = this.model as HyperlinkValueModel & { result?: FormulaResult };
    model.text = result === undefined || result === null ? "" : String(result);
    if (result === undefined) {
      delete model.result;
    } else {
      model.result = result;
    }
  }
  get type(): ValueType {
    return Types.Hyperlink;
  }
  get effectiveType(): ValueType {
    return Types.Hyperlink;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.model.hyperlink ?? "";
  }
  release(): void {}
  toString(): string {
    return this.model.text ?? "";
  }
}

class MergeValue {
  declare public model: MergeValueModel;
  declare private _master: CellData;
  /** Whether the master counts this cell among its merged cells — false for a preview the sheet does not hold. */
  declare private _counted: boolean;
  constructor(cell: CellData, master?: CellData, counted = true) {
    this.model = {
      address: cell.address,
      type: Types.Merge,
      master: master ? master.address : undefined
    };
    this._master = master as CellData;
    this._counted = counted;
    if (master && counted) {
      cellAddMergeRef(master);
    }
  }
  get value(): CellValue {
    return cellGetValue(this._master);
  }
  set value(value: CellValueInput | CellData) {
    if (isCellData(value)) {
      if (this._counted) {
        if (this._master) {
          cellReleaseMergeRef(this._master);
        }
        cellAddMergeRef(value);
      }
      this._master = value;
    } else {
      cellSetValue(this._master, value);
    }
  }
  isMergedTo(master: CellData): boolean {
    return master === this._master;
  }
  get master(): CellData {
    return this._master;
  }
  get type(): ValueType {
    return Types.Merge;
  }
  get effectiveType(): ValueType {
    return cellEffectiveType(this._master);
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return "";
  }
  release(): void {
    if (this._counted) {
      cellReleaseMergeRef(this._master);
    }
  }
  // The merged cell's text is its master's: the master's value stringified gave "[object Object]" for a formula, a
  // hyperlink or rich text, where the master gave its result or text.
  toString(): string {
    return this._master ? cellText(this._master) : "";
  }
}

class FormulaValue {
  declare public cell: CellData;
  declare public model: FormulaValueModel;
  declare private _translatedFormula?: string;
  declare private _translatedFrom?: string;
  constructor(cell: CellData, value?: FormulaValueData) {
    this.cell = cell;
    this.model = {
      address: cell.address,
      type: Types.Formula,
      shareType: value ? value.shareType : undefined,
      ref: value ? value.ref : undefined,
      formula: value ? value.formula : undefined,
      sharedFormula: value?.sharedFormula ? sharedMasterAddress(value.sharedFormula) : undefined,
      result: value ? ownValue(value.result) : undefined,
      isDynamicArray: value ? value.isDynamicArray : undefined
    };
    if (this.model.sharedFormula) {
      noteSharedFollower(cell, this.model.sharedFormula);
    }
  }
  private _copyModel(model: FormulaValueModel): FormulaValueData {
    const copy: FormulaValueData = {};
    if (model.formula) {
      copy.formula = model.formula;
    }
    if (model.result !== undefined) {
      copy.result = model.result;
    }
    if (model.ref) {
      copy.ref = model.ref;
    }
    if (model.shareType) {
      copy.shareType = model.shareType;
    }
    if (model.sharedFormula) {
      copy.sharedFormula = model.sharedFormula;
    }
    if (model.isDynamicArray) {
      copy.isDynamicArray = model.isDynamicArray;
    }
    return copy;
  }
  get value(): FormulaValueData {
    return this._copyModel(this.model);
  }
  set value(value: FormulaValueData) {
    if (value.formula) {
      this.model.formula = value.formula;
    }
    if (value.result !== undefined) {
      this.model.result = ownValue(value.result);
    }
    if (value.ref) {
      this.model.ref = value.ref;
    }
    if (value.shareType) {
      this.model.shareType = value.shareType;
    }
    if (value.sharedFormula) {
      this.model.sharedFormula = sharedMasterAddress(value.sharedFormula);
      noteSharedFollower(this.cell, this.model.sharedFormula);
    }
    if (value.isDynamicArray !== undefined) {
      this.model.isDynamicArray = value.isDynamicArray;
    }
  }
  validate(value: CellValue): void {
    switch (Value.getType(value)) {
      case Types.Null:
      case Types.String:
      case Types.Number:
      case Types.Date:
        break;
      case Types.Hyperlink:
      case Types.Formula:
      default:
        throw new ExcelInvalidValueTypeError(
          String(Value.getType(value)),
          "Cannot process that type of result value"
        );
    }
  }
  get dependencies(): { ranges: string[] | null; cells: string[] | null } {
    const ranges = this.formula.match(/([a-zA-Z0-9]+!)?[A-Z]{1,3}\d{1,4}:[A-Z]{1,3}\d{1,4}/g);
    const cells = this.formula
      .replace(/([a-zA-Z0-9]+!)?[A-Z]{1,3}\d{1,4}:[A-Z]{1,3}\d{1,4}/g, "")
      .match(/([a-zA-Z0-9]+!)?[A-Z]{1,3}\d{1,4}/g);
    return { ranges, cells };
  }
  get formula(): string {
    return this.model.formula || this._getTranslatedFormula() || "";
  }
  set formula(value: string) {
    this.model.formula = value;
  }
  get formulaType(): FormulaType {
    if (this.model.formula) {
      return Enums.FormulaType.Master;
    }
    if (this.model.sharedFormula) {
      return Enums.FormulaType.Shared;
    }
    return Enums.FormulaType.None;
  }
  get result(): FormulaResult | undefined {
    return this.model.result;
  }
  set result(value: FormulaResult | undefined) {
    this.model.result = value;
  }
  get type(): ValueType {
    return Types.Formula;
  }
  get effectiveType(): ValueType {
    const v = this.model.result;
    if (v === null || v === undefined) {
      return Enums.ValueType.Null;
    }
    if (typeof v === "string") {
      return Enums.ValueType.String;
    }
    if (typeof v === "number") {
      return Enums.ValueType.Number;
    }
    if (typeof v === "boolean") {
      return Enums.ValueType.Boolean;
    }
    if (v instanceof Date) {
      return Enums.ValueType.Date;
    }
    if (typeof v === "object" && "error" in v) {
      return Enums.ValueType.Error;
    }
    return Enums.ValueType.Null;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  _getTranslatedFormula(): string | undefined {
    if (!this.model.sharedFormula) {
      return undefined;
    }
    const { worksheet } = this.cell.row;
    const addr = sharedMasterPosition(this.model.sharedFormula);
    const masterRow = addr === undefined ? undefined : heldRow(worksheet as RowStore, addr.row);
    const master = masterRow ? masterRow.cells[addr!.col - 1] : undefined;
    // The master's own formula, never one it derives: no format chains a shared formula through another's dependent,
    // and asking a dependent for its formula here followed a pair naming each other until the stack ran out.
    const source =
      master !== undefined && master._value.type === Types.Formula
        ? (master._value.model as { formula?: string }).formula
        : undefined;
    if (!source) {
      return undefined;
    }
    // Keyed on the master's formula: a structural edit rewrites a master in place and leaves its dependents pointing at
    // it, so a translation kept regardless went on reading the formula the master had before.
    if (this._translatedFrom !== source) {
      this._translatedFrom = source;
      this._translatedFormula = slideFormula(source, master!.address, this.model.address);
    }
    return this._translatedFormula;
  }
  toCsvString(): string {
    return formulaResultText(this.model.result, true);
  }
  release(): void {}
  toString(): string {
    return formulaResultText(this.model.result, false);
  }
}

/**
 * A formula's cached result as text — the same text the result would have as a plain cell value.
 *
 * Written out rather than `result ? result.toString() : ""`, which had two bugs: a falsy result (`0`,
 * `false`) read as no result at all, and an error result is an object, so it read `"[object Object]"`
 * where a stored error reads its code. A `Date` renders as {@link DateValue} renders one: ISO for CSV,
 * `Date#toString` otherwise.
 */
function formulaResultText(result: FormulaResult | undefined, csv: boolean): string {
  if (result === undefined || result === null) {
    return "";
  }
  if (result instanceof Date) {
    return csv ? result.toISOString() : result.toString();
  }
  if (typeof result === "object") {
    return result.error;
  }
  return String(result);
}

class SharedStringValue {
  declare public model: SharedStringValueModel;
  constructor(cell: CellData, value: number) {
    this.model = { address: cell.address, type: Types.SharedString, value };
  }
  get value(): number {
    return this.model.value;
  }
  set value(value: number) {
    this.model.value = value;
  }
  get type(): ValueType {
    return Types.SharedString;
  }
  get effectiveType(): ValueType {
    return Types.SharedString;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.model.value.toString();
  }
  release(): void {}
  toString(): string {
    return this.model.value.toString();
  }
}

class BooleanValue {
  declare public model: BooleanValueModel;
  constructor(cell: CellData, value: boolean) {
    this.model = { address: cell.address, type: Types.Boolean, value };
  }
  get value(): boolean {
    return this.model.value;
  }
  set value(value: boolean) {
    this.model.value = value;
  }
  get type(): ValueType {
    return Types.Boolean;
  }
  get effectiveType(): ValueType {
    return Types.Boolean;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): number {
    return this.model.value ? 1 : 0;
  }
  release(): void {}
  toString(): string {
    return this.model.value.toString();
  }
}

interface CheckboxValueModel extends CellModel {
  type: typeof Types.Checkbox;
  value: boolean;
}

class CheckboxValue {
  declare public model: CheckboxValueModel;
  constructor(cell: CellData, value: CellCheckboxValue) {
    this.model = { address: cell.address, type: Types.Checkbox, value: value.checkbox };
  }
  get value(): CellCheckboxValue {
    return { checkbox: this.model.value };
  }
  set value(value: CellCheckboxValue) {
    this.model.value = value.checkbox;
  }
  get type(): ValueType {
    return Types.Checkbox;
  }
  get effectiveType(): ValueType {
    return Types.Boolean;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): number {
    return this.model.value ? 1 : 0;
  }
  release(): void {}
  toString(): string {
    return this.model.value.toString();
  }
}

class ErrorValue {
  declare public model: ErrorValueModel;
  constructor(cell: CellData, value: CellErrorValue) {
    this.model = { address: cell.address, type: Types.Error, value: ownValue(value) };
  }
  get value(): CellErrorValue {
    return this.model.value;
  }
  set value(value: CellErrorValue) {
    this.model.value = ownValue(value);
  }
  get type(): ValueType {
    return Types.Error;
  }
  get effectiveType(): ValueType {
    return Types.Error;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.toString();
  }
  release(): void {}
  toString(): string {
    return this.model.value.error.toString();
  }
}

/** A value stored as its JSON text — refused, by type, when it has none (a cycle, a `bigint` inside it). */
function jsonText(value: unknown): string {
  let text: string | undefined;
  try {
    text = JSON.stringify(value);
  } catch (error) {
    throw new ExcelInvalidValueTypeError(
      "object",
      `A cell cannot hold this object: ${(error as Error).message}`,
      {
        cause: error
      }
    );
  }
  if (text === undefined) {
    throw new ExcelInvalidValueTypeError(
      typeof value,
      "A cell cannot hold a value with no JSON text."
    );
  }
  return text;
}

class JSONValue {
  declare public model: JSONValueModel;
  constructor(cell: CellData, value: unknown) {
    this.model = {
      address: cell.address,
      type: Types.String,
      value: jsonText(value),
      rawValue: ownValue(value)
    };
  }
  get value(): unknown {
    return this.model.rawValue;
  }
  set value(value: unknown) {
    this.model.value = jsonText(value);
    this.model.rawValue = ownValue(value);
  }
  get type(): ValueType {
    return Types.String;
  }
  get effectiveType(): ValueType {
    return Types.String;
  }
  get address(): string {
    return this.model.address;
  }
  set address(value: string) {
    this.model.address = value;
  }
  toCsvString(): string {
    return this.model.value;
  }
  release(): void {}
  toString(): string {
    return this.model.value;
  }
}

/** Discriminate a CellData record from a CellValue input. */
function isCellData(v: unknown): v is CellData {
  return !!v && typeof v === "object" && "_value" in v && "row" in v && "column" in v;
}

// Value is a place to hold common Value type functions.
const Value = {
  getType(value: CellValueInput): number {
    if (value === null || value === undefined) {
      return Types.Null;
    }
    if (typeof value === "string") {
      return Types.String;
    }
    if (typeof value === "number") {
      return Types.Number;
    }
    if (typeof value === "boolean") {
      return Types.Boolean;
    }
    if (value instanceof Date) {
      return Types.Date;
    }
    // A civil Temporal value is a date cell. Classified *before* the structural checks below, which would
    // otherwise fall through to `Types.JSON` and store a `PlainDate` as `[object Object]`. Recognised by
    // `Symbol.toStringTag`, never `instanceof` — see `@excel/core/temporal`.
    if (isTemporalPlainValue(value)) {
      return Types.Date;
    }
    if (typeof value === "object") {
      if ("checkbox" in value && typeof value.checkbox === "boolean") {
        return Types.Checkbox;
      }
      if ("hyperlink" in value && typeof value.hyperlink === "string" && value.hyperlink) {
        const hasText = "text" in value && typeof value.text === "string" && value.text.length > 0;
        const hasRichText =
          "richText" in value && Array.isArray(value.richText) && value.richText.length > 0;
        const hasFormula =
          "formula" in value && typeof (value as { formula?: unknown }).formula === "string";
        if (hasText || hasRichText || hasFormula) {
          return Types.Hyperlink;
        }
      }
      if (
        ("formula" in value && value.formula) ||
        ("sharedFormula" in value && value.sharedFormula)
      ) {
        return Types.Formula;
      }
      if ("richText" in value && Array.isArray(value.richText) && value.richText.length > 0) {
        return Types.RichText;
      }
      if ("sharedString" in value && value.sharedString) {
        return Types.SharedString;
      }
      if ("error" in value && value.error) {
        return Types.Error;
      }
    }
    return Types.JSON;
  },

  types: [
    { t: Types.Null, f: NullValue },
    { t: Types.Number, f: NumberValue },
    { t: Types.String, f: StringValue },
    { t: Types.Date, f: DateValue },
    { t: Types.Hyperlink, f: HyperlinkValue },
    { t: Types.Formula, f: FormulaValue },
    { t: Types.Merge, f: MergeValue },
    { t: Types.JSON, f: JSONValue },
    { t: Types.SharedString, f: SharedStringValue },
    { t: Types.RichText, f: RichTextValue },
    { t: Types.Boolean, f: BooleanValue },
    { t: Types.Error, f: ErrorValue },
    { t: Types.Checkbox, f: CheckboxValue }
  ].reduce(
    (
      p: (
        | typeof NullValue
        | typeof NumberValue
        | typeof StringValue
        | typeof DateValue
        | typeof HyperlinkValue
        | typeof FormulaValue
        | typeof MergeValue
        | typeof JSONValue
        | typeof SharedStringValue
        | typeof RichTextValue
        | typeof BooleanValue
        | typeof ErrorValue
        | typeof CheckboxValue
      )[],
      t
    ) => {
      p[t.t] = t.f;
      return p;
    },
    []
  ),

  create(type: number, cell: CellData, value?: CellValueInput | CellData): ICellValue {
    const T = this.types[type];
    if (!T) {
      throw new ExcelInvalidValueTypeError(String(type), "Could not create Value");
    }
    return new T(cell, value as never) as unknown as ICellValue;
  }
};
