/**
 * Type definitions for Documonster
 * This file exports all public types used by the library
 */

import type { ErrorValue } from "@excel/core/enums";
import type { TemporalPlainValue } from "@excel/core/temporal";

// ============================================================================
// Paper Size
// ============================================================================
/**
 * Common OOXML paper-size codes, as convenience constants.
 *
 * `PageSetup.paperSize` stays a plain `number` on purpose: OOXML defines ~120
 * codes and this list is only the handful people ask for by name, so typing the
 * field as this union would reject perfectly valid codes (Letter = 1, A3 = 8, …).
 * A constant object rather than a TS `enum` so it tree-shakes when unused.
 */
export const PaperSize = {
  Legal: 5,
  Executive: 7,
  A4: 9,
  A5: 11,
  B5: 13,
  Envelope_10: 20,
  Envelope_DL: 27,
  Envelope_C5: 28,
  Envelope_B5: 34,
  Envelope_Monarch: 37,
  Double_Japan_Postcard_Rotated: 82,
  K16_197x273_mm: 119
} as const;
export type PaperSize = (typeof PaperSize)[keyof typeof PaperSize];

// ============================================================================
// Color Types
// ============================================================================
export interface Color {
  argb: string;
  theme: number;
  /** Tint applied to a theme color, in `[-1, 1]`. Present on theme-based colors. */
  tint?: number;
  /** Legacy indexed-palette color (xlsx `indexed` attribute). */
  indexed?: number;
}

// ============================================================================
// Font Types
// ============================================================================
export interface Font {
  name: string;
  size: number;
  family: number;
  scheme: "minor" | "major" | "none";
  charset: number;
  color: Partial<Color>;
  bold: boolean;
  italic: boolean;
  underline: boolean | "none" | "single" | "double" | "singleAccounting" | "doubleAccounting";
  /** `baseline` is the default; stated, it resets a super- or subscript in a differential format. */
  vertAlign: "superscript" | "subscript" | "baseline";
  strike: boolean;
  outline: boolean;
  condense: boolean;
  extend: boolean;
  shadow: boolean;
}

// ============================================================================
// Alignment Types
// ============================================================================
export interface Alignment {
  /**
   * `general` is Excel's default, so a cell never needs to say it. It exists for a *differential* format — a
   * conditional-formatting rule's `style` — where omitting the field leaves the cell's alignment alone and
   * `general` resets it.
   */
  horizontal:
    | "general"
    | "left"
    | "center"
    | "right"
    | "fill"
    | "justify"
    | "centerContinuous"
    | "distributed";
  vertical: "top" | "middle" | "bottom" | "distributed" | "justify";
  wrapText: boolean;
  shrinkToFit: boolean;
  indent: number;
  /** `context` — follow the text — is the default; stated, like `general`, to reset it in a differential format. */
  readingOrder: "rtl" | "ltr" | "context";
  textRotation: number | "vertical";
  /** Justify the last line of `distributed` text as well (`justifyLastLine`). */
  justifyLastLine?: boolean;
  /**
   * Indent levels *added to* the cell's own, -15…15 — the `relativeIndent` of a differential format. A cell's
   * format has only the absolute `indent`; Excel ignores this there.
   */
  relativeIndent?: number;
}

// ============================================================================
// Protection Types
// ============================================================================
export interface Protection {
  locked: boolean;
  hidden: boolean;
}

// ============================================================================
// Border Types
// ============================================================================
export type BorderStyle =
  | "thin"
  | "dotted"
  | "hair"
  | "medium"
  | "double"
  | "thick"
  | "dashed"
  | "dashDot"
  | "dashDotDot"
  | "slantDashDot"
  | "mediumDashed"
  | "mediumDashDotDot"
  | "mediumDashDot";

export interface Border {
  style: BorderStyle;
  color: Partial<Color>;
}

export interface BorderDiagonal extends Border {
  up: boolean;
  down: boolean;
}

export interface Borders {
  top: Partial<Border>;
  left: Partial<Border>;
  bottom: Partial<Border>;
  right: Partial<Border>;
  diagonal: Partial<BorderDiagonal>;
  /**
   * The lines *between* cells of a range — its inner verticals and horizontals. Meaningful in a differential
   * format (a conditional format, or a table style element), where the format is applied to a range; a single
   * cell has no inner edges, and Excel ignores these on a cell's own border.
   */
  vertical?: Partial<Border>;
  horizontal?: Partial<Border>;
}

// ============================================================================
// Fill Types
// ============================================================================
export type FillPatterns =
  | "none"
  | "solid"
  | "darkVertical"
  | "darkHorizontal"
  | "darkGrid"
  | "darkTrellis"
  | "darkDown"
  | "darkUp"
  | "lightVertical"
  | "lightHorizontal"
  | "lightGrid"
  | "lightTrellis"
  | "lightDown"
  | "lightUp"
  | "darkGray"
  | "mediumGray"
  | "lightGray"
  | "gray125"
  | "gray0625";

export interface FillPattern {
  type: "pattern";
  /**
   * The pattern. Always present on a cell's fill.
   *
   * Absent only on the fill of a *differential* format — a conditional-formatting rule's `style` — where it
   * means "keep the cell's pattern" and the colour is painted solid. That is how Excel writes its preset
   * highlight fills (`{ type: "pattern", bgColor: { argb: "FFFFC7CE" } }`), and it is not the same as
   * `"none"`, which removes the fill.
   */
  pattern?: FillPatterns;
  fgColor?: Partial<Color>;
  bgColor?: Partial<Color>;
}

export interface GradientStop {
  position: number;
  color: Partial<Color>;
}

export interface FillGradientAngle {
  type: "gradient";
  gradient: "angle";
  degree: number;
  stops: GradientStop[];
}

export interface FillGradientPath {
  type: "gradient";
  gradient: "path";
  center: { left: number; top: number };
  stops: GradientStop[];
}

export type Fill = FillPattern | FillGradientAngle | FillGradientPath;

// ============================================================================
// Style Type
// ============================================================================
export interface NumFmt {
  id: number;
  formatCode: string;
}

// Base style properties shared between input and output
interface StyleBase {
  font: Partial<Font>;
  alignment: Partial<Alignment>;
  protection: Partial<Protection>;
  border: Partial<Borders>;
  fill: Fill;
}

/**
 * A cell style.
 *
 * `numFmt` is a format-code string (`"#,##0.00"`) — both when you set it and
 * when you read it back, including from a parsed workbook (the reader resolves
 * `numFmtId` to its format code). The `NumFmt` arm exists because styles.xml
 * carries the `{ id, formatCode }` pair; it is accepted by the setters and by
 * the writer, but the library itself never stores one on a cell.
 *
 * A few built-in formats have no format code — see {@link Style.numFmtId} — and
 * are held by their id instead. A style holds at most one of the two.
 */
export interface Style extends StyleBase {
  numFmt: string | NumFmt;
  /**
   * A built-in number format that has no one format code, by its id: Excel shows each in the reader's own locale.
   * They are the short date `14` and, with the time, `22` — what Excel formats a date with unless told otherwise —
   * the currencies `5`–`8`, the accounting formats `41`–`44`, and the East Asian and Thai formats `23`–`36` and
   * `50`–`81`. A read gives such a format here, with `numFmt` absent; `Cell.getDisplayText` shows it in its `locale`
   * (`9/21/26` for 14 in `"en-US"`, `21/09/2026` in `"en-GB"`), and a write names it by the id.
   *
   * Setting `numFmt` clears it and setting it clears `numFmt`; where a style states both, `numFmt` is the format. A
   * built-in that has a code is set as that code (`numFmt: "d-mmm-yy"`, not `15`), and a code — `"mm-dd-yy"` included — is written as the
   * code, which every locale shows as written. A differential format (a conditional format's or a table column's
   * style) states a code, and takes none.
   */
  numFmtId?: number;
  /** Name of the workbook-level named cell style this cell references, if any. */
  styleName?: string;
}

// ============================================================================
// Named Cell Style Types
// ============================================================================

/**
 * A workbook-level named cell style (OOXML `cellStyle`), e.g. "Heading 1".
 * Named styles are defined once on the workbook and referenced by cells via
 * {@link Style.styleName}. They surface in the Excel "Cell Styles" gallery and
 * are used by accessibility software to identify document structure.
 *
 * All visual facets are optional; a named style may set only the properties it
 * needs (e.g. just a font). `numFmt` accepts a format-code string (the same
 * form as {@link Style.numFmt}).
 */
export interface NamedStyle {
  font?: Partial<Font>;
  alignment?: Partial<Alignment>;
  protection?: Partial<Protection>;
  border?: Partial<Borders>;
  fill?: Fill;
  numFmt?: string;
  /** A built-in number format with no format code, by its id — see {@link Style.numFmtId}. */
  numFmtId?: number;
  /**
   * Built-in style id (OOXML `builtinId`). Set only by the built-in presets
   * (Heading 1 = 16, Title = 15, …); omit for fully custom styles.
   */
  builtinId?: number;
  /** Hidden from the Excel "Cell Styles" gallery. Preserved for round-trip. */
  hidden?: boolean;
  /** Marks a customised built-in style. Preserved for round-trip. */
  customBuiltin?: boolean;
  /** Outline level (RowLevel_/ColLevel_ styles). Preserved for round-trip. */
  iLevel?: number;
}

// ============================================================================
// Margins Types
// ============================================================================
export interface Margins {
  top: number;
  left: number;
  bottom: number;
  right: number;
  header: number;
  footer: number;
}

// ============================================================================
// Page Setup Types
// ============================================================================
/** `ST_Orientation`: `"default"` lets the printer choose. */
export type PageSetupOrientation = "default" | "portrait" | "landscape";
/** `ST_PageOrder`: the order pages of a sheet wider and taller than one page are printed in. */
export type PageSetupOrder = "downThenOver" | "overThenDown";
/**
 * `ST_CellComments`, plus `"None"` — the model's default — and `"asDisplyed"`, the spelling this library once wrote,
 * which a file it made may still carry.
 */
export type PageSetupCellComments = "None" | "none" | "asDisplayed" | "asDisplyed" | "atEnd";
/** `ST_PrintError`: how a cell error is printed. */
export type PageSetupErrors = "displayed" | "blank" | "dash" | "NA";

export interface PageSetup {
  margins: Margins;
  orientation: PageSetupOrientation;
  horizontalDpi?: number;
  verticalDpi?: number;
  fitToPage: boolean;
  fitToWidth: number;
  fitToHeight: number;
  scale: number;
  /**
   * How many copies to print (`copies` in XLSX, `iCopies` in XLS and XLSB, `NumberofCopies` in SpreadsheetML).
   * Absent means one, the schema's default.
   */
  copies?: number;
  pageOrder: PageSetupOrder;
  blackAndWhite: boolean;
  draft: boolean;
  cellComments: PageSetupCellComments;
  errors: PageSetupErrors;
  paperSize?: number;
  showRowColHeaders: boolean;
  showGridLines: boolean;
  firstPageNumber?: number;
  /** Whether the source explicitly enables `firstPageNumber`. */
  useFirstPageNumber?: boolean;
  horizontalCentered: boolean;
  verticalCentered: boolean;
  rowBreaks?: RowBreak[];
  printArea?: string;
  printTitlesRow?: string;
  printTitlesColumn?: string;
}

// ============================================================================
// Header Footer Types
// ============================================================================
export interface HeaderFooter {
  differentFirst: boolean;
  differentOddEven: boolean;
  /** Scale header/footer formatting with the printed document. OOXML default: true. */
  scaleWithDoc?: boolean;
  /** Align left/right header/footer sections with page margins. OOXML default: true. */
  alignWithMargins?: boolean;
  oddHeader: string | null;
  oddFooter: string | null;
  evenHeader: string | null;
  evenFooter: string | null;
  firstHeader: string | null;
  firstFooter: string | null;
}

// ============================================================================
// Worksheet View Types
// ============================================================================
export interface WorksheetViewCommon {
  rightToLeft?: boolean;
  activeCell?: string;
  showRuler?: boolean;
  showRowColHeaders?: boolean;
  showGridLines?: boolean;
  /** `false` shows a zero value as an empty cell (`showZeros`). Absent is `true`. */
  showZeros?: boolean;
  /** `true` shows each formula in place of its result (`showFormulas`). Absent is `false`. */
  showFormulas?: boolean;
  /** `false` hides the outline's grouping symbols (`showOutlineSymbols`). Absent is `true`. */
  showOutlineSymbols?: boolean;
  /** `false` hides the margins between pages in page-layout view (`showWhiteSpace`). Absent is `true`. */
  showWhiteSpace?: boolean;
  /** `true` locks the window's size and position (`windowProtection`). Absent is `false`. */
  windowProtection?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
  /**
   * `true` when the sheet's tab is selected in this view's window (`tabSelected`). Absent is `false`. Excel selects the
   * active sheet's tab and no other; a second selected tab opens the workbook in `[Group]` mode, where an edit to one
   * sheet is made to every selected sheet. The writers always select the active sheet's tab, and `Workbook.setActiveSheet`
   * takes the selection off every other sheet.
   */
  tabSelected?: boolean;
  /** The 0-based index into the workbook's `views` of the window this view belongs to (`workbookViewId`). Absent is 0. */
  workbookViewId?: number;
}

export interface WorksheetViewNormal {
  state: "normal";
  style: "pageBreakPreview" | "pageLayout";
}

export interface WorksheetViewFrozen {
  state: "frozen";
  style?: "pageBreakPreview";
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
}

export interface WorksheetViewSplit {
  state: "split";
  style?: "pageBreakPreview" | "pageLayout";
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  activePane?: "topLeft" | "topRight" | "bottomLeft" | "bottomRight";
}

export type WorksheetView = WorksheetViewCommon &
  (WorksheetViewNormal | WorksheetViewFrozen | WorksheetViewSplit);

// ============================================================================
// Worksheet Properties Types
// ============================================================================
export interface WorksheetProperties {
  tabColor: Partial<Color>;
  /**
   * The sheet's VBA code name — how a macro refers to it, independent of its visible name.
   *
   * Optional because most sheets have none, and because a workbook with no VBA project has no use
   * for one. It matters when there *is* a project: the macros address sheets by this name, so a
   * read-modify-write that preserved `vbaProject.bin` and dropped the code names would produce a
   * workbook whose macros no longer resolve their own sheets.
   */
  codeName?: string;
  outlineLevelCol: number;
  outlineLevelRow: number;
  outlineProperties: {
    summaryBelow: boolean;
    summaryRight: boolean;
  };
  defaultRowHeight: number;
  defaultColWidth?: number;
  /**
   * The width, in characters of the widest digit and without padding, a column with no width of its own and no
   * `defaultColWidth` has (`baseColWidth`). Absent is 8; Excel for Mac writes 10.
   */
  baseColWidth?: number;
  dyDescent?: number;
  showGridLines: boolean;
}

export type WorksheetState = "visible" | "hidden" | "veryHidden";

export type AutoFilter =
  | string
  | {
      from: string | { row: number; col: number };
      to: string | { row: number; col: number };
    };

export interface WorksheetProtection {
  objects: boolean;
  scenarios: boolean;
  selectLockedCells: boolean;
  selectUnlockedCells: boolean;
  formatCells: boolean;
  formatColumns: boolean;
  formatRows: boolean;
  insertColumns: boolean;
  insertRows: boolean;
  insertHyperlinks: boolean;
  deleteColumns: boolean;
  deleteRows: boolean;
  sort: boolean;
  autoFilter: boolean;
  pivotTables: boolean;
  spinCount: number;
}

// ============================================================================
// Workbook View Types
// ============================================================================
/**
 * One window onto the workbook (`<workbookView>`). Every field is optional because a file need not state it — Excel's
 * own XLS and SpreadsheetML files, and a view `Workbook.setActiveSheet` creates, carry only some — and each writer
 * supplies its format's default for what a view leaves out.
 */
export interface WorkbookView {
  /** The window's position and size, in twentieths of a point. */
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  /** The position on the tab bar, chartsheets included and 0-based, of the first tab the window shows. */
  firstSheet?: number;
  /**
   * The position on the tab bar, chartsheets included and 0-based, of the sheet the window opens on. Prefer
   * `Workbook.setActiveSheet`, which takes the sheet itself and also moves the sheets' tab selection with it.
   */
  activeTab?: number;
  /** `visible`, `hidden` or `veryHidden`. */
  visibility?: string;
}

// ============================================================================
// Workbook Properties Types
// ============================================================================
export interface WorkbookProperties {
  date1904: boolean;
}

export interface WorkbookProtection {
  lockStructure: boolean;
  lockWindows: boolean;
  lockRevision: boolean;
  spinCount: number;
}

export interface CalculationProperties {
  fullCalcOnLoad: boolean;
  /** Enable iterative calculation for circular references */
  iterate?: boolean;
  /** Maximum number of iterations (default 100) */
  iterateCount?: number;
  /** Convergence threshold (default 0.001) */
  iterateDelta?: number;
}

// ============================================================================
// Cell Value Types
// ============================================================================
export interface CellErrorValue {
  error: ErrorValue;
}

export interface RichText {
  text: string;
  font?: Partial<Font>;
}

export interface CellRichTextValue {
  richText: RichText[];
}

export interface CellHyperlinkValue {
  /**
   * Plain-text display for the hyperlink. Always a string.
   *
   * When `richText` is also set, this field mirrors the concatenated
   * `.text` of every run in `richText` (flattened representation).
   */
  text: string;
  /**
   * Optional rich-text runs providing formatted display for the hyperlink.
   * When present, `text` must equal the concatenation of each run's `.text`.
   */
  richText?: RichText[];
  hyperlink: string;
  tooltip?: string;
}

/**
 * Input shape for assigning a hyperlink cell value.
 *
 * Accepts either:
 *   - a plain-text hyperlink (`text + hyperlink`), OR
 *   - a rich-text hyperlink (`richText + hyperlink`) — `text` is auto-derived
 *     by flattening the runs, so callers do not have to repeat it.
 *
 * The output shape (`CellHyperlinkValue` returned from `cell.value`) always
 * has `text: string` populated.
 */
export type CellHyperlinkValueInput =
  | {
      text: string;
      richText?: RichText[];
      hyperlink: string;
      tooltip?: string;
    }
  | {
      text?: string;
      richText: RichText[];
      hyperlink: string;
      tooltip?: string;
    };

/**
 * Input shape for assigning a formula cell that also carries a hyperlink.
 *
 * Loaded workbooks may present a formula cell with an attached hyperlink
 * (e.g. `=HYPERLINK(...)` style or a `<hyperlink ref="..."/>` entry pointing
 * at a formula cell). On the public surface such cells are classified as
 * Hyperlink (`cell.type === ValueType.Hyperlink`) with the formula's result
 * as display text, while `cell.model.formula` is preserved for round-trip.
 *
 * Use this shape to construct that combination directly without going
 * through `cell.model`.
 */
export interface CellFormulaHyperlinkValue {
  formula: string;
  result?: number | string | boolean | Date | CellErrorValue;
  hyperlink: string;
  tooltip?: string;
}

export interface CellFormulaValue {
  formula: string;
  result?: number | string | boolean | Date | CellErrorValue;
  date1904?: boolean;
}

/** Array formula that spans multiple cells */
export interface CellArrayFormulaValue {
  formula: string;
  result?: number | string | boolean | Date | CellErrorValue;
  /** Must be "array" for array formulas */
  shareType: "array";
  /** The range this array formula applies to, e.g. "A1:B2" */
  ref: string;
  /**
   * Mark this as an Excel 365 dynamic array formula (FILTER, SORT, UNIQUE, etc.).
   * Dynamic array formulas differ from legacy CSE (Ctrl+Shift+Enter) array formulas:
   * - The `ref` typically points to the formula cell itself (spill is dynamic)
   * - Excel writes a `cm` attribute on the `<c>` element linking to `xl/metadata.xml`
   * - The metadata marks the formula with `<xda:dynamicArrayProperties fDynamic="1"/>`
   */
  isDynamicArray?: boolean;
}

export interface CellSharedFormulaValue {
  sharedFormula: string;
  readonly formula?: string;
  result?: number | string | boolean | Date | CellErrorValue;
  date1904?: boolean;
}

/**
 * The first cell of a shared formula — a formula filled over `ref`, whose other cells are
 * {@link CellSharedFormulaValue}s naming this one. This is what `Cell.getValue` returns for a filled formula read from a
 * file or made by `Worksheet.fillFormula`, and setting it declares the fill: the cells `ref` covers that name this cell
 * follow its formula.
 */
export interface CellSharedFormulaMasterValue {
  formula: string;
  result?: number | string | boolean | Date | CellErrorValue;
  /** Must be "shared" for the first cell of a shared formula */
  shareType: "shared";
  /** The range the formula is filled over, e.g. "B2:B10" */
  ref: string;
  date1904?: boolean;
}

export interface CellCheckboxValue {
  /** Indicates this is a checkbox value */
  checkbox: boolean;
}

export type CellValue =
  | null
  | number
  | string
  | boolean
  | Date
  | undefined
  | CellErrorValue
  | CellRichTextValue
  | CellHyperlinkValue
  | CellFormulaValue
  | CellArrayFormulaValue
  | CellSharedFormulaMasterValue
  | CellSharedFormulaValue
  | CellCheckboxValue;

/**
 * Input variant of {@link CellValue} used when assigning to `cell.value`.
 *
 * Accepts the same shapes as `CellValue` plus more permissive forms that
 * the runtime normalizes:
 *   - `CellHyperlinkValueInput` — rich-text hyperlinks may omit `text`
 *     (it will be derived from `richText`).
 *   - `CellFormulaHyperlinkValue` — formula cells may carry a `hyperlink`.
 *
 * `cell.value` (the getter) still returns the canonical `CellValue` shape.
 */
export type CellValueInput =
  | null
  | number
  | string
  | boolean
  | Date
  // The three civil Temporal types, which say what a `Date` cannot: whether the value is a date, a time or
  // both. Added to the *input* union only — `CellValue`, what a read returns, is deliberately unchanged, so no
  // exhaustive `switch` over a cell value can break and no consumer has to have Temporal to compile. Each
  // resolves to `never` where the consumer's `lib` lacks `esnext.temporal`, which removes the member rather
  // than producing an error in a declaration file they did not write. See `@excel/core/temporal`.
  | TemporalPlainValue
  | undefined
  | CellErrorValue
  | CellRichTextValue
  | CellHyperlinkValueInput
  | CellFormulaValue
  | CellArrayFormulaValue
  | CellSharedFormulaMasterValue
  | CellSharedFormulaValue
  | CellCheckboxValue
  | CellFormulaHyperlinkValue;

// ============================================================================
// Comment Types
// ============================================================================
export interface CommentMargins {
  insetmode: "auto" | "custom";
  inset: number[];
}

export interface CommentProtection {
  locked: "True" | "False";
  lockText: "True" | "False";
}

export type CommentEditAs = "twoCells" | "oneCells" | "absolute";

export interface Comment {
  texts?: RichText[];
  margins?: Partial<CommentMargins>;
  protection?: Partial<CommentProtection>;
  editAs?: CommentEditAs;
  /**
   * Office 365 threaded-comment conversation anchored at the same
   * cell. When present, Excel surfaces the modern reply UI; the
   * classic VML note still renders as a fallback for older viewers.
   *
   * The first entry in the list is the top-level comment; subsequent
   * entries with `parentId === first.id` are replies to it. Nested
   * threads beyond two levels are not supported by Excel itself.
   */
  threadedComments?: ThreadedComment[];
}

/**
 * A single entry in a threaded-comment conversation
 * (`xl/threadedComments/threadedComment{N}.xml` →
 * `<threadedComment ref="…" personId="…" id="…" parentId="…">`).
 *
 * `id` is a GUID-braced string Excel expects to uniquely identify the
 * comment within the sheet; callers may omit it and let the writer
 * synthesise one. `personId` must reference an entry in the
 * workbook-level {@link ThreadedCommentPerson} list — the writer
 * enforces this by adding any dangling `personId` to the list with a
 * placeholder displayName.
 */
export interface ThreadedComment {
  /** `{GUID}`-style id; auto-generated if absent. */
  id?: string;
  /**
   * Id of the parent comment when this entry is a reply. Absent for
   * top-level comments.
   */
  parentId?: string;
  /** Reference to the author in the workbook persons list. */
  personId: string;
  /** Creation timestamp as an ISO-8601 string. */
  date?: string;
  /** Plain-text body. @mentions are expressed separately via {@link mentions}. */
  text: string;
  /**
   * Structured `@mention` markers inside `text`. `startIndex`/`length`
   * point at the substring Excel shows as a clickable mention.
   */
  mentions?: ThreadedCommentMention[];
  /**
   * Whether Excel marks this comment as "resolved". Corresponds to
   * `done="1"` on the commentExt element. When undefined, Excel treats
   * the thread as open.
   */
  done?: boolean;
}

export interface ThreadedCommentMention {
  mentionId?: string;
  mentionPersonId: string;
  startIndex: number;
  length: number;
}

/**
 * Workbook-level person directory referenced by threaded comments.
 * Written as `xl/persons/person.xml`; one `<person>` element per
 * unique commenter.
 */
export interface ThreadedCommentPerson {
  /** `{GUID}`-style id referenced by `threadedComment/@personId`. */
  id: string;
  /** Display name shown in the UI (e.g. "Jane Doe"). */
  displayName: string;
  /** Provider user id (e.g. "jane@example.com", "S-1-5-…"). */
  userId?: string;
  /**
   * Identity provider — "AD" (Active Directory), "PeoplePicker",
   * "None". Excel preserves unknown values verbatim.
   */
  providerId?: string;
}

// ============================================================================
// Data Validation Types
// ============================================================================
export type DataValidationOperator =
  | "between"
  | "notBetween"
  | "equal"
  | "notEqual"
  | "greaterThan"
  | "lessThan"
  | "greaterThanOrEqual"
  | "lessThanOrEqual";

/** Base properties shared by all data validation types */
interface DataValidationBase {
  allowBlank?: boolean;
  error?: string;
  errorTitle?: string;
  errorStyle?: string;
  prompt?: string;
  promptTitle?: string;
  showErrorMessage?: boolean;
  showInputMessage?: boolean;
  /**
   * The file format's `showDropDown` flag, which — despite its name — **hides** a list rule's in-cell drop-down
   * when `true`. Written to XLSB; the XLSX writer leaves it out.
   */
  showDropDown?: boolean;
}

/** Data validation that requires formulae and operator */
export interface DataValidationWithFormulae extends DataValidationBase {
  /**
   * The rule type.
   *
   * The XLSX reader may also return `"time"`, the file format's type for a time-of-day bound, which this union does
   * not list; its bounds are kept as the file's text (`"0.5"` is noon). Both writers accept it and write it back as
   * `time`.
   */
  type: "list" | "whole" | "decimal" | "date" | "textLength" | "custom";
  /**
   * The bounds, as `<formula1>` and `<formula2>`. For `whole`, `decimal`, `textLength` and `date` a bound the file
   * states as a number is read as a number (a `date` bound as a `Date`); anything else — `A1`, `$B$1+1`, a defined
   * name, `Sheet2!$A$1` — is the formula text. Every other type's bounds are text.
   */
  formulae: (string | number | Date)[];
  operator?: DataValidationOperator;
}

/** Data validation type 'any' - no formulae needed */
export interface DataValidationAny extends DataValidationBase {
  type: "any";
}

export type DataValidationRule = DataValidationWithFormulae | DataValidationAny;

// ============================================================================
// Image Types
// ============================================================================
export interface ImageData {
  extension: "jpeg" | "png" | "gif";
  base64?: string;
  filename?: string;
  buffer?: Uint8Array;
  /**
   * Reference the image as an **external link** instead of embedding its bytes.
   *
   * When set (and `buffer`/`base64`/`filename` are all omitted), the image is
   * written as a linked DrawingML picture (`<a:blip r:link>`) whose relationship
   * uses `TargetMode="External"`. No bytes are stored in the `.xlsx` package, so
   * the file size stays small. The value may be either:
   *
   * - an absolute/relative URL (e.g. `"https://example.com/logo.png"`), or
   * - a local file path (e.g. `"file:///C:/images/logo.png"` or `"images/logo.png"`).
   *
   * Note: Excel treats linked images as volatile — a moved/missing target shows a
   * broken-image placeholder, and modern Excel may not auto-load remote URLs for
   * security reasons. Use embedding (`buffer`/`base64`) when self-contained files
   * are required.
   */
  link?: string;
  /**
   * Attach a scalable SVG alongside a raster fallback.
   *
   * Excel stores SVG pictures as a raster `a:blip` (the `extension`/`buffer`/
   * `base64`/`filename` on this object — typically a PNG) plus an
   * `asvg:svgBlip` extension pointing at the vector data. The raster image is
   * what older Excel versions and non-SVG consumers render, so it is required;
   * modern Excel renders the crisp SVG. This library does **not** rasterize —
   * you supply both the SVG bytes and the raster fallback you want embedded.
   */
  svg?: {
    /** SVG bytes (mutually use one of buffer/base64/filename). */
    buffer?: Uint8Array;
    /** Base64-encoded SVG. */
    base64?: string;
    /** Path to an `.svg` file (Node only). */
    filename?: string;
  };
}

/** Anchor position for image placement */
export interface ImageAnchor {
  col: number;
  row: number;
  nativeCol?: number;
  nativeRow?: number;
  nativeColOff?: number;
  nativeRowOff?: number;
}

/** Range input for addImage - can be a string like "A1:B2" or an object */
export type AddImageRange =
  | string
  | {
      /** Top-left anchor position */
      tl: ImageAnchor | string;
      /** Bottom-right anchor position (optional if ext is provided) */
      br?: ImageAnchor | string;
      /** Image dimensions (alternative to br) */
      ext?: { width: number; height: number };
      /** How the image behaves when cells are resized */
      editAs?: "oneCell" | "twoCell" | "absolute";
      /** Hyperlink for the image */
      hyperlinks?: { hyperlink?: string; tooltip?: string };
    }
  | {
      /** Absolute position in pixels — mutually exclusive with tl/br. */
      pos: { x: number; y: number };
      /** Image dimensions in pixels (required for absolute positioning). */
      ext: { width: number; height: number };
      /** Hyperlink for the image */
      hyperlinks?: { hyperlink?: string; tooltip?: string };
    };

// ============================================================================
// Shape Types
// ============================================================================

/**
 * Preset geometry for a drawing shape. Mirrors the OOXML `prst` vocabulary;
 * the most common presets are surfaced here, but any valid preset name is
 * accepted as a fallback `string`.
 */
export type ShapeType =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "line"
  | "rightArrow"
  | "leftArrow"
  | "upArrow"
  | "downArrow"
  | "diamond"
  | "hexagon"
  | "star5"
  | (string & {});

/** Options for `Worksheet.addShape`. */
export interface AddShapeOptions {
  /** Preset geometry (defaults to `"rect"`). */
  type?: ShapeType;
  /** Where the shape sits — a cell range (e.g. `"B2:D5"`) or anchor object. */
  range: AddImageRange;
  /** Solid fill colour as hex RGB (e.g. `"FF0000"`). Omit for no fill. */
  fillColor?: string;
  /** Outline colour as hex RGB (e.g. `"000000"`). */
  lineColor?: string;
  /** Outline width in points. */
  lineWidth?: number;
  /** Optional centred text label. */
  text?: string;
  /** Display name (defaults to `"Shape N"`). */
  name?: string;
}

/** Internal serialized model for a worksheet shape. */
export interface ShapeModel {
  type: "shape";
  shapeType: string;
  range: AddImageRange;
  fillColor?: string;
  lineColor?: string;
  lineWidth?: number;
  text?: string;
  name?: string;
  /**
   * Resolved anchor coordinates, filled in by the worksheet model getter so
   * the serializer doesn't need range-parsing logic. Mirrors the three image
   * anchoring modes: two-cell (`tl`+`br`), one-cell (`tl`+`ext`) and absolute
   * (`pos`+`ext`). Internal only.
   */
  anchorRange?: {
    tl: { nativeCol: number; nativeColOff: number; nativeRow: number; nativeRowOff: number };
    br?: { nativeCol: number; nativeColOff: number; nativeRow: number; nativeRowOff: number };
    ext?: { width?: number; height?: number };
    pos?: { x: number; y: number };
    editAs?: string;
  };
}

// ============================================================================
// Watermark Types
// ============================================================================

/**
 * Watermark placement mode in the Excel worksheet.
 *
 * - `"overlay"` — Places the watermark image as a DrawingML picture on top of cells.
 *   Visible on screen AND when printed. Supports transparency via `<a:alphaModFix>`.
 *   Users can move/delete the watermark unless the sheet is protected.
 *
 * - `"header"` — Places the watermark image in the page header using VML.
 *   Renders behind cell content. Visible in Page Layout view and Print Preview.
 *   Cannot be accidentally moved/deleted. The standard "true watermark" approach.
 */
export type WatermarkMode = "overlay" | "header";

/**
 * Options for adding a watermark to a worksheet.
 *
 * @example Overlay watermark (visible on screen + prints):
 * ```typescript
 * const imgId = workbook.addImage({ buffer: pngData, extension: "png" });
 * worksheet.addWatermark({
 *   imageId: imgId,
 *   mode: "overlay",
 *   opacity: 0.15
 * });
 * ```
 *
 * @example Header watermark (behind content, prints correctly):
 * ```typescript
 * const imgId = workbook.addImage({ buffer: pngData, extension: "png" });
 * worksheet.addWatermark({
 *   imageId: imgId,
 *   mode: "header"
 * });
 * ```
 *
 * @example Footer image in the right-hand section:
 * ```typescript
 * worksheet.addWatermark({ imageId: imgId, mode: "header", position: "RF" });
 * ```
 *
 * In `"header"` mode the call updates `worksheet.headerFooter` immediately:
 * the `&G` image placeholder is written into the fields selected by
 * `position` and `applyTo`, and `differentOddEven` / `differentFirst` are set
 * when those page types are targeted. `removeWatermark()` strips the
 * placeholder again, and repeated `addWatermark()` calls replace the previous
 * image (and its placeholder) rather than accumulating.
 */
export interface WatermarkOptions {
  /** Image ID obtained from `workbook.addImage()`. */
  imageId: string | number;
  /**
   * Watermark placement mode.
   * @default "overlay"
   */
  mode?: WatermarkMode;
  /**
   * Opacity for overlay mode (0 = fully transparent, 1 = fully opaque).
   * Expressed as a percentage in OOXML (e.g. 0.15 = 15000 out of 100000).
   * Only applies to `"overlay"` mode. In `"header"` mode, transparency
   * must be baked into the image itself (use a PNG with alpha channel).
   * @default 0.15
   */
  opacity?: number;
  /**
   * Image width in points (for "header" mode VML rendering).
   * @default 467.25
   */
  headerWidth?: number;
  /**
   * Image height in points (for "header" mode VML rendering).
   * @default 311.25
   */
  headerHeight?: number;
  /**
   * Which header sections to apply the watermark to (only for "header" mode).
   *
   * - `"all"` — applies to oddHeader, evenHeader, and firstHeader
   * - `"odd"` — applies only to oddHeader (standard pages)
   * - `"even"` — applies only to evenHeader
   * - `"first"` — applies only to firstHeader
   *
   * @default "odd" — when odd/even and first-page variants are disabled,
   * the standard odd field is the shared header/footer for every page.
   */
  applyTo?: "all" | "odd" | "even" | "first";
  /**
   * Which header/footer section the image occupies (only for `"header"` mode).
   *
   * Excel defines six header/footer image sections:
   * `"LH"`/`"CH"`/`"RH"` for the left/centre/right header and
   * `"LF"`/`"CF"`/`"RF"` for the left/centre/right footer. The chosen section
   * decides both the VML shape id and which field receives the `&G`
   * placeholder — a footer position writes into `oddFooter`/`evenFooter`/
   * `firstFooter` rather than the header fields.
   *
   * This convenience API manages one watermark image at a time; calling it
   * again replaces the previous API-owned watermark, and targeting a section
   * that already holds an image replaces that occupant.
   *
   * For per-section control — including images loaded from an existing
   * workbook — use the `HeaderFooterImage` namespace (`set` / `list` /
   * `remove`), which addresses all six sections independently.
   *
   * @default "CH"
   */
  position?: HeaderFooterImagePosition;
}

/** Excel header/footer image sections (left/centre/right × header/footer). */
export type HeaderFooterImagePosition = "LH" | "CH" | "RH" | "LF" | "CF" | "RF";

// ============================================================================
// Location and Address Types
// ============================================================================
export type Location = {
  top: number;
  left: number;
  bottom: number;
  right: number;
};

/**
 * A decoded cell address: the A1 string plus its resolved 1-based row/column,
 * optionally qualified by sheet name. This is what `colCache.decodeAddress`
 * produces and what `Cell.getFullAddress` / `Range.containsCell` speak.
 */
export type DecodedAddress = {
  sheetName?: string;
  address: string;
  col: number;
  row: number;
  $col$row?: string;
};

/**
 * A cell named by its 1-based position — `{ row: 2, col: 3 }` is C2. Every `Cell.*` function takes one in place of
 * an `"A1"` address, and a {@link DecodedAddress} is one, so `Cell.getFullAddress` answers can be passed back.
 */
export type CellPosition = {
  row: number;
  col: number;
};

// ============================================================================
// Row and Column Types
// ============================================================================
/**
 * A keyed row: every column's `key` (set via `Column.setDefinitions` or
 * `Column.setKey`) is looked up on this object, so only the keyed properties are
 * read. Dotted keys (`"address.city"`) walk nested objects.
 *
 * Declared `object` rather than `Record<string, unknown>` on purpose: a TS
 * `interface` (and any generic `T extends object`) has no index signature, so
 * `Record<string, unknown>` would reject every domain type and force callers to
 * write `rows as Record<string, unknown>[]`.
 */
export type RowObject = object;

/**
 * Row data: either positional cell values, or a {@link RowObject} consumed by
 * the column keys. Nested values are read as `unknown` because column keys may
 * be dotted paths (e.g. `address.city`) that `resolveColumnKeyValue` walks
 * before the leaf is coerced to a cell value.
 */
export type RowValues = CellValue[] | RowObject | undefined | null;

// ============================================================================
// Conditional Formatting Types
// ============================================================================
export type CellIsOperators = "equal" | "greaterThan" | "lessThan" | "between";

export type ContainsTextOperators =
  | "containsText"
  | "containsBlanks"
  | "notContainsBlanks"
  | "containsErrors"
  | "notContainsErrors";

export type TimePeriodTypes =
  | "lastWeek"
  | "thisWeek"
  | "nextWeek"
  | "yesterday"
  | "today"
  | "tomorrow"
  | "last7Days"
  | "lastMonth"
  | "thisMonth"
  | "nextMonth";

export type IconSetTypes =
  | "5Arrows"
  | "5ArrowsGray"
  | "5Boxes"
  | "5Quarters"
  | "5Rating"
  | "4Arrows"
  | "4ArrowsGray"
  | "4Rating"
  | "4RedToBlack"
  | "4TrafficLights"
  | "NoIcons"
  | "3Arrows"
  | "3ArrowsGray"
  | "3Flags"
  | "3Signs"
  | "3Stars"
  | "3Symbols"
  | "3Symbols2"
  | "3TrafficLights1"
  | "3TrafficLights2"
  | "3Triangles";

export type CfvoTypes =
  | "percentile"
  | "percent"
  | "num"
  | "min"
  | "max"
  | "formula"
  | "autoMin"
  | "autoMax";

export interface Cfvo {
  type: CfvoTypes;
  value?: number | string;
}

export interface ConditionalFormattingBaseRule {
  priority?: number;
  /**
   * Stop evaluating rules of lower priority for a cell this rule applies to (`stopIfTrue` in XLSX, `fStopIfTrue` in
   * XLSB and in an `.xls` `CFEx`). Absent means `false`.
   */
  stopIfTrue?: boolean;
  style?: Partial<Style>;
}

export interface ExpressionRuleType extends ConditionalFormattingBaseRule {
  type: "expression";
  formulae?: (string | number)[];
}

export interface CellIsRuleType extends ConditionalFormattingBaseRule {
  type: "cellIs";
  formulae?: (string | number)[];
  operator?: CellIsOperators;
}

export interface Top10RuleType extends ConditionalFormattingBaseRule {
  type: "top10";
  rank: number;
  percent: boolean;
  bottom?: boolean;
}

export interface AboveAverageRuleType extends ConditionalFormattingBaseRule {
  type: "aboveAverage";
  aboveAverage?: boolean;
  /** Include values equal to the average. */
  equalAverage?: boolean;
  /** Format only values this many standard deviations from the average (1–3). */
  stdDev?: number;
}

export interface ColorScaleRuleType extends ConditionalFormattingBaseRule {
  type: "colorScale";
  cfvo?: Cfvo[];
  color?: Partial<Color>[];
}

/**
 * One icon of a custom icon set: an icon of another set, by that set and its position there (0-based: `3Arrows` 0 is
 * the red down arrow). `NoIcons` draws none.
 */
export interface CfIcon {
  iconSet: IconSetTypes;
  /** The icon's position in `iconSet`. Absent, the icon of the slot it stands in: the first icon for the first slot. */
  iconId?: number;
}

export interface IconSetRuleType extends ConditionalFormattingBaseRule {
  type: "iconSet";
  showValue?: boolean;
  reverse?: boolean;
  /**
   * Whether the set is a custom one. The icons are `icons`, which make the set custom; `custom: true` without them
   * keeps the set's own icons and writes the rule in Excel 2010's extension, as a custom set is written.
   */
  custom?: boolean;
  iconSet?: IconSetTypes;
  cfvo?: Cfvo[];
  /**
   * The icons of a custom set, one per threshold in `cfvo`'s order, each picked from any set (Excel 2010). Readers
   * return them for such a set; written, they make the rule a custom set.
   */
  icons?: CfIcon[];
}

/**
 * The text-matching family.
 *
 * Readers return the rules XLSX names `containsText`, `containsBlanks`, `notContainsBlanks`, `containsErrors` and
 * `notContainsErrors` in this shape, with the XLSX type in `operator`. **They may also return three shapes this
 * union does not describe**, spelled as XLSX spells them: `{ type: "notContainsText", operator: "notContains" }`,
 * `{ type: "beginsWith", operator: "beginsWith" }` and `{ type: "endsWith", operator: "endsWith" }` — each with the
 * same `text` and `formulae` fields. Both writers accept all of these, and the two runtime-only rule types
 * `{ type: "uniqueValues" }` and `{ type: "duplicateValues" }`, which readers also return.
 */
export interface ContainsTextRuleType extends ConditionalFormattingBaseRule {
  type: "containsText";
  operator?: ContainsTextOperators;
  /** The search string, for `containsText` (and the runtime-only text conditions above). */
  text?: string;
  /** The formula a reader found in the file; a writer derives it from `operator` and `text` when absent. */
  formulae?: (string | number)[];
}

export interface TimePeriodRuleType extends ConditionalFormattingBaseRule {
  type: "timePeriod";
  timePeriod?: TimePeriodTypes;
  /** The formula a reader found in the file; a writer derives it from `timePeriod` when absent. */
  formulae?: (string | number)[];
}

/**
 * A data bar.
 *
 * A bar that states none of the Excel 2010 settings — `border`, `borderColor`, `gradient: false`, the negative-bar
 * settings and colours, `axisPosition`, `axisColor`, `direction`, a 0%–100% length, an `autoMin` / `autoMax`
 * threshold — is an Excel 2007 bar, and is written as one: a gradient bar over 10%–90% of the cell, with no axis, a
 * negative value drawn like any other. Excel saves such a bar the same way. Stating any of them gives the bar Excel
 * 2010's half, as Excel creates a bar: `axisPosition: "auto"` is the smallest way to ask for it. Unstated there,
 * negative bars are red and the axis black, as in a bar Excel creates; a reader gives them back stated.
 *
 * A colour is drawn only where its setting calls for it. `borderColor` asks for a border and `negativeBorderColor`
 * for a negative border of its own when `border` / `negativeBarBorderColorSameAsPositive` are unstated; a setting the
 * rule does state wins, so `border: false` with a `borderColor`, `negativeBarColorSameAsPositive: true` with a
 * `negativeFillColor`, or `axisPosition: "none"` with an `axisColor` writes no such colour.
 */
export interface DataBarRuleType extends ConditionalFormattingBaseRule {
  type: "dataBar";
  gradient?: boolean;
  minLength?: number;
  maxLength?: number;
  showValue?: boolean;
  border?: boolean;
  negativeBarColorSameAsPositive?: boolean;
  negativeBarBorderColorSameAsPositive?: boolean;
  axisPosition?: "auto" | "middle" | "none";
  direction?: "context" | "leftToRight" | "rightToLeft";
  cfvo?: Cfvo[];
  color?: Partial<Color>;
  negativeFillColor?: Partial<Color>;
  borderColor?: Partial<Color>;
  negativeBorderColor?: Partial<Color>;
  axisColor?: Partial<Color>;
}

/**
 * A conditional-formatting rule.
 *
 * Readers can also return rules outside this union — the text conditions `notContainsText`, `beginsWith` and
 * `endsWith`, and `uniqueValues` / `duplicateValues` — see {@link ContainsTextRuleType}. Writers accept them.
 */
export type ConditionalFormattingRule =
  | ExpressionRuleType
  | CellIsRuleType
  | Top10RuleType
  | AboveAverageRuleType
  | ColorScaleRuleType
  | IconSetRuleType
  | ContainsTextRuleType
  | TimePeriodRuleType
  | DataBarRuleType;

export interface ConditionalFormattingOptions {
  ref: string;
  rules: ConditionalFormattingRule[];
}

// ============================================================================
// Table Types
// ============================================================================
export interface TableStyleProperties {
  theme?: string;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
}

export interface TableColumnProperties {
  name: string;
  filterButton?: boolean;
  totalsRowLabel?: string;
  totalsRowFunction?:
    | "none"
    | "average"
    | "countNums"
    | "count"
    | "max"
    | "min"
    | "stdDev"
    | "var"
    | "sum"
    | "custom";
  totalsRowFormula?: string;
  totalsRowResult?: CellFormulaValue["result"];
  /**
   * Formula applied to every data row in this column.
   * Corresponds to the OOXML `<calculatedColumnFormula>` element.
   */
  calculatedColumnFormula?: string;
  style?: Partial<Style>;
}

export interface TableProperties {
  name: string;
  displayName?: string;
  ref: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  /**
   * When true, expands implicit structured references like [@A] to
   * TableName[[#This Row],[A]] when storing table row formulas.
   *
   * Default: false (keeps formulas as provided, e.g. [@A]).
   */
  qualifyImplicitStructuredReferences?: boolean;
  style?: TableStyleProperties;
  columns: TableColumnProperties[];
  /**
   * Table data rows. Each row is an array of cell values aligned with
   * `columns`. A cell may be any `CellValue` (scalars, dates, rich text,
   * hyperlinks, error values, ...) or a `CellFormulaValue` when the cell
   * stores a formula.
   */
  rows: Array<Array<CellValue | CellFormulaValue>>;
}

// ============================================================================
// Worksheet Options
// ============================================================================
export interface AddWorksheetOptions {
  properties?: Partial<WorksheetProperties>;
  pageSetup?: Partial<PageSetup>;
  headerFooter?: Partial<HeaderFooter>;
  views?: Array<Partial<WorksheetView>>;
  state?: WorksheetState;
  /** Specifies whether to use shared strings. Overrides workbook setting. */
  useSharedStrings?: boolean;
  /** Apply an auto filter to the worksheet */
  autoFilter?: AutoFilter;
}

// ============================================================================
// Row Break Types
// ============================================================================
/**
 * A page break between rows, as `CT_Break` describes it (ECMA-376 §18.3.1.1). Every index is zero-based, as the file
 * stores it: the break sits above row `id + 1` — so `id: 20` starts a page at row 21 — and spans columns `min` to
 * `max`.
 */
export interface RowBreak {
  /** The zero-based row the break sits above, which is the one-based number of the last row before it. */
  id: number;
  /** The zero-based last column the break spans; Excel writes `16383` (XFD). */
  max: number;
  /** The zero-based first column the break spans; absent is the schema's default, 0 (column A). */
  min?: number;
  /** `1` when a person placed the break, `0` for one Excel computed from the page size. */
  man: number;
  /** `1` when a pivot table created the break; absent is the schema's default, false. */
  pt?: number;
}

// ============================================================================
// Column Break Types
// ============================================================================
/** A page break between columns: {@link RowBreak} with the axes swapped — `id` is a column, `min`/`max` rows. */
export interface ColBreak {
  /** The zero-based column the break sits left of, which is the one-based number of the last column before it. */
  id: number;
  /** The zero-based last row the break spans; Excel writes `1048575`. */
  max: number;
  /** The zero-based first row the break spans; absent is the schema's default, 0 (row 1). */
  min?: number;
  /** `1` when a person placed the break, `0` for one Excel computed from the page size. */
  man: number;
  /** `1` when a pivot table created the break; absent is the schema's default, false. */
  pt?: number;
}

// ============================================================================
// Ignored Error Types
// ============================================================================
export interface IgnoredError {
  /** Cell reference range, e.g. "A1:B10" or "A1:XFD1048576" */
  ref: string;
  /** Ignore "Number Stored as Text" errors (green triangle) */
  numberStoredAsText?: boolean;
  /** Ignore formula errors */
  formula?: boolean;
  /** Ignore formula range errors */
  formulaRange?: boolean;
  /** Ignore unlocked formula errors */
  unlockedFormula?: boolean;
  /** Ignore empty cell reference errors */
  emptyCellReference?: boolean;
  /** Ignore list data validation errors */
  listDataValidation?: boolean;
  /** Ignore calculated column errors */
  calculatedColumn?: boolean;
  /** Ignore eval errors */
  evalError?: boolean;
  /** Ignore two-digit text year errors */
  twoDigitTextYear?: boolean;
}
