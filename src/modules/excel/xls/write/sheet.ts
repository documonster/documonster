import type { KeptAttributes } from "@excel/core/kept-attributes";
import type { WorksheetModel } from "@excel/core/worksheet";
import type { DataValidationRule } from "@excel/types";
import { encodeCell } from "@excel/utils/address";
import { parseLegacyPasswordHash } from "@excel/utils/legacy-password";
import { slideFormula } from "@excel/utils/shared-formula";
import { splitValidation } from "@excel/utils/validation-anchor";
/**
 * One worksheet substream ([MS-XLS] 2.1.7.20.5, `WORKSHEETCONTENT`).
 *
 * Built in two steps because BIFF8 is positional. {@link prepareWorksheet} visits the model — interning strings and
 * formats, encoding formulas, collecting what cannot be written — and the workbook's globals cannot be laid out until
 * every sheet has been visited (the string table, the formats and the `ExternSheet` table all grow while it happens).
 * The substream itself is then written by {@link PreparedWorksheet.write} at its final offset in the `Workbook`
 * stream, because the `Index` record holds the *absolute* offset of every `DbCell`.
 *
 * Cells are written in blocks of 32 rows — the `Row` records, then the cells of those rows, then a `DbCell` that
 * points back at them — which is the layout `Index` and `DbCell` describe and Excel relies on to seek.
 */
import { codeNameRecord, sheetCalcRecords } from "@excel/xls/biff/book-settings";
import { BiffId, BofType, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import {
  bofPayload,
  BiffStreamBuilder,
  encodeContinuedString,
  shortXlUnicodeString,
  xlUnicodeString
} from "@excel/xls/biff/writer";
import {
  BIFF8_MAX_COLUMNS,
  BIFF8_MAX_ROWS,
  encodeBiff8Formula,
  encodePtgExp,
  type Biff8Formula,
  type Biff8FormulaContext
} from "@excel/xls/formula/ptg-encode";
import { prepareAutoFilter } from "@excel/xls/write/autofilter";
import { appendBackground } from "@excel/xls/write/background";
import { prepareConditionalFormats } from "@excel/xls/write/conditional";
import { writeSheetDrawing, type DrawingGroup } from "@excel/xls/write/drawing";
import {
  appendHeaderFooterPicture,
  headerFooterDrawing,
  prepareHeaderPictureShapes
} from "@excel/xls/write/header-pictures";
import { encodeHyperlinks } from "@excel/xls/write/hyperlinks";
import { prepareNotes } from "@excel/xls/write/notes";
import type { Palette } from "@excel/xls/write/palette";
import { preparePictureShapes, type XlsPictures } from "@excel/xls/write/pictures";
import type { WrittenStyles } from "@excel/xls/write/styles";
import {
  boundingTopLeft,
  encodeRk,
  rangeReference,
  tryDecodeRange,
  type BiffRange
} from "@excel/xlsb/binary";
import { validationFlags } from "@excel/xlsb/data-validation";
import { errorCodeOf } from "@excel/xlsb/error-values";
import type { SheetBreak } from "@excel/xlsb/page-breaks";
import { PANE } from "@excel/xlsb/pane";
import { internStyle, type CellFormatTable } from "@excel/xlsb/styles";
import {
  breaksFromModel,
  columnsFromModel,
  mergesFromModel,
  paneFromModel,
  sheetRowsFromModel,
  validationsFromModel
} from "@excel/xlsb/write/model-adapter";
import type { SharedStringTable } from "@excel/xlsb/write/shared-strings";
import type { SheetCell, SheetRow } from "@excel/xlsb/write/types";
import type { RegisteredFunctions } from "@formula/syntax/array-result";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { dateToExcel } from "@utils/utils";

/** The longest text a cell holds. */
const MAX_CELL_TEXT = 32_767;

/** The longest `Header` / `Footer` text ([MS-XLS] 2.4.136). */
const MAX_HEADER_FOOTER = 255;
/** `HeaderFooter` ([MS-XLS] 2.4.137): the even-page and first-page texts and their flags. */
const HEADER_FOOTER = 0x089c;
/** The longest texts a `DV` record holds ([MS-XLS] 2.4.123). */
const DV_TEXT_LIMITS = { promptTitle: 32, errorTitle: 32, prompt: 255, error: 225 } as const;
/** Why a `DV` is not written as one record: what is refused this way is split over several. */
const RECORD_TOO_LARGE = "more ranges and formula than one .xls record holds";
/** `Formula` before its `rgce`: cell head, result, flags, `chn`, `cce`. */
const FORMULA_HEAD = 6 + 8 + 2 + 4 + 2;
/** `Array` before its `rgce`. */
const ARRAY_HEAD = 6 + 2 + 4 + 2;

/** Rows per `DbCell` block. */
const ROWS_PER_BLOCK = 32;
/** `MergeCells` holds at most this many ranges per record. */
const MERGES_PER_RECORD = 1026;

/** What a sheet needs from the workbook to be prepared. */
export interface WorksheetInput {
  readonly worksheet: WorksheetModel;
  readonly name: string;
  /** Tab position. */
  readonly index: number;
  readonly date1904: boolean;
  /** The workbook's calculation settings, which every sheet's calculation records state. */
  readonly calc?: {
    readonly kept?: KeptAttributes;
    readonly iterate?: boolean;
    readonly iterateCount?: number;
    readonly iterateDelta?: number;
  };
  readonly strings: SharedStringTable;
  readonly formats: CellFormatTable;
  readonly formula: Biff8FormulaContext;
  /** Whether this is the workbook's active tab. */
  readonly active: boolean;
  /** Whether the tab is selected (the active one, or one a view selects). */
  readonly selected: boolean;
  readonly functions?: RegisteredFunctions;
  /** The workbook's palette, for resolving the tab colour; indices are assigned once every sheet is visited. */
  readonly palette: Palette;
  /** The workbook's drawing-id allocator, for the sheet's notes and other shapes. */
  readonly drawings: DrawingGroup;
  /** The workbook's images, in the drawing group's BLIP store, for the sheet's pictures. */
  readonly pictures: XlsPictures;
  /** The headers' and footers' drawing group, and their images in its BLIP store. */
  readonly headerDrawings: DrawingGroup;
  readonly headerPictures: XlsPictures;
  /** The sheet's background as a `BkHim` payload, or why it cannot be written; absent when it has none. */
  readonly background?: { readonly payload: Uint8Array } | { readonly reason: string };
}

/** A sheet visited and ready to be laid out. */
export interface PreparedWorksheet {
  /** What did not survive, already qualified with the sheet name. */
  readonly losses: readonly string[];
  /** The tab colour, `RRGGBB`, so the palette can hold it. */
  readonly tabColor?: string;
  /** Other colours the sheet's records name outside an `XF` (conditional formats), `RRGGBB`. */
  readonly colors: readonly string[];
  /** Conditional-format colours the palette approximates, qualified with the sheet name, once it is laid out. */
  approximatedColors(palette: Palette): string[];
  /** Write the substream; `base` is the offset of its `BOF` in the `Workbook` stream. */
  write(base: number, styles: WrittenStyles): Uint8Array;
}

/** One cell's records, before the format index is known. */
interface PreparedCell {
  readonly row: number;
  readonly column: number;
  /** `CellFormatTable` index. */
  readonly format: number;
  /** Records after the six-byte `Cell` head (row, column, ixfe), each with its id. */
  readonly records: readonly {
    readonly id: number;
    readonly body: Uint8Array;
    readonly plain?: boolean;
    /** Records already encoded whole — a `String` with its `Continue`s — instead of `id` and `body`. */
    readonly encoded?: Uint8Array;
  }[];
}

interface PreparedRow {
  readonly row: number;
  readonly format: number;
  readonly heightPoints?: number;
  /** See `SheetRow.autoHeight`: written without `fUnsynced`, so Excel fits the row again. */
  readonly autoHeight: boolean;
  readonly hidden: boolean;
  readonly outlineLevel: number;
  readonly collapsed: boolean;
  readonly cells: PreparedCell[];
}

/** Visit a worksheet — see the module comment. */
export function prepareWorksheet(input: WorksheetInput): PreparedWorksheet {
  const { worksheet, name, formats, strings, date1904 } = input;
  const losses: string[] = [];
  const lose = (what: string): void => {
    losses.push(`${name}!${what}`);
  };
  const loseSheet = (what: string): void => {
    losses.push(`${name}: ${what}`);
  };

  // ---------------------------------------------------------------------------------------------------------------
  // Cells.
  // ---------------------------------------------------------------------------------------------------------------
  const sheetRows = sheetRowsFromModel(worksheet, date1904, new Map(), [], input.functions);
  const masters = new Map<string, { readonly formula: string; readonly array: boolean }>();
  for (const row of sheetRows) {
    for (const cell of row.cells) {
      if (cell.formula !== undefined && cell.ref !== undefined && cell.shareType !== undefined) {
        masters.set(addressOf(cell.row, cell.column), {
          formula: cell.formula,
          array: cell.shareType === "array"
        });
      }
    }
  }
  const writtenArrays = new Set<string>();
  let beyondGrid = 0;
  const rows: PreparedRow[] = [];
  for (const sheetRow of [...sheetRows].sort((left, right) => left.row - right.row)) {
    if (sheetRow.row >= BIFF8_MAX_ROWS) {
      beyondGrid += sheetRow.cells.length;
      continue;
    }
    const cells: PreparedCell[] = [];
    for (const cell of [...sheetRow.cells].sort((left, right) => left.column - right.column)) {
      if (cell.column >= BIFF8_MAX_COLUMNS) {
        beyondGrid++;
        continue;
      }
      const address = addressOf(cell.row, cell.column);
      if (cell.unsupported !== undefined) {
        lose(`${address}: ${cell.unsupported}`);
      }
      const format = internStyle(formats, cell, { date: cell.value instanceof Date });
      cells.push({
        row: cell.row,
        column: cell.column,
        format,
        records: cellRecords(cell, address)
      });
    }
    rows.push({
      row: sheetRow.row,
      format: rowFormat(sheetRow),
      ...(sheetRow.heightPoints === undefined ? {} : { heightPoints: sheetRow.heightPoints }),
      autoHeight: sheetRow.autoHeight === true,
      hidden: (sheetRow as { hidden?: boolean }).hidden === true,
      outlineLevel: Math.min(7, (sheetRow as { outlineLevel?: number }).outlineLevel ?? 0),
      collapsed: (sheetRow as { collapsed?: boolean }).collapsed === true,
      cells
    });
  }
  if (beyondGrid > 0) {
    loseSheet(`${beyondGrid} cell(s) beyond row 65,536 or column IV, the edge of an .xls sheet`);
  }

  function rowFormat(row: SheetRow): number {
    return internStyle(formats, row);
  }

  /** A cell's records, value and formula alike — see `cellValueRecords` and `formulaRecords`. */
  function cellRecords(cell: SheetCell, address: string): PreparedCell["records"] {
    // A follower of a shared formula is written as the master's formula slid to this cell — BIFF8's `ShrFmla` would
    // need the template re-encoded with relative tokens, and an ordinary formula per cell computes the same thing.
    if (cell.sharedFormula !== undefined) {
      const master = masters.get(cell.sharedFormula);
      if (master?.array === true) {
        const range = tryDecodeRange(cell.sharedFormula);
        if (range !== undefined && writtenArrays.has(cell.sharedFormula)) {
          return formulaValueRecords(cell, {
            rgce: encodePtgExp(range.firstRow, range.firstColumn),
            extra: new Uint8Array(0)
          });
        }
        lose(`${address}: array formula (its master ${cell.sharedFormula} was not written)`);
        return valueRecords(cell, address);
      }
      if (master !== undefined) {
        return formulaRecords(
          { ...cell, formula: slideFormula(master.formula, cell.sharedFormula, address) },
          address
        );
      }
      lose(`${address}: shared formula (its master ${cell.sharedFormula} was not written)`);
      return valueRecords(cell, address);
    }
    if (cell.formula !== undefined) {
      return formulaRecords(cell, address);
    }
    return valueRecords(cell, address);
  }

  function formulaRecords(cell: SheetCell, address: string): PreparedCell["records"] {
    const array = cell.shareType === "array" && cell.ref !== undefined;
    const range = array ? tryDecodeRange(cell.ref) : undefined;
    let encoded: Biff8Formula;
    try {
      encoded = encodeBiff8Formula(
        cell.formula!,
        input.formula,
        `${name}!${address}`,
        array ? "array" : undefined
      );
    } catch (cause) {
      lose(`${address}: ${formulaReason(cause)}`);
      return valueRecords(cell, address);
    }
    const bodySize = encoded.rgce.length + encoded.extra.length;
    if (
      FORMULA_HEAD + bodySize > MAX_RECORD_DATA ||
      (array && ARRAY_HEAD + bodySize > MAX_RECORD_DATA)
    ) {
      // `Formula` and `Array` take no `Continue`: the array constants are more than one record holds.
      lose(`${address}: formula (array constants longer than an .xls record holds)`);
      return valueRecords(cell, address);
    }
    if (!array) {
      return formulaValueRecords(cell, encoded);
    }
    if (
      range === undefined ||
      range.lastRow >= BIFF8_MAX_ROWS ||
      range.lastColumn >= BIFF8_MAX_COLUMNS
    ) {
      lose(`${address}: array formula over ${cell.ref}, beyond the edge of an .xls sheet`);
      return valueRecords(cell, address);
    }
    if (cell.isDynamicArray === true) {
      lose(`${address}: dynamic array (written as a legacy array formula over ${cell.ref})`);
    }
    writtenArrays.add(address);
    // The master holds a `PtgExp` to itself; the expression is the `Array` record after it.
    const records = [
      ...formulaValueRecords(cell, {
        rgce: encodePtgExp(range.firstRow, range.firstColumn),
        extra: new Uint8Array(0)
      })
    ];
    const arrayRecord = {
      id: BiffId.Array,
      plain: true,
      body: concatUint8Arrays([
        new BinaryWriter()
          .writeUint16(range.firstRow)
          .writeUint16(range.lastRow)
          .writeUint8(range.firstColumn)
          .writeUint8(range.lastColumn)
          .writeUint16(0) // grbit
          .writeUint32(0) // chn
          .writeUint16(encoded.rgce.length)
          .toUint8Array(),
        encoded.rgce,
        encoded.extra
      ])
    };
    // `Array` goes between the master's `Formula` and its `String`.
    const stringAt = records.findIndex(entry => entry.id === BiffId.String);
    if (stringAt === -1) {
      records.push(arrayRecord);
    } else {
      records.splice(stringAt, 0, arrayRecord);
    }
    return records;
  }

  /** A `Formula` record with the cached result, and a `String` record after it for a text result. */
  function formulaValueRecords(cell: SheetCell, encoded: Biff8Formula): PreparedCell["records"] {
    const value = cell.value instanceof Date ? dateToExcel(cell.value, date1904) : cell.value;
    const result = new Uint8Array(8);
    let text: string | undefined;
    if (typeof value === "number" && Number.isFinite(value)) {
      new DataView(result.buffer).setFloat64(0, value, true);
    } else {
      // A non-number result: the first byte says which, and the last two are 0xFFFF so it cannot be a double.
      result[6] = 0xff;
      result[7] = 0xff;
      if (typeof value === "string") {
        if (value === "") {
          result[0] = 0x03;
        } else {
          result[0] = 0x00;
          text = truncated(value, cell);
        }
      } else if (typeof value === "boolean") {
        result[0] = 0x01;
        result[2] = value ? 1 : 0;
      } else if (isError(value) && errorCodeOf(value.error) !== undefined) {
        result[0] = 0x02;
        result[2] = errorCodeOf(value.error)!;
      } else {
        // No cached result: Excel recalculates on open, and an unevaluated formula is a cached zero.
        result.fill(0);
      }
    }
    const records: { id: number; body: Uint8Array; plain?: boolean; encoded?: Uint8Array }[] = [
      {
        id: BiffId.Formula,
        body: concatUint8Arrays([
          result,
          new BinaryWriter()
            .writeUint16(0) // grbit
            .writeUint32(0) // chn
            .writeUint16(encoded.rgce.length)
            .toUint8Array(),
          encoded.rgce,
          encoded.extra
        ])
      }
    ];
    if (text !== undefined) {
      // Up to 32,767 characters: more than one record, so the `String` continues ([MS-XLS] 2.1.7.20.5 `FORMULA`).
      records.push({
        id: BiffId.String,
        body: new Uint8Array(0),
        encoded: encodeContinuedString(BiffId.String, text)
      });
    }
    return records;
  }

  function valueRecords(cell: SheetCell, address: string): PreparedCell["records"] {
    const value = cell.value;
    if (value === null || value === undefined) {
      return [{ id: BiffId.Blank, body: new Uint8Array(0) }];
    }
    if (typeof value === "number" || value instanceof Date) {
      return [numberRecord(value instanceof Date ? dateToExcel(value, date1904) : value)];
    }
    if (typeof value === "boolean") {
      return [{ id: BiffId.BoolErr, body: Uint8Array.of(value ? 1 : 0, 0) }];
    }
    if (typeof value === "string") {
      return [sstRecord(strings.intern(truncated(value, cell)))];
    }
    if (isError(value)) {
      const code = errorCodeOf(value.error);
      if (code !== undefined) {
        return [{ id: BiffId.BoolErr, body: Uint8Array.of(code, 1) }];
      }
    }
    if (isRichText(value)) {
      const runs = value.richText;
      const total = runs.reduce((length, run) => length + (run.text ?? "").length, 0);
      if (total > MAX_CELL_TEXT) {
        lose(`${address}: text longer than ${MAX_CELL_TEXT} characters, cut to fit`);
        return [
          sstRecord(
            strings.intern(
              runs
                .map(run => run.text ?? "")
                .join("")
                .slice(0, MAX_CELL_TEXT)
            )
          )
        ];
      }
      return [sstRecord(strings.internRich(runs, formats))];
    }
    lose(`${address}: cell value`);
    return [{ id: BiffId.Blank, body: new Uint8Array(0) }];
  }

  function truncated(text: string, cell: SheetCell): string {
    if (text.length <= MAX_CELL_TEXT) {
      return text;
    }
    lose(
      `${addressOf(cell.row, cell.column)}: text longer than ${MAX_CELL_TEXT} characters, cut to fit`
    );
    return text.slice(0, MAX_CELL_TEXT);
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Columns.
  // ---------------------------------------------------------------------------------------------------------------
  const columns = columnsFromModel(worksheet)
    .filter(column => column.firstColumn < BIFF8_MAX_COLUMNS)
    .map(column => ({
      ...column,
      // A column range past IV — a whole-sheet style — stops at the sheet's edge, where the grid ends anyway.
      lastColumn: Math.min(column.lastColumn, BIFF8_MAX_COLUMNS - 1),
      format: internStyle(formats, column)
    }));

  // ---------------------------------------------------------------------------------------------------------------
  // Merges.
  // ---------------------------------------------------------------------------------------------------------------
  const merges = mergesFromModel(worksheet);
  for (const entry of merges.unsupported) {
    lose(entry);
  }
  const mergeRanges = merges.ranges.filter(range => {
    if (range.lastRow < BIFF8_MAX_ROWS && range.lastColumn < BIFF8_MAX_COLUMNS) {
      return true;
    }
    lose(`${rangeReference(range)}: merge range beyond the edge of an .xls sheet`);
    return false;
  });

  const conditionalFormats = prepareConditionalFormats(
    worksheet,
    input.formula,
    input.palette,
    loseSheet
  );
  const hyperlinks = encodeHyperlinks(worksheet, lose);
  const notes = prepareNotes(worksheet, formats, lose);
  const autoFilter = prepareAutoFilter(worksheet, loseSheet);
  const pictures = preparePictureShapes(worksheet, input.pictures, loseSheet);
  const shapeCount = notes.count + (autoFilter?.shapes.length ?? 0) + pictures.length;
  const drawingIds = shapeCount === 0 ? undefined : input.drawings.allocate(shapeCount);
  if (input.background !== undefined && "reason" in input.background) {
    loseSheet(input.background.reason);
  }
  const headerShapes = prepareHeaderPictureShapes(worksheet, input.headerPictures, loseSheet);
  const headerDrawing =
    headerShapes.length === 0
      ? undefined
      : headerFooterDrawing(headerShapes, input.headerDrawings.allocate(headerShapes.length));

  // ---------------------------------------------------------------------------------------------------------------
  // Data validations.
  // ---------------------------------------------------------------------------------------------------------------
  const validations: Uint8Array[] = [];
  for (const validation of validationsFromModel(worksheet)) {
    const encoded = encodeValidationRecords(validation.ranges, validation.rule);
    if (typeof encoded === "string") {
      lose(`${validation.ranges.join(" ")}: data validation (${encoded})`);
    } else {
      validations.push(...encoded);
    }
  }

  /**
   * One `DV` record for the rule, or several when its ranges do not fit in one — 8,224 bytes, eight to a range, so
   * about a thousand. Each half states the rule from its own corner, so the records are the same validation over the
   * same cells; a single range that still does not fit is lost.
   */
  function encodeValidationRecords(
    references: readonly string[],
    rule: DataValidationRule
  ): Uint8Array[] | string {
    const encoded = encodeValidationParts(references, rule);
    // Reported once for the rule, however many records it takes — and only when it is written: a rule that is lost
    // is reported as lost, not as cut too.
    if (typeof encoded !== "string") {
      for (const field of Object.keys(DV_TEXT_LIMITS) as (keyof typeof DV_TEXT_LIMITS)[]) {
        const limit = DV_TEXT_LIMITS[field];
        if ((rule[field]?.length ?? 0) > limit) {
          lose(
            `${references.join(" ")}: data validation ${field} longer than ${limit} characters, cut to fit`
          );
        }
      }
    }
    return encoded;
  }

  function encodeValidationParts(
    references: readonly string[],
    rule: DataValidationRule
  ): Uint8Array[] | string {
    const encoded = encodeValidation(references, rule);
    if (encoded !== RECORD_TOO_LARGE || references.length < 2) {
      return typeof encoded === "string" ? encoded : [encoded];
    }
    const halves = splitValidation({ ranges: references, rule }, Math.ceil(references.length / 2));
    if (halves === undefined) {
      return encoded;
    }
    const records: Uint8Array[] = [];
    for (const half of halves) {
      const part = encodeValidationParts(half.ranges, half.rule);
      if (typeof part === "string") {
        return part;
      }
      records.push(...part);
    }
    return records;
  }

  function encodeValidation(
    references: readonly string[],
    rule: DataValidationRule
  ): Uint8Array | string {
    const flagged = validationFlags(rule);
    if (flagged === undefined) {
      return `type ${rule.type}`;
    }
    const ranges = references
      .map(reference => tryDecodeRange(reference))
      .filter(
        (range): range is BiffRange =>
          range !== undefined &&
          range.firstRow < BIFF8_MAX_ROWS &&
          range.firstColumn < BIFF8_MAX_COLUMNS
      )
      .map(range => ({
        ...range,
        lastRow: Math.min(range.lastRow, BIFF8_MAX_ROWS - 1),
        lastColumn: Math.min(range.lastColumn, BIFF8_MAX_COLUMNS - 1)
      }));
    if (ranges.length === 0) {
      return "no range inside an .xls sheet";
    }
    const formulae = (rule as { formulae?: readonly (string | number | Date)[] }).formulae ?? [];
    const formula = (value: string | number | Date | undefined): Uint8Array | string => {
      if (value === undefined) {
        return new Uint8Array(4);
      }
      const text =
        typeof value === "number"
          ? String(value)
          : value instanceof Date
            ? String(dateToExcel(value, date1904))
            : value.startsWith("=")
              ? value.slice(1)
              : value;
      // An explicit list — `"a,b,c"` — is one string token whose items BIFF8 separates with NUL.
      const literal = rule.type === "list" ? quotedLiteral(text) : undefined;
      let encoded: Biff8Formula;
      if (literal !== undefined) {
        if (literal.length > 255) {
          return "an explicit list longer than 255 characters";
        }
        encoded = {
          rgce: concatUint8Arrays([
            Uint8Array.of(0x17),
            shortXlUnicodeString(literal.split(",").join("\u0000"))
          ]),
          extra: new Uint8Array(0)
        };
      } else {
        const where = `${name}!${references.join(" ")} validation`;
        const role = rule.type === "list" ? "list" : "validation";
        // A validation states its formula once for every cell it covers, so a relative axis is an offset from the
        // top-left of its ranges — `PtgRefN`/`PtgAreaN`, as Excel and LibreOffice write it.
        const template: Biff8FormulaContext = {
          ptg: { ...input.formula.ptg, origin: validationAnchor(ranges), relativeToOrigin: true },
          addins: input.formula.addins
        };
        try {
          encoded = encodeBiff8Formula(text, template, where, role);
        } catch {
          // A template holds no reference to another sheet — a 3D token stores a position and has no offset form. Such
          // a formula is written with positions, which is exact as long as those references are absolute.
          try {
            encoded = encodeBiff8Formula(text, input.formula, where, role);
          } catch (cause) {
            return formulaReason(cause);
          }
          if (encoded.relative3d === true) {
            return "a relative reference to another sheet, which a validation cannot hold";
          }
        }
      }
      return concatUint8Arrays([
        new BinaryWriter().writeUint16(encoded.rgce.length).writeUint16(0).toUint8Array(),
        encoded.rgce,
        encoded.extra
      ]);
    };
    const first = formula(formulae[0]);
    const second = flagged.takesTwo ? formula(formulae[1]) : new Uint8Array(4);
    if (typeof first === "string") {
      return first;
    }
    if (typeof second === "string") {
      return second;
    }
    const explicitList =
      rule.type === "list" &&
      formulae[0] !== undefined &&
      typeof formulae[0] === "string" &&
      quotedLiteral(formulae[0].replace(/^=/, "")) !== undefined;
    // `fStrLookup` (bit 7) is BIFF8's own; the rest of the word is the one `BrtDVal` stores.
    const flags = flagged.flags | (explicitList ? 1 << 7 : 0);
    const sqref = new BinaryWriter().writeUint16(ranges.length);
    for (const range of ranges) {
      sqref
        .writeUint16(range.firstRow)
        .writeUint16(range.lastRow)
        .writeUint16(range.firstColumn)
        .writeUint16(range.lastColumn);
    }
    const payload = concatUint8Arrays([
      new BinaryWriter().writeUint32(flags >>> 0).toUint8Array(),
      dvString("promptTitle"),
      dvString("errorTitle"),
      dvString("prompt"),
      dvString("error"),
      first,
      second,
      sqref.toUint8Array()
    ]);
    if (payload.length > MAX_RECORD_DATA) {
      return RECORD_TOO_LARGE;
    }
    return payload;

    /** A validation text, cut to what `DV` holds; an empty one is a single NUL, as Excel writes it. */
    function dvString(field: keyof typeof DV_TEXT_LIMITS): Uint8Array {
      const text = rule[field];
      const limit = DV_TEXT_LIMITS[field];
      if (text === undefined || text === "") {
        return xlUnicodeString("\u0000");
      }
      // Cut to fit, and reported by `encodeValidationRecords`.
      return xlUnicodeString(text.slice(0, limit));
    }
  }

  // ---------------------------------------------------------------------------------------------------------------
  // View, page setup, protection.
  // ---------------------------------------------------------------------------------------------------------------
  const view = (worksheet.views ?? [])[0] as
    | {
        showGridLines?: boolean;
        showRowColHeaders?: boolean;
        showFormulas?: boolean;
        showZeros?: boolean;
        showOutlineSymbols?: boolean;
        showWhiteSpace?: boolean;
        windowProtection?: boolean;
        rightToLeft?: boolean;
        zoomScale?: number;
        activeCell?: string;
        style?: string;
        state?: string;
      }
    | undefined;
  const pane = paneFromModel(worksheet);
  if ((worksheet.views ?? []).length > 1) {
    loseSheet(`additional sheet view (${worksheet.views.length - 1})`);
  }
  if (view?.style === "pageLayout") {
    loseSheet("page layout view");
  }
  // BIFF8's `Window2` has no flag for either; Excel 2007 keeps them in records this writer does not emit.
  if (view?.showWhiteSpace === false) {
    loseSheet("view: page-layout white space hidden");
  }
  if (view?.windowProtection === true) {
    loseSheet("view: window protection");
  }
  const tabColor = worksheet.properties?.tabColor;
  const setup = worksheet.pageSetup;
  const headerFooter = worksheet.headerFooter;
  const header = headerFooterText(headerFooter?.oddHeader, "header");
  const footer = headerFooterText(headerFooter?.oddFooter, "footer");
  // `HorzBrk` / `VertBrk` (MS-XLS) store the model's zero-based indices in 16 bits, and have no flag for who placed a
  // break: every one is a manual break. So, as in XLSB, an automatic break — Excel's own pagination, recomputed on
  // open — is not written, rather than being pinned as a manual one.
  const breaks = breaksFromModel(worksheet);
  const rowBreaks = xlsBreaks(breaks.rows, BIFF8_MAX_COLUMNS - 1);
  const columnBreaks = xlsBreaks(breaks.columns, BIFF8_MAX_ROWS - 1);
  const unplaced = rowBreaks.unplaced + columnBreaks.unplaced;
  if (unplaced > 0) {
    loseSheet(
      `${unplaced} page break(s) at a row or column past 65,536, which an .xls record cannot hold`
    );
  }
  const pivotBreaks = [...rowBreaks.placed, ...columnBreaks.placed].filter(
    entry => entry.pt === 1
  ).length;
  if (pivotBreaks > 0) {
    loseSheet(`pivot table flag of ${pivotBreaks} page break(s)`);
  }
  const tabRgb = input.palette.resolve(tabColor);

  return {
    losses,
    colors: conditionalFormats.colors,
    approximatedColors: palette =>
      conditionalFormats.approximated(palette).map(entry => `${name}: ${entry}`),
    ...(tabRgb === undefined ? {} : { tabColor: tabRgb }),
    write(base, styles) {
      return writeSubstream(base, styles);
    }
  };

  function writeSubstream(base: number, styles: WrittenStyles): Uint8Array {
    const stream = new BiffStreamBuilder();
    const ixfe = (format: number): number => styles.xfIndexOf(format);
    stream.append(BiffId.Bof, bofPayload(BofType.Worksheet));

    const firstRow = rows.length === 0 ? 0 : rows[0]!.row;
    const lastRow = rows.length === 0 ? 0 : rows[rows.length - 1]!.row;
    const blocks: PreparedRow[][] = [];
    for (const row of rows) {
      const block = Math.floor(row.row / ROWS_PER_BLOCK);
      const last = blocks[blocks.length - 1];
      if (last !== undefined && Math.floor(last[0]!.row / ROWS_PER_BLOCK) === block) {
        last.push(row);
      } else {
        blocks.push([row]);
      }
    }
    // `Index`: rwMic, rwMac, the `DefColWidth` position, then one `DbCell` position per block — patched below.
    const index = new BinaryWriter()
      .writeUint32(0)
      .writeUint32(firstRow)
      .writeUint32(rows.length === 0 ? 0 : lastRow + 1)
      .writeUint32(0);
    for (let block = 0; block < blocks.length; block++) {
      index.writeUint32(0);
    }
    const indexAt = stream.append(BiffId.Index, index.toUint8Array());

    for (const [id, payload] of sheetCalcRecords(input.calc?.kept, input.calc)) {
      stream.append(id, payload);
    }
    stream.append(BiffId.PrintRowCol, u16(setup?.showRowColHeaders ? 1 : 0));
    stream.append(BiffId.PrintGrid, u16(setup?.showGridLines ? 1 : 0));
    stream.append(BiffId.GridSet, u16(1));

    const outlineRows = Math.max(0, ...rows.map(row => row.outlineLevel));
    const outlineColumns = Math.max(0, ...columns.map(column => column.outlineLevel ?? 0));
    stream.append(
      BiffId.Guts,
      new BinaryWriter()
        .writeUint16(outlineRows > 0 ? 14 * (outlineRows + 1) : 0)
        .writeUint16(outlineColumns > 0 ? 14 * (outlineColumns + 1) : 0)
        .writeUint16(outlineRows > 0 ? outlineRows + 1 : 0)
        .writeUint16(outlineColumns > 0 ? outlineColumns + 1 : 0)
        .toUint8Array()
    );
    const defaultHeight = worksheet.properties?.defaultRowHeight ?? 15;
    stream.append(
      BiffId.DefaultRowHeight,
      new BinaryWriter()
        .writeUint16(defaultHeight === 15 ? 0 : 0x0001)
        .writeUint16(Math.round(defaultHeight * 20))
        .toUint8Array()
    );
    const summary = worksheet.properties?.outlineProperties;
    let wsBool = 0x0401; // fShowAutoBreaks, fDspGuts
    wsBool |= summary?.summaryBelow === false ? 0 : 0x0040;
    wsBool |= summary?.summaryRight === false ? 0 : 0x0080;
    wsBool |= setup?.fitToPage ? 0x0100 : 0;
    stream.append(BiffId.WsBool, u16(wsBool));

    for (const [placed, id] of [
      [rowBreaks.placed, BiffId.HorizontalPageBreaks],
      [columnBreaks.placed, BiffId.VerticalPageBreaks]
    ] as const) {
      if (placed.length > 0) {
        const payload = new BinaryWriter().writeUint16(placed.length);
        for (const entry of placed) {
          payload.writeUint16(entry.id).writeUint16(entry.min).writeUint16(entry.max);
        }
        stream.append(id, payload.toUint8Array());
      }
    }

    stream.append(BiffId.Header, header);
    stream.append(BiffId.Footer, footer);
    stream.append(BiffId.HCenter, u16(setup?.horizontalCentered ? 1 : 0));
    stream.append(BiffId.VCenter, u16(setup?.verticalCentered ? 1 : 0));
    const margins = setup?.margins;
    for (const [id, value] of [
      [BiffId.LeftMargin, margins?.left],
      [BiffId.RightMargin, margins?.right],
      [BiffId.TopMargin, margins?.top],
      [BiffId.BottomMargin, margins?.bottom]
    ] as const) {
      if (typeof value === "number") {
        stream.append(id, new BinaryWriter().writeFloat64(value).toUint8Array());
      }
    }
    stream.append(BiffId.Setup, setupPayload());
    // The background (`BACKGROUND`), after the page setup and before the protection, as the grammar has it.
    if (input.background !== undefined && "payload" in input.background) {
      appendBackground(stream, input.background.payload);
    }

    const protection = worksheet.sheetProtection;
    if (protection?.sheet === true) {
      stream.append(BiffId.Protect, u16(1));
      stream.append(BiffId.ScenarioProtect, u16(protection.scenarios === false ? 1 : 0));
      stream.append(BiffId.ObjProtect, u16(protection.objects === false ? 1 : 0));
      stream.append(
        BiffId.Password,
        u16(parseLegacyPasswordHash(protection.legacyPasswordHash) ?? 0)
      );
    }

    // `DefColWidth` is XLSX's `baseColWidth`: the unpadded width a default column derives from.
    const baseWidth = (worksheet.properties as { baseColWidth?: number } | undefined)?.baseColWidth;
    const defColWidthAt = stream.append(
      BiffId.DefColWidth,
      u16(typeof baseWidth === "number" && baseWidth > 0 ? Math.min(255, Math.round(baseWidth)) : 8)
    );
    stream.patchUint32(indexAt + 12, base + defColWidthAt - 4);
    for (const column of columns) {
      let flags = 0;
      flags |= column.hidden === true ? 0x0001 : 0;
      // `fUserSet` on a hidden column too: given a `StandardWidth`, Excel for Mac drops a hidden column whose width is
      // not marked as set (verified against Excel 16), while Excel reports every hidden column as `customWidth`.
      flags |= column.widthWasSet === true || column.hidden === true ? 0x0002 : 0;
      flags |= column.bestFit === true ? 0x0004 : 0;
      flags |= ((column.outlineLevel ?? 0) & 0x07) << 8;
      flags |= column.collapsed === true ? 0x1000 : 0;
      stream.append(
        BiffId.ColInfo,
        new BinaryWriter()
          .writeUint16(column.firstColumn)
          .writeUint16(column.lastColumn)
          .writeUint16(Math.min(0xffff, Math.max(0, Math.round(column.widthCharacters * 256))))
          .writeUint16(ixfe(column.format))
          .writeUint16(flags)
          .writeUint16(0)
          .toUint8Array()
      );
    }

    if (autoFilter !== undefined) {
      if (autoFilter.columns.length > 0) {
        stream.append(BiffId.FilterMode);
      }
      stream.append(
        BiffId.AutoFilterInfo,
        u16(autoFilter.range.lastColumn - autoFilter.range.firstColumn + 1)
      );
      for (const column of autoFilter.columns) {
        stream.append(BiffId.AutoFilter, column);
      }
    }

    let firstColumn = Number.POSITIVE_INFINITY;
    let lastColumn = -1;
    for (const row of rows) {
      for (const cell of row.cells) {
        firstColumn = Math.min(firstColumn, cell.column);
        lastColumn = Math.max(lastColumn, cell.column);
      }
    }
    stream.append(
      BiffId.Dimensions,
      new BinaryWriter()
        .writeUint32(rows.length === 0 ? 0 : firstRow)
        .writeUint32(rows.length === 0 ? 0 : lastRow + 1)
        .writeUint16(lastColumn < 0 ? 0 : firstColumn)
        .writeUint16(lastColumn < 0 ? 0 : lastColumn + 1)
        .writeUint16(0)
        .toUint8Array()
    );

    blocks.forEach((block, blockIndex) => {
      const firstRowRecord = stream.position;
      for (const row of block) {
        let first = Number.POSITIVE_INFINITY;
        let last = -1;
        for (const cell of row.cells) {
          first = Math.min(first, cell.column);
          last = Math.max(last, cell.column);
        }
        const custom = row.heightPoints !== undefined && !row.autoHeight;
        let flags = row.outlineLevel & 0x07;
        flags |= row.collapsed ? 0x0010 : 0;
        flags |= row.hidden ? 0x0020 : 0;
        flags |= custom ? 0x0040 : 0;
        flags |= row.format !== 0 ? 0x0080 : 0;
        flags |= 0x0100;
        stream.append(
          BiffId.Row,
          new BinaryWriter()
            .writeUint16(row.row)
            .writeUint16(last < 0 ? 0 : first)
            .writeUint16(last < 0 ? 0 : last + 1)
            .writeUint16(Math.min(0x7fff, Math.round((row.heightPoints ?? defaultHeight) * 20)))
            .writeUint16(0)
            .writeUint16(0)
            .writeUint16(flags)
            .writeUint16(row.format !== 0 ? ixfe(row.format) & 0x0fff : 0x000f)
            .toUint8Array()
        );
      }
      const cellStarts: number[] = [];
      for (const row of block) {
        cellStarts.push(row.cells.length === 0 ? -1 : stream.position);
        for (const cell of row.cells) {
          const head = new BinaryWriter()
            .writeUint16(cell.row)
            .writeUint16(cell.column)
            .writeUint16(ixfe(cell.format))
            .toUint8Array();
          for (const record of cell.records) {
            if (record.encoded !== undefined) {
              stream.appendBytes(record.encoded);
              continue;
            }
            stream.append(
              record.id,
              record.plain === true ? record.body : concatUint8Arrays([head, record.body])
            );
          }
        }
      }
      const dbCellAt = stream.position;
      stream.patchUint32(indexAt + 16 + blockIndex * 4, base + dbCellAt);
      const dbCell = new BinaryWriter().writeUint32(dbCellAt - firstRowRecord);
      // The first row's cells are measured from the second `Row` record, each later row's from the row before.
      let previous = firstRowRecord + 20;
      for (const start of cellStarts) {
        if (start === -1) {
          dbCell.writeUint16(0);
          continue;
        }
        dbCell.writeUint16(start - previous);
        previous = start;
      }
      stream.append(BiffId.DbCell, dbCell.toUint8Array());
    });

    if (drawingIds !== undefined) {
      // Notes first: their `Note` records name their objects by the ids 1..n this order gives them.
      writeSheetDrawing(
        stream,
        [...notes.shapes(styles), ...(autoFilter?.shapes ?? []), ...pictures],
        drawingIds
      );
    }
    // The header and footer pictures' drawing, between the sheet's objects and their notes, as Excel puts it.
    if (headerDrawing !== undefined) {
      appendHeaderFooterPicture(stream, headerDrawing, "drawing");
    }
    if (drawingIds !== undefined) {
      for (const note of notes.records()) {
        stream.append(BiffId.Note, note);
      }
    }

    stream.append(BiffId.Window2, window2Payload());
    const zoom = view?.zoomScale;
    if (typeof zoom === "number" && zoom !== 100 && zoom >= 10 && zoom <= 400) {
      stream.append(
        BiffId.Scl,
        new BinaryWriter().writeUint16(Math.round(zoom)).writeUint16(100).toUint8Array()
      );
    }
    const activePane = pane === undefined ? PANE.topLeft : PANE[pane.activePane];
    if (pane !== undefined) {
      stream.append(
        BiffId.Pane,
        new BinaryWriter()
          .writeUint16(pane.columns)
          .writeUint16(pane.rows)
          .writeUint16(Math.min(pane.topRow, BIFF8_MAX_ROWS - 1))
          .writeUint16(Math.min(pane.leftColumn, BIFF8_MAX_COLUMNS - 1))
          .writeUint8(activePane)
          .writeUint8(0)
          .toUint8Array()
      );
    }
    const active = tryDecodeRange(view?.activeCell) ?? {
      firstRow: 0,
      firstColumn: 0,
      lastRow: 0,
      lastColumn: 0
    };
    const activeRow = Math.min(active.firstRow, BIFF8_MAX_ROWS - 1);
    const activeColumn = Math.min(active.firstColumn, BIFF8_MAX_COLUMNS - 1);
    stream.append(
      BiffId.Selection,
      new BinaryWriter()
        .writeUint8(activePane)
        .writeUint16(activeRow)
        .writeUint16(activeColumn)
        .writeUint16(0)
        .writeUint16(1)
        .writeUint16(activeRow)
        .writeUint16(activeRow)
        .writeUint8(activeColumn)
        .writeUint8(activeColumn)
        .toUint8Array()
    );

    // `DxGCol` follows the sheet's views and sort records, not its `ColInfo`s ([MS-XLS] 2.1.7.20.5).
    const defaultWidth = worksheet.properties?.defaultColWidth;
    if (typeof defaultWidth === "number" && defaultWidth > 0) {
      stream.append(BiffId.DxGCol, u16(Math.min(0xffff, Math.round(defaultWidth * 256))));
    }

    for (let at = 0; at < mergeRanges.length; at += MERGES_PER_RECORD) {
      const chunk = mergeRanges.slice(at, at + MERGES_PER_RECORD);
      const payload = new BinaryWriter().writeUint16(chunk.length);
      for (const range of chunk) {
        payload
          .writeUint16(range.firstRow)
          .writeUint16(range.lastRow)
          .writeUint16(range.firstColumn)
          .writeUint16(range.lastColumn);
      }
      stream.append(BiffId.MergeCells, payload.toUint8Array());
    }

    for (const record of conditionalFormats.records(styles)) {
      stream.append(BiffId[record.id], record.payload);
    }

    for (const hyperlink of hyperlinks) {
      stream.append(BiffId.HLink, hyperlink.link);
      if (hyperlink.tooltip !== undefined) {
        stream.append(BiffId.HLinkTooltip, hyperlink.tooltip);
      }
    }

    if (validations.length > 0) {
      stream.append(
        BiffId.DVal,
        new BinaryWriter()
          .writeUint16(0)
          .writeUint32(0)
          .writeUint32(0)
          .writeUint32(0xffffffff)
          .writeUint32(validations.length)
          .toUint8Array()
      );
      for (const validation of validations) {
        stream.append(BiffId.DV, validation);
      }
    }

    // After `DVal` and before `SheetExt`, where [MS-XLS]'s sheet grammar puts it.
    const codeName = codeNameRecord(
      (worksheet.properties as { codeName?: string } | undefined)?.codeName
    );
    if (codeName !== undefined) {
      stream.append(BiffId.CodeName, codeName);
    }

    if (tabRgb !== undefined) {
      // The long form (`cb` 0x28): the palette index for Excel 97–2003, then the colour itself as an RGB `CFColor`, so a
      // reader that knows the extension shows the exact colour whatever palette it resolves the index against.
      const rgb = Number.parseInt(tabRgb, 16);
      const icv = styles.palette.index(tabRgb) & 0x7f;
      stream.append(
        BiffId.SheetExt,
        new BinaryWriter()
          .writeUint16(BiffId.SheetExt)
          .writeUint16(0)
          .writeZeros(8)
          .writeUint32(0x28)
          .writeUint32(icv)
          .writeUint32(icv | 0x80) // icvPlain12, fCondFmtCalc
          .writeUint32(2) // CFColor.xclrType: RGB
          .writeUint8((rgb >>> 16) & 0xff)
          .writeUint8((rgb >>> 8) & 0xff)
          .writeUint8(rgb & 0xff)
          .writeUint8(0xff)
          .writeFloat64(0) // numTint
          .toUint8Array()
      );
    }

    if (protection?.sheet === true) {
      stream.append(
        BiffId.FeatHdr,
        new BinaryWriter()
          .writeUint16(BiffId.FeatHdr)
          .writeUint16(0)
          .writeZeros(8)
          .writeUint16(2) // isf: ISFPROTECTION
          .writeUint8(1)
          .writeUint32(0xffffffff)
          .writeUint32(enhancedProtection())
          .toUint8Array()
      );
    }

    // `HeaderFooter` ([MS-XLS] 2.4.137), a `RECORD12` and so after the `FEAT`s: the even and first-page texts and
    // the four flags. Written for every sheet, as Excel writes it — without it Excel reads `alignWithMargins` and
    // `scaleWithDoc` as off, where the model's (and XLSX's) default is on.
    const evenHeader = headerFooterText(headerFooter?.evenHeader, "even-page header");
    const evenFooter = headerFooterText(headerFooter?.evenFooter, "even-page footer");
    const firstHeader = headerFooterText(headerFooter?.firstHeader, "first-page header");
    const firstFooter = headerFooterText(headerFooter?.firstFooter, "first-page footer");
    const texts = [evenHeader, evenFooter, firstHeader, firstFooter];
    const hfFlags =
      (headerFooter?.differentOddEven ? 0x01 : 0) |
      (headerFooter?.differentFirst ? 0x02 : 0) |
      (headerFooter?.scaleWithDoc === false ? 0 : 0x04) |
      (headerFooter?.alignWithMargins === false ? 0 : 0x08);
    const hfHead = new BinaryWriter()
      .writeUint16(HEADER_FOOTER)
      .writeUint16(0)
      .writeZeros(8)
      .writeZeros(16) // guidSView: the sheet's own settings, not a custom view's
      .writeUint16(hfFlags);
    for (const text of texts) {
      hfHead.writeUint16(text.length === 0 ? 0 : text[0]! | (text[1]! << 8));
    }
    stream.append(HEADER_FOOTER, concatUint8Arrays([hfHead.toUint8Array(), ...texts]));

    stream.append(BiffId.Eof);
    return stream.toUint8Array();
  }

  /** A page break as an `.xls` record holds it. */
  interface XlsBreak {
    readonly id: number;
    readonly min: number;
    readonly max: number;
    readonly pt?: number;
  }

  /**
   * The manual breaks of one axis as `HorzBrk` / `VertBrk` hold them, and how many have no form there.
   *
   * `edge` is the last index across the break on an .xls sheet. A span that reaches past it from inside the sheet ends
   * there — the same span on a smaller sheet, and what Excel writes for a full-width break (`max` 16383 becomes 255).
   * Every other index is written as it is, as Excel writes it, a span lying wholly past the edge included. An index that
   * does not fit 16 bits has no form, so the break is left out rather than written somewhere else: Excel wraps it, and
   * its own break above row 70,001 lands above row 4,465.
   */
  function xlsBreaks(
    entries: readonly SheetBreak[],
    edge: number
  ): { readonly placed: XlsBreak[]; readonly unplaced: number } {
    const placed: XlsBreak[] = [];
    let unplaced = 0;
    for (const entry of entries) {
      if (entry.man === 0) {
        continue;
      }
      const min = entry.min ?? 0;
      const max = min <= edge ? Math.min(entry.max, edge) : entry.max;
      if (entry.id > 0xffff || min > 0xffff || max > 0xffff) {
        unplaced++;
        continue;
      }
      placed.push({ id: entry.id, min, max, ...(entry.pt === 1 ? { pt: 1 } : {}) });
    }
    return { placed, unplaced };
  }

  /** A `Header`/`Footer` payload: empty for none, else the text, cut to what the record holds. */
  function headerFooterText(text: string | null | undefined, which: string): Uint8Array {
    if (text === undefined || text === null || text === "") {
      return new Uint8Array(0);
    }
    if (text.length > MAX_HEADER_FOOTER) {
      loseSheet(`${which} longer than ${MAX_HEADER_FOOTER} characters, cut to fit`);
    }
    return xlUnicodeString(text.slice(0, MAX_HEADER_FOOTER));
  }

  function setupPayload(): Uint8Array {
    let flags = 0;
    flags |= setup?.pageOrder === "overThenDown" ? 0x0001 : 0;
    flags |= setup?.orientation === "landscape" ? 0 : 0x0002;
    flags |= setup?.blackAndWhite ? 0x0008 : 0;
    flags |= setup?.draft ? 0x0010 : 0;
    flags |= setup?.cellComments === "atEnd" || setup?.cellComments === "asDisplayed" ? 0x0020 : 0;
    flags |= setup?.orientation === undefined ? 0x0040 : 0;
    flags |= setup?.firstPageNumber !== undefined ? 0x0080 : 0;
    flags |= setup?.cellComments === "atEnd" ? 0x0200 : 0;
    const errors = { displayed: 0, blank: 1, dash: 2, NA: 3 } as Record<string, number>;
    flags |= ((errors[setup?.errors ?? "displayed"] ?? 0) & 0x03) << 10;
    return new BinaryWriter()
      .writeUint16(setup?.paperSize ?? 1)
      .writeUint16(Math.max(10, Math.min(400, setup?.scale ?? 100)))
      .writeUint16(setup?.firstPageNumber ?? 1)
      .writeUint16(setup?.fitToPage ? (setup.fitToWidth ?? 1) : 1)
      .writeUint16(setup?.fitToPage ? (setup.fitToHeight ?? 1) : 1)
      .writeUint16(flags)
      .writeUint16(setup?.horizontalDpi ?? 600)
      .writeUint16(setup?.verticalDpi ?? 600)
      .writeFloat64(setup?.margins?.header ?? 0.3)
      .writeFloat64(setup?.margins?.footer ?? 0.3)
      .writeUint16(setup?.copies ?? 1)
      .toUint8Array();
  }

  function window2Payload(): Uint8Array {
    let flags = 0;
    flags |= view?.showFormulas === true ? 0x0001 : 0; // fDspFmla
    flags |= view?.showGridLines === false ? 0 : 0x0002;
    flags |= view?.showRowColHeaders === false ? 0 : 0x0004;
    flags |= pane?.frozen === true ? 0x0008 | 0x0100 : 0;
    flags |= view?.showZeros === false ? 0 : 0x0010; // fDspZeros
    flags |= 0x0020; // fDefaultHdr
    flags |= view?.rightToLeft === true ? 0x0040 : 0;
    flags |= view?.showOutlineSymbols === false ? 0 : 0x0080; // fDspGuts
    flags |= input.selected ? 0x0200 : 0;
    flags |= input.active ? 0x0400 : 0;
    flags |= view?.style === "pageBreakPreview" ? 0x0800 : 0;
    return new BinaryWriter()
      .writeUint16(flags)
      .writeUint16(0)
      .writeUint16(0)
      .writeUint16(0x40)
      .writeUint16(0)
      .writeUint16(0)
      .writeUint16(0)
      .writeUint16(0)
      .writeUint16(0)
      .toUint8Array();
  }

  /**
   * `EnhancedProtection`: a set bit *allows* the action. The model follows XLSX, where `objects: false` and
   * `scenarios: false` protect those and the rest name what stays allowed.
   */
  function enhancedProtection(): number {
    let flags = 0;
    const permissions = protectionOf(worksheet);
    flags |= permissions.objects !== false ? 0x0001 : 0;
    flags |= permissions.scenarios !== false ? 0x0002 : 0;
    flags |= permissions.formatCells === true ? 0x0004 : 0;
    flags |= permissions.formatColumns === true ? 0x0008 : 0;
    flags |= permissions.formatRows === true ? 0x0010 : 0;
    flags |= permissions.insertColumns === true ? 0x0020 : 0;
    flags |= permissions.insertRows === true ? 0x0040 : 0;
    flags |= permissions.insertHyperlinks === true ? 0x0080 : 0;
    flags |= permissions.deleteColumns === true ? 0x0100 : 0;
    flags |= permissions.deleteRows === true ? 0x0200 : 0;
    flags |= permissions.selectLockedCells !== false ? 0x0400 : 0;
    flags |= permissions.sort === true ? 0x0800 : 0;
    flags |= permissions.autoFilter === true ? 0x1000 : 0;
    flags |= permissions.pivotTables === true ? 0x2000 : 0;
    flags |= permissions.selectUnlockedCells !== false ? 0x4000 : 0;
    return flags;
  }
}

/** The sheet protection, with every flag optional. */
function protectionOf(worksheet: WorksheetModel): NonNullable<WorksheetModel["sheetProtection"]> {
  return worksheet.sheetProtection ?? {};
}

function u16(value: number): Uint8Array {
  return new BinaryWriter().writeUint16(value).toUint8Array();
}

function addressOf(row: number, column: number): string {
  return encodeCell({ r: row, c: column });
}

/** A number as `RK` when the four-byte form holds it exactly, else `Number`. */
function numberRecord(value: number): { id: number; body: Uint8Array } {
  const rk = encodeRk(value);
  return rk === undefined
    ? { id: BiffId.Number, body: new BinaryWriter().writeFloat64(value).toUint8Array() }
    : { id: BiffId.RK, body: new BinaryWriter().writeUint32(rk).toUint8Array() };
}

function sstRecord(index: number): { id: number; body: Uint8Array } {
  return { id: BiffId.LabelSst, body: new BinaryWriter().writeUint32(index).toUint8Array() };
}

/**
 * The cell a validation's relative references are offsets from. Pending: whether Excel measures them from the
 * bounding box of all the ranges (as here) or from the first range's top-left — the one place to change when that
 * is settled, for the writer; the reader must apply the same rule.
 */
function validationAnchor(ranges: readonly BiffRange[]): {
  readonly row: number;
  readonly column: number;
} {
  return boundingTopLeft(ranges);
}

/** The text of a formula that is one string literal (`"a,b"`), or `undefined`. */
function quotedLiteral(text: string): string | undefined {
  const match = /^"((?:[^"]|"")*)"$/.exec(text.trim());
  return match === null ? undefined : match[1]!.replaceAll('""', '"');
}

function isError(value: unknown): value is { readonly error: string } {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as { error?: unknown }).error === "string"
  );
}

function isRichText(
  value: object
): value is { readonly richText: readonly { readonly text?: string; readonly font?: object }[] } {
  const runs = (value as { richText?: unknown }).richText;
  return Array.isArray(runs) && runs.length > 0;
}

/** The construct a formula-encoder error names, as a loss. */
function formulaReason(cause: unknown): string {
  const message = cause instanceof Error ? cause.message : "";
  const reason = (cause as { reason?: unknown } | undefined)?.reason;
  return `formula (${typeof reason === "string" && reason !== "" ? reason : message || "not expressible in BIFF8"})`;
}
