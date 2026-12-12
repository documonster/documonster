/**
 * Data validation: `BrtDVal` inside a `BrtBeginDVals` scope — and, for a rule whose formula names another sheet,
 * `BrtDVal14` inside `BrtBeginDVals14` among the sheet's future records (see {@link encodeValidationRecord}).
 *
 * The record is four parts, three of them variable-length, and the specification (MS-XLSB 2.4.356) is
 * complete about all of them:
 *
 * ```text
 * flags        4 bytes, ten packed fields
 * sqrfx        UncheckedSqRfX  — crfx (signed!) then crfx × 16-byte range
 * DValStrings  four XLNullableWideString: errorTitle, error, promptTitle, prompt
 * formula1     DVParsedFormula — cce, tokens, cb, rgcb
 * formula2     DVParsedFormula
 * ```
 *
 * Two details in there are easy to get backwards, and both are silent:
 *
 * - **`DValStrings` puts the *error* pair first.** `strErrorTitle`, `strError`, `strPromptTitle`,
 *   `strPrompt` — not the prompt-then-error order the XLSX attribute list suggests, and not the order
 *   the model's own field declarations happen to sit in. Getting it wrong swaps a validation's tooltip
 *   with its error message, which no round trip through this library would notice.
 * - **`crfx` is signed.** `-1` means the range array is null and `0` means it is empty, which is why
 *   this reads it as an `i32` and treats a negative count as "no ranges" rather than as 4,294,967,295
 *   of them. `BrtDVal` additionally requires at least one range and fewer than 8,192 — which the writer keeps to by
 *   splitting a rule over several records, and the reader does not insist on: Excel opens a record with more.
 *
 * No corpus workbook contains a `BrtDVal`, so none of this is read off Excel's own bytes. The flag
 * layout, the string order and the two enumerations are the specification's; what is *not* verified is
 * that Excel accepts what this produces, and a round trip cannot tell — the reader and the writer would
 * agree with each other while both disagreed with Excel. The tests therefore assert the byte layout
 * field by field against the specification rather than only reading back what was written.
 */
import type { DataValidationOperator, DataValidationRule } from "@excel/types";
import { encodeRange as encodeReference } from "@excel/utils/address";
import { namesAnotherSheet } from "@excel/utils/sheet-references";
import { splitValidation } from "@excel/utils/validation-anchor";
import {
  boundingTopLeft,
  encodeNullableWideString,
  encodeRange,
  readNullableWideString,
  readSheetRange,
  tryDecodeRange,
  type BiffRange,
  XlsbReader
} from "@excel/xlsb/binary";
import {
  encodeFormula,
  encodeParsedFormula,
  formulaTablesCheckpoint,
  formulaText,
  type EncodedFormula,
  type PtgContext
} from "@excel/xlsb/formula/ptg";
import { encodeFrtHeader, readFrtHeader } from "@excel/xlsb/frt-header";
import type { BinaryReader } from "@utils/binary";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { dateToExcel, excelToDate } from "@utils/utils";

/** `valType`, MS-XLSB 2.4.356. The model's names for the same eight kinds. */
const VALIDATION_TYPE = [
  "any",
  "whole",
  "decimal",
  "list",
  "date",
  "time",
  "textLength",
  "custom"
] as const;

/** `typOperator`. The order is the record's, not alphabetical. */
const OPERATOR: readonly DataValidationOperator[] = [
  "between",
  "notBetween",
  "equal",
  "notEqual",
  "greaterThan",
  "lessThan",
  "greaterThanOrEqual",
  "lessThanOrEqual"
];

/** `errStyle`. */
const ERROR_STYLE = ["stop", "warning", "information"] as const;

/** A validation and the ranges it covers. */
export interface SheetValidation {
  /** Ranges the rule applies to, as `A1`-style references. At least one, or the record is invalid. */
  readonly ranges: readonly string[];
  readonly rule: DataValidationRule;
}

/**
 * The flag word a rule is stored with — BIFF12's `BrtDVal` and BIFF8's `DV` ([MS-XLS] 2.4.81) share its layout bit
 * for bit, so both writers build it here. `undefined` for a type neither can express.
 *
 * Bit 7 differs: XLSB calls it `unused`, BIFF8 `fStrLookup` (an explicit list). It is left clear; the BIFF8 writer
 * sets it itself.
 */
export function validationFlags(
  rule: DataValidationRule
): { readonly flags: number; readonly takesTwo: boolean } | undefined {
  const type = VALIDATION_TYPE.indexOf(rule.type as (typeof VALIDATION_TYPE)[number]);
  if (type < 0) {
    return undefined;
  }
  const formulae = (rule as { formulae?: readonly unknown[] }).formulae ?? [];
  // `typOperator` is undefined for `any`, `list` and `custom` — the specification says so and says it
  // MUST be ignored — so writing an operator there would be writing into a field nothing reads.
  const usesOperator = rule.type !== "any" && rule.type !== "list" && rule.type !== "custom";
  const operator = usesOperator
    ? Math.max(
        0,
        OPERATOR.indexOf((rule as { operator?: DataValidationOperator }).operator ?? "between")
      )
    : 0;

  let flags = type & 0x0f;
  flags |= (Math.max(0, ERROR_STYLE.indexOf(errorStyleName(rule.errorStyle))) & 0x07) << 4;
  flags |= rule.allowBlank ? 1 << 8 : 0;
  // `fSuppressCombo` only means anything for a list. The model expresses the same idea as
  // `showDropDown`, and — this is the trap — it is inverted: XLSX's `showDropDown="1"` *suppresses* the
  // dropdown, which is why the attribute is famously misread. The model follows XLSX, so the bit is a
  // straight copy rather than a negation.
  flags |= suppressCombo(rule) ? 1 << 9 : 0;
  // `mdImeMode` occupies bits 10–17. The model carries no IME mode, so it is "no control".
  flags |= rule.showInputMessage ? 1 << 18 : 0;
  flags |= rule.showErrorMessage ? 1 << 19 : 0;
  flags |= (operator & 0x0f) << 20;
  // Bits 24–31 are `reserved` and MUST be 0.
  return {
    flags: flags >>> 0,
    // `formula2` is only read when the operator takes two bounds; otherwise it is empty.
    takesTwo:
      (usesOperator && (operator === 0 || operator === 1)) ||
      (rule.type === "any" && formulae.length > 1)
  };
}

/** The value type a flag word names (`"time"` included, which the model keeps as the XLSX reader does), or `undefined`. */
export function validationTypeOf(flags: number): (typeof VALIDATION_TYPE)[number] | undefined {
  return VALIDATION_TYPE[flags & 0x0f];
}

/** Whether a rule with these flags reads its second formula: an `any` rule, or a two-bound comparison. */
export function validationTakesTwo(flags: number): boolean {
  const type = validationTypeOf(flags);
  if (type === "any") {
    return true;
  }
  const operator = (flags >>> 20) & 0x0f;
  return type !== "list" && type !== "custom" && (operator === 0 || operator === 1);
}

/** A validation's four texts, as a reader found them; `undefined` for one the record leaves out. */
export interface ValidationTexts {
  readonly errorTitle?: string | undefined;
  readonly error?: string | undefined;
  readonly promptTitle?: string | undefined;
  readonly prompt?: string | undefined;
}

/**
 * A rule back from its flag word, its texts and its decoded formulas — the inverse of {@link validationFlags}, shared
 * by the XLSB and BIFF8 readers. `undefined` for a type the flags do not name.
 *
 * `formulas` are the decoded bound texts in order; a second one is ignored unless the rule takes two (some writers
 * fill the unused slot with `0`, which is no bound at all). A date bound is stored as a serial literal, exactly as a
 * date cell's value is, and a numeric bound as a number literal: both come back as the model holds them, an
 * expression stays text.
 */
export function validationRuleFromFlags(
  flags: number,
  texts: ValidationTexts,
  formulas: readonly string[],
  date1904: boolean
): DataValidationRule | undefined {
  const type = validationTypeOf(flags);
  if (type === undefined) {
    return undefined;
  }
  const bounds = validationTakesTwo(flags) ? formulas.slice(0, 2) : formulas.slice(0, 1);
  const errorStyle = (flags >>> 4) & 0x07;
  const base = {
    ...(texts.errorTitle === undefined ? {} : { errorTitle: texts.errorTitle }),
    ...(texts.error === undefined ? {} : { error: texts.error }),
    ...(texts.promptTitle === undefined ? {} : { promptTitle: texts.promptTitle }),
    ...(texts.prompt === undefined ? {} : { prompt: texts.prompt }),
    ...((flags >>> 8) & 1 ? { allowBlank: true } : {}),
    ...(type === "list" && (flags >>> 9) & 1 ? { showDropDown: true } : {}),
    ...((flags >>> 18) & 1 ? { showInputMessage: true } : {}),
    ...((flags >>> 19) & 1 ? { showErrorMessage: true } : {}),
    // `stop` is what an absent `errorStyle` means, and Excel's XLSX leaves it out — so does this.
    ...(errorStyle === 0 ? {} : { errorStyle: ERROR_STYLE[errorStyle] ?? "stop" })
  };
  if (type === "any") {
    // The specification says `formula1.cce` MUST be 0 for `any`, and Excel writes them anyway: its XLSB of a
    // validation with no type and `<formula1>0</formula1><formula2>0</formula2>` carries both, as `1e 00 00`. The
    // XLSX reader keeps them as text, so this does too.
    return {
      type: "any",
      ...(bounds.length === 0 ? {} : { formulae: [...bounds] }),
      ...base
    } as DataValidationRule;
  }
  const formulae: (string | number | Date)[] =
    type === "date"
      ? bounds.map(text =>
          NUMERIC_LITERAL.test(text) ? excelToDate(Number(text), date1904) : text
        )
      : type === "whole" || type === "textLength" || type === "decimal"
        ? bounds.map(text => (NUMERIC_LITERAL.test(text) ? Number(text) : text))
        : [...bounds];
  // `typOperator` is undefined for a list and a custom rule — the specification says to ignore it —
  // so reading one there would invent a constraint the record does not express.
  const usesOperator = type !== "list" && type !== "custom";
  return {
    // `time` is kept, with its bounds as the record's text (`0.5` is noon), as the XLSX reader keeps it:
    // read as `date` it would be written back as a date rule, which Excel shows and checks differently.
    type,
    formulae,
    ...(usesOperator ? { operator: OPERATOR[(flags >>> 20) & 0x0f] ?? "between" } : {}),
    ...base
  } as DataValidationRule;
}

/**
 * Serialise a `BrtDVal`, or return `undefined` when the rule cannot be expressed.
 *
 * A formula this library cannot tokenise is the one real failure mode, and it returns rather than
 * throws so the caller can report the validation as lost and still write the sheet. Losing one
 * validation is better than losing the workbook.
 */
export function encodeValidation(
  validation: SheetValidation,
  context: PtgContext,
  where: string,
  date1904 = false
): Uint8Array | undefined {
  const rule = validation.rule;
  const flagged = validationFlags(rule);
  if (flagged === undefined) {
    return undefined;
  }
  const ranges = validation.ranges
    .map(reference => tryDecodeRange(reference))
    .filter((range): range is BiffRange => range !== undefined);
  if (ranges.length === 0) {
    // `BrtDVal` requires `crfx >= 1`. A rule covering nothing is not a rule.
    return undefined;
  }
  // An `any` rule may carry formulas too — Excel writes them (see `readValidation`) — so they are kept.
  const formulae = (rule as { formulae?: readonly (string | number | Date)[] }).formulae ?? [];
  const { flags } = flagged;

  const head = new BinaryWriter().writeUint32(flags >>> 0);
  // `crfx` is signed, and the count comes before the ranges.
  head.writeInt32(ranges.length);
  const strings = [rule.errorTitle, rule.error, rule.promptTitle, rule.prompt].map(value =>
    encodeNullableWideString(value === "" ? undefined : value)
  );

  // **Relative to the top-left of the whole sqref, as Excel writes and reads it.** A validation's formula is stated
  // once for every cell it covers, so its relative references are offsets (`PtgRefN`, `PtgAreaN`) from an anchor —
  // and Excel's anchor is the top-left of the *bounding box* of all the ranges, not the first range: its own
  // `A:A` list on `D4 B12:B13` is `2d … ff 7f ff 7f`, a column offset of -1 from B. Writing positions instead made
  // Excel shift them from its anchor, so a `D4` list of `A:A` read back as `D:D`.
  const formulaContext: PtgContext = {
    ...context,
    origin: boundingTopLeft(ranges),
    relativeToOrigin: true,
    role: rule.type === "list" ? "list" : "validation"
  };
  const first = encodeFormulaField(
    formulae[0],
    rule.type,
    formulaContext,
    `${where} formula1`,
    date1904
  );
  // `formula2` is only read when the operator takes two bounds. The specification requires `cce` to be
  // 0 otherwise, so an unused second formula is an empty one rather than a copy of the first.
  const second = flagged.takesTwo
    ? encodeFormulaField(formulae[1], rule.type, formulaContext, `${where} formula2`, date1904)
    : encodeParsedFormula(new Uint8Array(0));
  if (first === undefined || second === undefined) {
    return undefined;
  }

  return concatUint8Arrays([
    head.toUint8Array(),
    ...ranges.map(range => encodeRange(range)),
    ...strings,
    first,
    second
  ]);
}

/** A validation as the record that holds it. */
export interface EncodedValidation {
  readonly name: "BrtDVal" | "BrtDVal14";
  readonly payload: Uint8Array;
}

/**
 * A validation as the records Excel stores it in, or `undefined` when the rule cannot be expressed.
 *
 * `BrtDVal`'s `DVParsedFormula` cannot hold a reference to another sheet, so a rule whose formula has one — a
 * drop-down whose list is on another sheet, a bound read from another sheet — is a `BrtDVal14`, as Excel writes it,
 * and every other rule a `BrtDVal`, also as Excel writes it.
 */
export function encodeValidationRecord(
  validation: SheetValidation,
  context: PtgContext,
  where: string,
  date1904 = false
): readonly EncodedValidation[] | undefined {
  // Written whole or not at all, and a validation that is not leaves no table entry behind for its formulas.
  const rollback = formulaTablesCheckpoint(context);
  const records = encodeValidationRecords(validation, context, where, date1904);
  if (records === undefined) {
    rollback();
  }
  return records;
}

function encodeValidationRecords(
  validation: SheetValidation,
  context: PtgContext,
  where: string,
  date1904: boolean
): readonly EncodedValidation[] | undefined {
  if (ruleNamesAnotherSheet(validation.rule)) {
    // `BrtDVal14` exists partly to lift `BrtDVal`'s range limit, so one record holds any number.
    const payload = encodeValidation14(validation, context, where, date1904);
    return payload === undefined ? undefined : [{ name: "BrtDVal14", payload }];
  }
  // `crfx` MUST be under 8,192, so a rule over more ranges is several records, each stating it from its own corner.
  const parts = splitValidation(validation, MAX_VALIDATION_RANGES);
  if (parts === undefined) {
    return undefined;
  }
  const records: EncodedValidation[] = [];
  for (const part of parts) {
    const payload = encodeValidation(part, context, where, date1904);
    if (payload === undefined) {
      return undefined;
    }
    records.push({ name: "BrtDVal", payload });
  }
  return records;
}

/** The most ranges one `BrtDVal` may hold: `sqrfx.crfx` MUST be less than 8,192 (MS-XLSB 2.4.356). */
export const MAX_VALIDATION_RANGES = 8191;

/** Whether a formula of the rule names a sheet — see `namesAnotherSheet`. */
function ruleNamesAnotherSheet(rule: DataValidationRule): boolean {
  const formulae = (rule as { formulae?: readonly unknown[] }).formulae ?? [];
  return formulae.some(formula => typeof formula === "string" && namesAnotherSheet(formula));
}

/**
 * Serialise a `BrtDVal14` (MS-XLSB 2.4.357), or return `undefined` when the rule cannot be expressed — the inverse of
 * {@link readValidation14}.
 *
 * The flag word and `DValStrings` are `BrtDVal`'s; the ranges and the formulas move into the `FRTHeader`, and the
 * flags say which formulas there are (`fDVMinFmla`, bit 24; `fDVMaxFmla`, bit 25). The formulas are templates over
 * the ranges as `BrtDVal`'s are, anchored at the same corner, and may in addition name another sheet — a relative
 * axis of the 3D token an offset from that corner, as Excel writes it (`sheetReferenceCorners` in `formula/ptg.ts`).
 */
export function encodeValidation14(
  validation: SheetValidation,
  context: PtgContext,
  where: string,
  date1904 = false
): Uint8Array | undefined {
  const rule = validation.rule;
  const flagged = validationFlags(rule);
  if (flagged === undefined) {
    return undefined;
  }
  const ranges = validation.ranges
    .map(reference => tryDecodeRange(reference))
    .filter((range): range is BiffRange => range !== undefined);
  if (ranges.length === 0) {
    // `sqrfx.crfx` MUST be at least 1.
    return undefined;
  }
  const formulae = (rule as { formulae?: readonly (string | number | Date)[] }).formulae ?? [];
  const formulaContext: PtgContext = {
    ...context,
    origin: boundingTopLeft(ranges),
    relativeToOrigin: true,
    sheetReferences: true,
    role: rule.type === "list" ? "list" : "validation"
  };
  const encode = (index: number): EncodedFormula | undefined => {
    const formula = formulae[index];
    return formula === undefined
      ? undefined
      : formulaTokens(formula, rule.type, formulaContext, `${where} formula${index + 1}`, date1904);
  };
  // `any` has no formula — `fDVMinFmla` MUST be 0 for it — and every other type has a first one. The second exists
  // exactly when the operator takes two bounds. A formula the rule needs and lacks, or that cannot be encoded, loses
  // the rule: a bound left out would turn the constraint off.
  const formulas: EncodedFormula[] = [];
  if (rule.type !== "any") {
    const first = encode(0);
    const second = flagged.takesTwo ? encode(1) : undefined;
    if (first === undefined || (flagged.takesTwo && second === undefined)) {
      return undefined;
    }
    formulas.push(first, ...(second === undefined ? [] : [second]));
  }
  const flags =
    (flagged.flags | (formulas.length > 0 ? 1 << 24 : 0) | (formulas.length > 1 ? 1 << 25 : 0)) >>>
    0;

  return concatUint8Arrays([
    // `fFormula` MUST be 0 when there is no formula.
    encodeFrtHeader({ sqrefs: [ranges], ...(formulas.length > 0 ? { formulas } : {}) }),
    new BinaryWriter().writeUint32(flags).toUint8Array(),
    ...[rule.errorTitle, rule.error, rule.promptTitle, rule.prompt].map(value =>
      encodeNullableWideString(value === "" ? undefined : value)
    )
  ]);
}

/**
 * Read a `BrtDVal`, or `undefined` when the payload does not decode.
 *
 * The formulae are decoded back to text through the same `decodePtg`/`printAst` pair the cell reader
 * uses. An earlier version of this returned `formulae: []` and reported the bounds as unreadable, on the
 * grounds that reversing a token stream was out of reach — it was not: the decoder already existed for
 * cell formulas, and the reason to reach for it here is that a validation with no bounds is *worse* than
 * a missing one. `{ type: "whole", operator: "between", formulae: [] }` is a rule Excel accepts every
 * entry against, so a reader that produces it has quietly turned a constraint off.
 */
export function readValidation(
  payload: Uint8Array,
  part: string,
  context: PtgContext = {},
  /**
   * The workbook's date system, for turning a `type: "date"` bound back into a `Date`.
   *
   * **Without it this reader answered a different type from the XLSX one for the same rule.** XLSX reconciles a
   * date bound to a `Date`; this returned the serial's text, so `Cell.getValidation` gave `"42383"` from an
   * XLSB and a `Date` from an XLSX — the container leaking into the model, which is the one thing two readers
   * of the same document must not do.
   */
  date1904 = false
): SheetValidation | undefined {
  try {
    const reader = new XlsbReader(payload, 0, part);
    const flags = reader.readUint32();
    const type = VALIDATION_TYPE[flags & 0x0f];
    if (type === undefined) {
      return undefined;
    }
    const count = reader.readInt32();
    if (count < 1) {
      // `-1` is the specification's "null array" and `0` its "empty"; `BrtDVal` permits neither.
      return undefined;
    }
    // More than the 8,191 ranges the specification allows is read rather than dropped: Excel opens such a record and
    // applies the rule to all of them, and this library wrote them until its writer learnt to split. A count the payload
    // cannot hold fails the read below, so it costs nothing to accept.
    const ranges: string[] = [];
    for (let index = 0; index < count; index++) {
      ranges.push(rangeReference(readSheetRange(reader, "BrtDVal")));
    }
    const errorTitle = readNullableWideString(reader, part);
    const error = readNullableWideString(reader, part);
    const promptTitle = readNullableWideString(reader, part);
    const prompt = readNullableWideString(reader, part);

    // `DVParsedFormula` may carry the relative tokens — `PtgRefN`, `PtgAreaN` — whose offsets are from the rule's
    // anchor: the top-left of the bounding box of *all* its ranges, which is where Excel measures them from (see
    // `encodeValidation`). Reading them against the first range's corner shifted every relative reference of a
    // rule whose first range is not its top-left one.
    const parsed = ranges
      .map(reference => tryDecodeRange(reference))
      .filter((range): range is BiffRange => range !== undefined);
    const formulaContext: PtgContext = {
      ...context,
      ...(parsed.length === 0 ? {} : { origin: boundingTopLeft(parsed) }),
      role: type === "list" ? "list" : "validation"
    };
    const first = readFormulaField(reader, part, formulaContext);
    const second = readFormulaField(reader, part, formulaContext);
    const formulas = [first, ...(validationTakesTwo(flags) ? [second] : [])].filter(
      (value): value is string => value !== undefined
    );
    const rule = validationRuleFromFlags(
      flags,
      { errorTitle, error, promptTitle, prompt },
      formulas,
      date1904
    );
    return rule === undefined ? undefined : { ranges, rule };
  } catch {
    return undefined;
  }
}

/**
 * Read a `BrtDVal14` (MS-XLSB 2.4.357), or `undefined` when the payload does not decode.
 *
 * Where Excel keeps a validation whose formula refers to another sheet, between `BrtBeginDVals14` and
 * `BrtEndDVals14`: `DVParsedFormula` cannot hold a reference to another sheet, so such a rule has no `BrtDVal`. It is
 * the same rule — the same flag word and `DValStrings` — but a *future record*, so its ranges and formulas sit in the
 * `FRTHeader` in front of the flags:
 *
 * ```text
 * FRTHeader    flags (fRef, fSqref, fFormula, fRelID), then the blocks they claim:
 *                FRTSqrefs    csqref = 1, then one FRTSqref: flags, UncheckedSqRfX
 *                FRTFormulas  cformula = fDVMinFmla + fDVMaxFmla, then each FRTFormula: flags, cce, cb, rgce, rgcb
 * flags        BrtDVal's, plus fDVMinFmla (bit 24) and fDVMaxFmla (bit 25)
 * DValStrings  errorTitle, error, promptTitle, prompt
 * ```
 *
 * Only `BrtDVal` was read, so every such rule in an XLSB was dropped without a word; and only `BrtDVal` was
 * written, so a workbook holding one could not be saved as XLSB at all.
 */
export function readValidation14(
  payload: Uint8Array,
  part: string,
  context: PtgContext = {},
  date1904 = false
): SheetValidation | undefined {
  try {
    const reader = new XlsbReader(payload, 0, part);
    // The rule's ranges are its one `FRTSqref`; its formulas the `FRTFormulas`, decoded below, once the type and the
    // ranges say which role and which anchor they decode against.
    const header = readFrtHeader(reader, "BrtDVal14");
    const parsed = header.sqrefs[0] ?? [];
    const ranges = parsed.map(range => rangeReference(range));
    const flags = reader.readUint32();
    const type = validationTypeOf(flags);
    if (type === undefined || ranges.length === 0) {
      return undefined;
    }
    const errorTitle = readNullableWideString(reader, part);
    const error = readNullableWideString(reader, part);
    const promptTitle = readNullableWideString(reader, part);
    const prompt = readNullableWideString(reader, part);

    // Anchored as `BrtDVal`'s are: at the top-left of the bounding box of all the rule's ranges.
    const formulaContext: PtgContext = {
      ...context,
      origin: boundingTopLeft(parsed),
      role: type === "list" ? "list" : "validation"
    };
    const texts: string[] = [];
    for (const { rgce, extra } of header.formulas) {
      if (rgce.length === 0) {
        continue;
      }
      const decoded = formulaText(rgce, formulaContext, `${part} data validation formula`, extra);
      // `FRTDVParsedFormula14` may not contain `PtgExp`; such a bound is unreadable, as in `readFormulaField`.
      if (typeof decoded === "string") {
        texts.push(decoded);
      }
    }
    const rule = validationRuleFromFlags(
      flags,
      { errorTitle, error, promptTitle, prompt },
      texts,
      date1904
    );
    return rule === undefined ? undefined : { ranges, rule };
  } catch {
    return undefined;
  }
}

/**
 * One `DVParsedFormula` back to text, or `undefined` when it is empty or does not decode.
 *
 * An empty `cce` is the specification's way of saying a formula is absent — the second bound of a
 * one-sided comparison, or either bound of an `any` rule — so it is a normal outcome and not a failure.
 */
function readFormulaField(
  reader: BinaryReader,
  part: string,
  context: PtgContext
): string | undefined {
  const length = reader.readUint32();
  const tokens = reader.readBytes(length);
  // `rgcb`, the ancillary block — an array constant's values. Read so that the second formula starts at the
  // right offset, and passed to the decoder, which needs it for a `{…}` list.
  const extra = reader.readBytes(reader.readUint32());
  if (length === 0) {
    return undefined;
  }
  const decoded = formulaText(tokens, context, `${part} data validation formula`, extra);
  // `DVParsedFormula` may not contain `PtgExp`, so a shared-formula reference is a malformed record. Reported as an
  // unreadable bound instead of being turned into a reference.
  return typeof decoded === "string" ? decoded : undefined;
}

/** A plain decimal number, the only bound text the model turns into a number. */
const NUMERIC_LITERAL = /^-?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/i;

/**
 * One `DVParsedFormula`.
 *
 * A model formula is `string | number | Date`, and the three take different routes: a number and a date
 * are literals, a string starting `=` is an expression, and a bare string is a literal too — except for
 * a list, where `"a,b"` is the list itself and has to reach the record as a string token rather than as
 * a reference to a range called `a,b`.
 */
function encodeFormulaField(
  formula: string | number | Date | undefined,
  type: DataValidationRule["type"],
  context: PtgContext,
  where: string,
  date1904: boolean
): Uint8Array | undefined {
  if (formula === undefined) {
    return encodeParsedFormula(new Uint8Array(0));
  }
  const encoded = formulaTokens(formula, type, context, where, date1904);
  return encoded === undefined ? undefined : encodeParsedFormula(encoded.rgce, encoded.extra);
}

/** One model formula as tokens, or `undefined` when it is empty or cannot be encoded — see {@link encodeFormulaField}. */
function formulaTokens(
  formula: string | number | Date,
  type: DataValidationRule["type"],
  context: PtgContext,
  where: string,
  date1904: boolean
): EncodedFormula | undefined {
  const text = validationFormulaText(formula, type, date1904);
  if (text === undefined) {
    return undefined;
  }
  try {
    return encodeFormula(text, context, where);
  } catch {
    // A formula this library cannot tokenise. Reported by the caller as a lost validation.
    return undefined;
  }
}

/** The expression text for a model formula value. */
function validationFormulaText(
  formula: string | number | Date,
  type: DataValidationRule["type"],
  date1904: boolean
): string | undefined {
  if (typeof formula === "number") {
    return String(formula);
  }
  if (formula instanceof Date) {
    // A date bound is a serial number in the record, the same as a date cell's value.
    return String(dateToExcel(formula, date1904));
  }
  const trimmed = formula.startsWith("=") ? formula.slice(1) : formula;
  if (trimmed === "") {
    return undefined;
  }
  // An explicitly quoted list — `'"a,b"'` — is already a string literal and tokenises as one.
  return trimmed;
}

function errorStyleName(value: string | undefined): (typeof ERROR_STYLE)[number] {
  return value === "warning" || value === "information" ? value : "stop";
}

/** `fSuppressCombo`, which only a list uses. */
function suppressCombo(rule: DataValidationRule): boolean {
  return rule.type === "list" && (rule as { showDropDown?: boolean }).showDropDown === true;
}

/**
 * A `BiffRange` back to an `A1:B2` reference.
 *
 * Through `@excel/utils/address` rather than a local column-letter loop: that module already collapses a
 * single-cell range to one address and already handles the base-26 carry that makes `AA` follow `Z`, and
 * a second implementation of it here would be a second place for the carry to be wrong.
 */
function rangeReference(range: BiffRange): string {
  return encodeReference(
    { r: range.firstRow, c: range.firstColumn },
    { r: range.lastRow, c: range.lastColumn }
  );
}

/**
 * `BrtBeginDVals` — a `DVals`, MS-XLSB 2.5.36. Eighteen bytes.
 *
 * ```text
 * fWnClosed … reserved  u16   input prompts disabled for the sheet
 * xLeft                 u32   where the prompt window sits, in pixels
 * yTop                  u32
 * unused3               u32
 * idvMac                u32   how many `BrtDVal` records follow
 * ```
 *
 * The position is zeroed rather than invented: it is where the *application* last put the prompt window, which
 * a file being written has no opinion about, and Excel writes zeros for it too.
 */
export function dataValidationHeader(count: number): Uint8Array {
  return new BinaryWriter()
    .writeUint16(0) // fWnClosed and its reserved bits: prompts are enabled
    .writeUint32(0) // xLeft
    .writeUint32(0) // yTop
    .writeUint32(0) // unused3
    .writeUint32(Math.max(0, Math.trunc(count)))
    .toUint8Array();
}
