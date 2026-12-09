import { Enums } from "@excel/core/enums";
import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { rangeCreate, rangeExpandToAddress, rangeRange } from "@excel/core/range";
import { ExcelInvalidValueTypeError, ExcelError } from "@excel/errors";
import type { RichText, Style } from "@excel/types";
import { claimArrayRange, type ArrayRange } from "@excel/utils/array-ranges";
import { cellContentError } from "@excel/utils/file-content-errors";
import { fromFileFormula, hasUnnamedThisRow, toFileFormula } from "@excel/utils/future-functions";
import { numberFormatOfStyle } from "@excel/utils/inherited-format";
import { showsDate } from "@excel/utils/num-fmt-id";
import { slideFormula } from "@excel/utils/shared-formula";
import { isStoredOrdinaryFormula, markStoredOrdinaryFormula } from "@excel/utils/stored-formulas";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { RichTextXform } from "@excel/xlsx/xform/strings/rich-text-xform";
import { SharedStringXform } from "@excel/xlsx/xform/strings/shared-string-xform";
import {
  parseXsdBoolean,
  parseXsdFloat,
  parseXsdInt,
  parseXsdUnsignedInt
} from "@excel/xlsx/xform/xsd-values";
import {
  dateToExcel,
  excelToDateIfInRange,
  decodeOoxmlEscape,
  encodeOoxmlEscape,
  parseOoxmlDate
} from "@utils/utils";
import type { XmlAttributes } from "@xml/types";

function getValueType(v) {
  if (v === null || v === undefined) {
    return Enums.ValueType.Null;
  }
  if (v instanceof String || typeof v === "string") {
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
  if (v.text && v.hyperlink) {
    return Enums.ValueType.Hyperlink;
  }
  if (v.formula) {
    return Enums.ValueType.Formula;
  }
  if (v.error) {
    return Enums.ValueType.Error;
  }
  throw new ExcelInvalidValueTypeError(typeof v, "Could not understand type of value");
}

/**
 * A number cell's `<v>`, or a formula's cached number: an `xsd:double`, refused when it is not one or is not finite.
 *
 * Not `parseFloat`, which reads the longest number at the front of the text and ignores the rest — `49,99` read as
 * `49`, `0x10` as `0` — and so turned a malformed value into a different, plausible one. A value that underflows
 * (`1e-400`) is a valid `xsd:double` and reads as the nearest double, `0`.
 */
function parseNumberValue(address: string, text: string): number {
  const value = parseXsdFloat(text);
  if (value === undefined) {
    throw cellContentError(address, `<v>${text}</v> is not a number`);
  }
  return value;
}

/** A `t="s"` cell's `<v>`: an index into the shared strings — see {@link parseNumberValue}. */
function parseSharedStringIndex(address: string, text: string): number {
  const index = parseXsdInt(text);
  if (index === undefined || index < 0) {
    throw cellContentError(address, `<v>${text}</v> is not a shared string index`);
  }
  return index;
}

/**
 * A `t="b"` cell's `<v>`, or a formula's cached boolean: `1` or `0` — or `true` / `false`, the other spelling of an
 * `xsd:boolean`. It was read as "not zero", so `false` read as `true`, and so did any text at all.
 */
/** A shared formula's index as the number it is, so every spelling of one index names one fill; text it is not kept. */
function sharedIndexOf(si: string | undefined): string | undefined {
  const index = parseXsdUnsignedInt(si);
  return index === undefined ? si : String(index);
}

function parseBooleanValue(address: string, text: string): boolean {
  const value = parseXsdBoolean(text);
  if (value === undefined) {
    throw cellContentError(address, `<v>${text}</v> is not a boolean`);
  }
  return value;
}

/** A `t="d"` cell's `<v>`, or a formula's cached date: a date its reader can read, refused rather than an invalid `Date`. */
function parseDateValue(address: string, text: string): Date {
  const value = parseOoxmlDate(text);
  if (Number.isNaN(value.getTime())) {
    throw cellContentError(address, `<v>${text}</v> is not a date`);
  }
  return value;
}

/** Whether a cell's format shows its number as a date — see `showsDate`. */
function formatShowsDate(style: Partial<Style>): boolean {
  const { code, builtInId } = numberFormatOfStyle(style);
  return showsDate(code, builtInId);
}

function getEffectiveCellType(cell) {
  switch (cell.type) {
    case Enums.ValueType.Formula:
      return getValueType(cell.result);
    default:
      return cell.type;
  }
}

/**
 * Extract the display form of a hyperlink cell value that came either from
 * a shared-string rich-text payload (`{ richText: [...] }`) or from a
 * plain scalar.
 *
 * Input comes from the XML parser (`raw: unknown`), so every nested value is
 * treated defensively — the public `RichText` shape is only produced after
 * runtime validation, never asserted.
 *
 * Returns:
 *  - `text`:     always a string (flattened rich-text or `String(raw)`)
 *  - `richText`: preserved if the source was a rich-text payload, else undefined
 *
 * This keeps the CellHyperlinkValue.text: string public contract intact while
 * also letting the Hyperlink value class retain the formatted runs.
 */
function extractHyperlinkDisplay(raw: unknown): { text: string; richText?: RichText[] } {
  if (raw === null || raw === undefined) {
    return { text: "" };
  }
  if (typeof raw === "string") {
    return { text: raw };
  }
  if (typeof raw === "number" || typeof raw === "boolean") {
    return { text: String(raw) };
  }
  if (typeof raw === "object") {
    const obj = raw as { richText?: unknown; error?: unknown };
    if (Array.isArray(obj.richText)) {
      // Empty runs array carries no content — emit empty display text rather
      // than falling through to `String(raw)` which would produce
      // "[object Object]".
      if (obj.richText.length === 0) {
        return { text: "" };
      }
      const runs: RichText[] = obj.richText.map(rawRun => {
        const run = rawRun as { text?: unknown; font?: unknown } | null | undefined;
        const normalized: RichText = {
          text: typeof run?.text === "string" ? run.text : ""
        };
        if (run?.font !== null && typeof run?.font === "object") {
          normalized.font = run.font as RichText["font"];
        }
        return normalized;
      });
      return { text: runs.map(r => r.text).join(""), richText: runs };
    }
    if (typeof obj.error === "string") {
      return { text: obj.error };
    }
  }
  return { text: String(raw) };
}

/**
 * Record the workbook's date system on a cell model, or clear it.
 *
 * **The `else` is the fix.** `cellGetModel` hands back the live value model, so what `prepare` writes here
 * outlives the write. Setting the flag only when true meant a workbook written once under the 1904 system kept
 * `date1904: true` on every date cell forever; writing it again after switching back to 1900 re-encoded every
 * date against the wrong epoch — 1,462 days out, silently, into a file that reopens cleanly because the
 * workbook part *had* switched.
 *
 * Deleted rather than set to `false` because the field is optional and absent means 1900. Writing the default
 * onto every date cell in every workbook would be noise in the model the caller can see.
 */
function setDate1904(model: { date1904?: boolean }, date1904: boolean): void {
  if (date1904) {
    model.date1904 = true;
  } else {
    delete model.date1904;
  }
}

/**
 * The table an unnamed this-row reference in a cell's formula resolves to, by cell model, from `prepare`: a name, or
 * `null` when the cell is in no table. Absent for every other cell.
 */
const thisRowTables = new WeakMap<object, string | null>();

/**
 * The earlier array range an array formula's master sits inside, by cell model, from `prepare`. Such a cell is written
 * with its cached result alone: Excel refuses a cell that is both a member of one array and the master of another.
 */
const overlappedArrays = new WeakMap<object, ArrayRange>();

/**
 * Cells whose formula Excel would refuse to open, from `prepare` — see `unwritableFormulaReason`. Written with their
 * cached result alone, and the write reports them (`dropUnwritableFormulas`).
 */
const unwritableFormulas = new WeakSet<object>();

/**
 * Shared-formula dependents whose master is written with its cached result alone (see `thisRowTables`), by cell model.
 * Such a dependent is written with its cached result too: an `si` naming a group with no master is a file Excel repairs.
 */
const detachedFollowers = new WeakSet<object>();

/**
 * Ordinary formulas written as dynamic arrays over their own cell, by cell model, from `prepare` — see
 * `needsArrayEvaluation`. Kept beside the model for the reason `thisRowTables` is: `model` is the cell's live record.
 */
const arrayEvaluated = new WeakSet<object>();

/**
 * Shared-formula dependents of an `arrayEvaluated` master, by cell model, with their own formula: a dynamic array
 * cannot be shared, so each is written as one over its own cell.
 */
const arrayEvaluatedFollowers = new WeakMap<object, string>();

/** Whether the last `prepare` decided `model` is written as a dynamic-array formula, `cm` and all. */
export function writesDynamicArray(model: { readonly isDynamicArray?: boolean }): boolean {
  return (
    !unwritableFormulas.has(model) &&
    (model.isDynamicArray === true ||
      arrayEvaluated.has(model) ||
      arrayEvaluatedFollowers.has(model))
  );
}

/** The earlier array range `model`'s array formula was lost to in the last `prepare`, if any. */
export function overlappedArrayRange(model: object): ArrayRange | undefined {
  return overlappedArrays.get(model);
}

/**
 * What a `<c>`'s model holds — and `vm`, which names value metadata this writer does not write, so it is not kept to
 * name a record that is not there. The rest — `ph` — is kept as read.
 */
const CELL_MODELLED = new Set(["r", "s", "t", "cm", "vm"]);

/** What an `<f>`'s model holds; the rest — a data table's `r1`, `r2`, `dt2D`, …, and `ca`, `aca`, `bx` — is kept. */
const FORMULA_MODELLED = new Set(["t", "ref", "si"]);

class CellXform extends BaseXform {
  declare private richTextXform: RichTextXform;
  /** Reads a cell's `<is>`, while {@link parser} is it. */
  declare private inlineStringXform: SharedStringXform;
  declare public parser: BaseXform | undefined;
  declare private t: string | undefined;
  declare private currentNode: string | undefined;
  /** Whether the cell has a `<v>` — an empty one (`<v/>`) is a value: the empty string of a `t="str"` cell. */
  declare private hasValueElement: boolean;
  /** Whether the cell has an `<f>`. */
  declare private hasFormulaElement: boolean;
  /** What the cell's `<is>` holds, once it is read. */
  declare private inlineString: string | { richText: RichText[] } | undefined;
  /** Depth inside a child the cell does not model (`<extLst>`, a foreign element), whose subtree is skipped. */
  declare private skipping: number;

  constructor() {
    super();

    this.richTextXform = new RichTextXform();
    this.inlineStringXform = new SharedStringXform(undefined, {
      tag: "is",
      fail: detail => cellContentError(this.model.address, `its <is> ${detail}`)
    });
    this.skipping = 0;
  }

  get tag() {
    return "c";
  }

  prepare(model, options) {
    // An unnamed this-row reference (`[@x]`) is written with the name of the table the cell sits in; one in a cell
    // outside every table has no file form, and the cell is written with its cached value alone (the write reports
    // it — see `unnamedThisRowCells`). Kept beside the model rather than on it: `model` is the cell's live record.
    // A caller with no table lookup (the streaming writer, whose tables are not known while rows are written) leaves
    // the reference as given.
    if (
      options.tableNameAt !== undefined &&
      typeof model.formula === "string" &&
      hasUnnamedThisRow(model.formula)
    ) {
      thisRowTables.set(model, options.tableNameAt(model.address) ?? null);
    } else {
      thisRowTables.delete(model);
    }
    if (
      typeof model.formula === "string" &&
      options.unwritableFormula?.(model.formula) !== undefined
    ) {
      unwritableFormulas.add(model);
    } else {
      unwritableFormulas.delete(model);
    }
    // The array ranges claimed so far in this sheet, in row-major order — see `claimArrayRange`. A caller that passes
    // none (a single cell rendered on its own) has nothing for a range to overlap.
    const outer =
      options.arrayRanges !== undefined &&
      model.shareType === "array" &&
      typeof model.ref === "string" &&
      typeof model.formula === "string"
        ? claimArrayRange(options.arrayRanges, model.address, model.ref)
        : undefined;
    if (outer === undefined) {
      overlappedArrays.delete(model);
    } else {
      overlappedArrays.set(model, outer);
    }
    // An ordinary formula Excel would evaluate with implicit intersection where this library evaluates over arrays is
    // written as Excel 365 writes it when typed: a dynamic array over its own cell. Not inside another array's range,
    // whose member it would then also be the master of. The writer hands the test in (`needsArrayEvaluation`), and only
    // when the workbook has formulas, so writing one without any does not load a formula parser.
    if (
      model.type === Enums.ValueType.Formula &&
      model.shareType === undefined &&
      model.sharedFormula === undefined &&
      !model.isDynamicArray &&
      !isStoredOrdinaryFormula(model) &&
      thisRowTables.get(model) !== null &&
      !unwritableFormulas.has(model) &&
      typeof model.formula === "string" &&
      options.needsArrayEvaluation?.(model.formula) === true &&
      (options.arrayRanges === undefined ||
        claimArrayRange(options.arrayRanges, model.address, model.address) === undefined)
    ) {
      arrayEvaluated.add(model);
    } else {
      arrayEvaluated.delete(model);
    }
    const styleId = options.styles.addStyleModel(model.style || {}, getEffectiveCellType(model));
    if (styleId) {
      model.styleId = styleId;
    }

    if (model.comment) {
      options.comments.push({ ...model.comment, ref: model.address });
    }

    switch (model.type) {
      case Enums.ValueType.String:
      case Enums.ValueType.RichText:
        if (options.sharedStrings) {
          model.ssId = options.sharedStrings.add(model.value);
        }
        break;

      case Enums.ValueType.Date:
        setDate1904(model, options.date1904 === true);
        break;

      case Enums.ValueType.Hyperlink:
        if (options.sharedStrings) {
          // Prefer rich-text payload when present so formatted display
          // survives a write. Fall back to plain text otherwise.
          if (Array.isArray(model.richText) && model.richText.length > 0) {
            model.ssId = options.sharedStrings.add({ richText: model.richText });
          } else if (model.text !== undefined && model.text !== null) {
            model.ssId = options.sharedStrings.add(model.text);
          }
        }
        options.hyperlinks.push({
          address: model.address,
          target: model.hyperlink,
          tooltip: model.tooltip
        });
        break;

      case Enums.ValueType.Merge:
        options.merges.add(model);
        break;

      case Enums.ValueType.Formula:
        // A cached formula result may be a date, so it needs the epoch for the same reason.
        setDate1904(model, options.date1904 === true);

        // Convert isDynamicArray flag to cm attribute for XML rendering.
        // All dynamic array cells share cm=1 pointing to a single XLDAPR metadata record.
        if ((model.isDynamicArray && outer === undefined) || arrayEvaluated.has(model)) {
          model.cm = 1;
        } else {
          delete model.cm;
        }

        // A formula cell may also carry an attached hyperlink (e.g. when the
        // model came from another writer or was constructed without going
        // through the load-side reconcile that promotes type=Formula to
        // type=Hyperlink). Re-emit the <hyperlink> element so it survives.
        if (model.hyperlink) {
          options.hyperlinks.push({
            address: model.address,
            target: model.hyperlink,
            tooltip: model.tooltip
          });
        }

        if (model.shareType === "shared") {
          model.si = options.siFormulae++;
        }

        detachedFollowers.delete(model);
        arrayEvaluatedFollowers.delete(model);
        if (model.formula) {
          options.formulae[model.address] = model;
        } else if (model.sharedFormula) {
          const master = options.formulae[model.sharedFormula];
          if (!master) {
            throw new ExcelError(
              `Shared Formula master must exist above and or left of clone for cell ${model.address}`
            );
          }
          if (thisRowTables.get(master) === null || unwritableFormulas.has(master)) {
            detachedFollowers.add(model);
          } else if (arrayEvaluated.has(master)) {
            arrayEvaluatedFollowers.set(
              model,
              slideFormula(master.formula, master.address, model.address)
            );
            model.cm = 1;
          } else if (master.si === undefined) {
            master.shareType = "shared";
            master.si = options.siFormulae++;
            master.range = rangeCreate(master.address, model.address);
          } else if (master.range) {
            rangeExpandToAddress(master.range, model.address);
          }
          if (!detachedFollowers.has(model) && !arrayEvaluatedFollowers.has(model)) {
            model.si = master.si;
          }
        }
        break;

      default:
        break;
    }
  }

  renderFormula(xmlStream, model) {
    const table = thisRowTables.get(model);
    if (
      table === null ||
      overlappedArrays.has(model) ||
      detachedFollowers.has(model) ||
      unwritableFormulas.has(model)
    ) {
      this.renderCachedResult(xmlStream, model);
      return;
    }
    const own = model.formula ?? arrayEvaluatedFollowers.get(model);
    // `<f>` is `ST_Formula`, an `ST_Xstring`: a character XML cannot hold is written as its `_xHHHH_` escape.
    const formula =
      own === undefined ? undefined : encodeOoxmlEscape(toFileFormula(own, { table }));
    // A dynamic array set with no range of its own (`{ formula, isDynamicArray: true }`) is one over its own cell, as
    // the XLSB writer writes it: `cm` alone on an ordinary `<f>` is metadata naming an array formula that is not one.
    const asArray =
      arrayEvaluated.has(model) ||
      arrayEvaluatedFollowers.has(model) ||
      (model.isDynamicArray === true &&
        model.shareType === undefined &&
        model.sharedFormula === undefined);
    let attrs: XmlAttributes | null = null;
    const keptOnFormula = keptAttributesOf(model, "f");
    switch (asArray ? "array" : model.shareType) {
      case "shared":
        attrs = {
          t: "shared",
          ref: model.ref || rangeRange(model.range),
          si: model.si
        };
        break;

      case "array":
        attrs = {
          t: "array",
          ref: asArray ? model.address : model.ref
        };
        break;

      // A what-if data table: the cells it fills, and the input cells (`r1`, `r2`) and flags kept with it.
      case "dataTable":
        attrs = { t: "dataTable", ref: model.ref };
        break;

      default:
        if (model.si !== undefined) {
          attrs = {
            t: "shared",
            si: model.si
          };
        }
        break;
    }

    if (keptOnFormula !== undefined) {
      attrs = { ...attrs, ...keptOnFormula };
    }
    switch (getValueType(model.result)) {
      case Enums.ValueType.Null: // ?
        xmlStream.leafNode("f", attrs, formula);
        break;

      case Enums.ValueType.String:
        // oddly, formula results don't ever use shared strings
        xmlStream.addAttribute("t", "str");
        xmlStream.leafNode("f", attrs, formula);
        xmlStream.leafNode("v", null, encodeOoxmlEscape(model.result));
        break;

      case Enums.ValueType.Number:
        xmlStream.leafNode("f", attrs, formula);
        xmlStream.leafNode("v", null, model.result);
        break;

      case Enums.ValueType.Boolean:
        xmlStream.addAttribute("t", "b");
        xmlStream.leafNode("f", attrs, formula);
        xmlStream.leafNode("v", null, model.result ? 1 : 0);
        break;

      case Enums.ValueType.Error:
        xmlStream.addAttribute("t", "e");
        xmlStream.leafNode("f", attrs, formula);
        xmlStream.leafNode("v", null, model.result.error);
        break;

      case Enums.ValueType.Date:
        xmlStream.leafNode("f", attrs, formula);
        xmlStream.leafNode("v", null, dateToExcel(model.result, model.date1904));
        break;

      // case Enums.ValueType.Hyperlink: // ??
      // case Enums.ValueType.Formula:
      default:
        throw new ExcelInvalidValueTypeError(
          String(getValueType(model.result)),
          "Could not understand type of value"
        );
    }
  }

  /** A formula cell's cached result with no `<f>`, for a formula that has no file form. */
  renderCachedResult(xmlStream, model) {
    const result = model.result;
    switch (getValueType(result)) {
      case Enums.ValueType.String:
        xmlStream.addAttribute("t", "str");
        xmlStream.leafNode("v", null, encodeOoxmlEscape(result));
        break;
      case Enums.ValueType.Number:
        xmlStream.leafNode("v", null, result);
        break;
      case Enums.ValueType.Boolean:
        xmlStream.addAttribute("t", "b");
        xmlStream.leafNode("v", null, result ? 1 : 0);
        break;
      case Enums.ValueType.Error:
        xmlStream.addAttribute("t", "e");
        xmlStream.leafNode("v", null, result.error);
        break;
      case Enums.ValueType.Date:
        xmlStream.leafNode("v", null, dateToExcel(result, model.date1904));
        break;
      default:
        break;
    }
  }

  render(xmlStream, model) {
    // A blank cell with no style is not written. `styleId` 0 is a style — the default one, set by the row xform for a
    // blank cell under a styled row or column — and is written as `s="0"`: a `<c>` with neither a value nor a style
    // is how a merged cell's covered part reads.
    if (model.type === Enums.ValueType.Null && model.styleId === undefined) {
      return;
    }

    xmlStream.openNode("c");
    xmlStream.addAttribute("r", model.address);

    if (model.styleId !== undefined) {
      xmlStream.addAttribute("s", model.styleId);
    }

    // Dynamic array formulas require the cm attribute linking to xl/metadata.xml
    if (model.cm) {
      xmlStream.addAttribute("cm", model.cm);
    }
    const keptOnCell = keptAttributesOf(model, "c");
    if (keptOnCell !== undefined) {
      for (const [name, value] of Object.entries(keptOnCell)) {
        xmlStream.addAttribute(name, value);
      }
    }

    switch (model.type) {
      case Enums.ValueType.Null:
        break;

      case Enums.ValueType.Number:
        // A non-finite number has no representation in SpreadsheetML — `<v>NaN</v>`
        // and `<v>Infinity</v>` are not valid `xsd:double`, and Excel opens such a
        // file to a repair dialog. It is written as a blank cell instead, which is
        // the same choice the pivot cache already makes for non-finite source data
        // (it emits the `<m />` null sentinel rather than `v="NaN"`). The cell keeps
        // its style, so only the unrepresentable value is dropped.
        if (Number.isFinite(model.value as number)) {
          xmlStream.leafNode("v", null, model.value);
        }
        break;

      case Enums.ValueType.Boolean:
        xmlStream.addAttribute("t", "b");
        xmlStream.leafNode("v", null, model.value ? "1" : "0");
        break;

      case Enums.ValueType.Checkbox:
        // Checkboxes are stored as boolean values
        xmlStream.addAttribute("t", "b");
        xmlStream.leafNode("v", null, model.value ? "1" : "0");
        break;

      case Enums.ValueType.Error:
        xmlStream.addAttribute("t", "e");
        xmlStream.leafNode("v", null, model.value.error);
        break;

      case Enums.ValueType.String:
      case Enums.ValueType.RichText:
        if (model.ssId !== undefined) {
          xmlStream.addAttribute("t", "s");
          xmlStream.leafNode("v", null, model.ssId);
        } else if (model.value && model.value.richText) {
          xmlStream.addAttribute("t", "inlineStr");
          xmlStream.openNode("is");
          model.value.richText.forEach(text => {
            this.richTextXform.render(xmlStream, text);
          });
          xmlStream.closeNode("is");
        } else {
          xmlStream.addAttribute("t", "str");
          xmlStream.leafNode("v", null, encodeOoxmlEscape(model.value));
        }
        break;

      case Enums.ValueType.Date:
        xmlStream.leafNode("v", null, dateToExcel(model.value, model.date1904));
        break;

      case Enums.ValueType.Hyperlink:
        // A hyperlink cell may also carry a formula (loaded from XLSX where
        // a `<hyperlink>` entry shares its address with a formula `<c>`).
        // Render the formula in that case so the underlying expression
        // survives the round-trip; the <hyperlink> element is emitted
        // separately via options.hyperlinks (collected in prepare).
        if (model.formula || model.sharedFormula) {
          this.renderFormula(xmlStream, model);
        } else if (model.ssId !== undefined) {
          xmlStream.addAttribute("t", "s");
          xmlStream.leafNode("v", null, model.ssId);
        } else if (Array.isArray(model.richText) && model.richText.length > 0) {
          // Inline rich-text representation — used when shared strings are
          // disabled (some streaming configurations).
          xmlStream.addAttribute("t", "inlineStr");
          xmlStream.openNode("is");
          model.richText.forEach(text => {
            this.richTextXform.render(xmlStream, text);
          });
          xmlStream.closeNode("is");
        } else {
          xmlStream.addAttribute("t", "str");
          xmlStream.leafNode("v", null, model.text);
        }
        break;

      case Enums.ValueType.Formula:
        this.renderFormula(xmlStream, model);
        break;

      case Enums.ValueType.Merge:
        // nothing to add
        break;

      default:
        break;
    }

    xmlStream.closeNode(); // </c>
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (this.skipping > 0) {
      this.skipping++;
      return true;
    }
    switch (node.name) {
      case "c":
        // The fields every cell ends up with are declared here. The model is kept as the loaded cell's value model, and
        // a property added after the literal costs a separate backing store — 40 bytes for every cell of the sheet.
        this.model = {
          address: node.attributes.r,
          type: undefined,
          value: undefined,
          styleId: undefined,
          style: undefined
        };
        this.t = node.attributes.t;
        this.currentNode = undefined;
        this.hasValueElement = false;
        this.hasFormulaElement = false;
        this.inlineString = undefined;
        if (node.attributes.s) {
          this.model.styleId = parseInt(node.attributes.s, 10);
        }
        if (node.attributes.cm) {
          this.model.cm = parseInt(node.attributes.cm, 10);
        }
        withKeptAttributes(
          this.model,
          "c",
          keepAttributes(node.attributes, CELL_MODELLED, KEPT_ATTRIBUTE_DEFAULTS.c)
        );
        return true;

      case "f":
        // A cell holds one formula and one value (`CT_Cell`: `f?`, `v?`, `is?`). An element's text may arrive in
        // pieces, which are joined, so a second element would read as more of the first — `<v>12.5</v><v>99</v>` as
        // `12.599` — and is refused instead.
        if (this.hasFormulaElement) {
          throw cellContentError(this.model.address, "has more than one <f>");
        }
        this.hasFormulaElement = true;
        this.currentNode = "f";
        // `xsd:unsignedInt`: a fill's members name their master by the number, which `+0` and `00` spell as `0` does.
        this.model.si = sharedIndexOf(node.attributes.si);
        // `normal` is the default: a formula that spells it out is an ordinary formula, as one that leaves it out is.
        this.model.shareType = node.attributes.t === "normal" ? undefined : node.attributes.t;
        this.model.ref = node.attributes.ref;
        withKeptAttributes(
          this.model,
          "f",
          keepAttributes(node.attributes, FORMULA_MODELLED, KEPT_ATTRIBUTE_DEFAULTS.f)
        );
        return true;

      case "v":
        if (this.hasValueElement) {
          throw cellContentError(this.model.address, "has more than one <v>");
        }
        this.currentNode = "v";
        this.hasValueElement = true;
        return true;

      case "is":
        // A rich string, read as the shared strings' `<si>` is: its text used to be collected from every `<t>` below
        // the cell, so a phonetic run's reading joined the string and ended the cell early.
        if (this.inlineString !== undefined) {
          throw cellContentError(this.model.address, "has more than one <is>");
        }
        this.parser = this.inlineStringXform;
        this.parser.parseOpen(node);
        return true;

      default:
        // `<extLst>`, or an element from elsewhere: its subtree is skipped. Declining it left its closing tag to be read
        // as the cell's own, which ended the cell early.
        this.skipping = 1;
        return true;
    }
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
      return;
    }
    if (this.skipping > 0) {
      return;
    }
    switch (this.currentNode) {
      case "f":
        this.model.formula = this.model.formula ? this.model.formula + text : text;
        break;
      case "v":
        this.model.value = this.model.value ? this.model.value + text : text;
        break;
      default:
        break;
    }
  }

  parseClose(name) {
    if (name !== "c") {
      if (this.parser) {
        if (!this.parser.parseClose(name)) {
          this.inlineString = this.inlineStringXform.model;
          this.parser = undefined;
        }
      } else if (this.skipping > 0) {
        this.skipping--;
      } else {
        this.currentNode = undefined;
      }
      return true;
    }

    const { model } = this;
    if (typeof model.formula === "string") {
      // `_xlfn.ANCHORARRAY(A1)` is how the file spells the spill-range operator `A1#`; the text is an `ST_Xstring`, so
      // its `_xHHHH_` escapes are decoded first.
      model.formula = fromFileFormula(decodeOoxmlEscape(model.formula));
    }
    // A `t="str"` cell's `<v>` — a string value or a formula's string result — is an `ST_Xstring` too.
    if (this.t === "str" && typeof model.value === "string" && model.value.includes("_x")) {
      model.value = decodeOoxmlEscape(model.value);
    }
    if (this.parser) {
      // An `<is>` still open: the cell is being ended early, by a `<c>` nested in it (see `RowXform`). What it already
      // holds is kept, and it is closed so that the next cell does not start inside it.
      this.inlineString = this.inlineStringXform.endEarly();
      this.parser = undefined;
    }
    this.skipping = 0;
    this.currentNode = undefined;
    // `<v/>` in a `t="str"` cell is the empty string — Excel's save of a formula whose result is `""`
    // (`<c t="str"><f>""</f><v/></c>`), or of an array formula's cell holding one. No text event arrives for it.
    if (this.t === "str" && this.hasValueElement && model.value === undefined) {
      model.value = "";
    }
    // An inline string's value is in `<is>`, not `<v>` (ECMA-376 §18.18.11). A cell with an `<is>` and no `<v>` is
    // read as one whatever its `t` says, which is the only reading its content has; one with both is read by its `t`.
    const inline =
      this.inlineString !== undefined && (this.t === "inlineStr" || !this.hasValueElement);

    // first guess on cell type
    if (model.formula || model.shareType) {
      model.type = Enums.ValueType.Formula;
      if (model.value || (this.t === "str" && model.value === "")) {
        if (this.t === "str") {
          model.result = model.value;
        } else if (this.t === "b") {
          model.result = parseBooleanValue(model.address, model.value);
        } else if (this.t === "e") {
          model.result = { error: model.value };
        } else if (this.t === "d") {
          // A cached result is typed by `t` like a value: an ISO date, read as a value cell's is below.
          model.result = parseDateValue(model.address, model.value);
        } else {
          model.result = parseNumberValue(model.address, model.value);
        }
        model.value = undefined;
      }
    } else if (inline) {
      // Already decoded: `TextXform` reads the `_xHHHH_` escapes.
      model.type = Enums.ValueType.String;
      model.value = this.inlineString;
    } else if (model.value !== undefined) {
      switch (this.t) {
        case "s":
          model.type = Enums.ValueType.String;
          model.value = parseSharedStringIndex(model.address, model.value);
          break;
        case "str":
          // Its `_xHHHH_` escapes were decoded when the cell closed.
          model.type = Enums.ValueType.String;
          break;
        case "inlineStr":
          // An inline string written in `<v>` rather than `<is>`: its `_xHHHH_` escapes are decoded here.
          model.type = Enums.ValueType.String;
          if (model.value.includes("_x")) {
            model.value = decodeOoxmlEscape(model.value);
          }
          break;
        case "b":
          model.type = Enums.ValueType.Boolean;
          model.value = parseBooleanValue(model.address, model.value);
          break;
        case "e":
          model.type = Enums.ValueType.Error;
          model.value = { error: model.value };
          break;
        case "d":
          // Strict OpenXML format stores dates as ISO strings with t="d"
          // See: https://www.loc.gov/preservation/digital/formats/fdd/fdd000401.shtml
          //
          // Through `parseOoxmlDate`, not `new Date(...)`. An OOXML datetime carries no timezone —
          // `2020-01-15T00:00:00` — and every JS engine reads an unsuffixed datetime as *local*, so this
          // branch produced a different instant in every timezone and read the date a day early anywhere
          // east of UTC. Every other read path in the library lands on UTC midnight; this one did not, so
          // the same workbook read back differently depending on which of two spellings of a date cell the
          // producer had chosen. `parseOoxmlDate` is the shared fix and already existed.
          model.type = Enums.ValueType.Date;
          model.value = parseDateValue(model.address, model.value);
          break;
        default:
          model.type = Enums.ValueType.Number;
          model.value = parseNumberValue(model.address, model.value);
          break;
      }
    } else {
      // A blank cell, in its format — the default one when it names none, since `s` defaults to 0: that is what sets
      // it apart from a styled row or column. A merged cell's covered part is one too; the merge itself, read from
      // `<mergeCells>`, is what makes it part of its master.
      model.type = Enums.ValueType.Null;
    }
    return false;
  }

  reconcile(model, options) {
    // A cell with no `s` has the workbook's default format, `cellXfs[0]` (ECMA-376 §18.3.1.4), and so does one whose
    // `s` names it. It is not copied onto the cell: a style with nothing of its own *is* the default format, as it is
    // for a cell made since, and the writer writes the default back. It still decides what the value is — a serial
    // number under a default date format is a date.
    const style = model.styleId ? options.styles?.getStyleModel(model.styleId) : undefined;
    if (style) {
      model.style = style;
    }
    const format = style || (model.styleId ? undefined : options.styles?.getDefaultStyleModel?.());
    if (model.styleId !== undefined) {
      model.styleId = undefined;
    }

    switch (model.type) {
      case Enums.ValueType.String:
        if (typeof model.value === "number") {
          // A numeric value on a String-typed cell is a sharedStrings index
          // (originated from t="s" in parseClose).
          //
          // Two malformed-file cases to consider:
          //   1. sharedStrings table missing entirely — degrade gracefully
          //      (consistent with the "missing-bits.xlsx" graceful-loading
          //      contract); leave value as the raw index so worksheets still
          //      load.
          //   2. sharedStrings table present but the specific index is out of
          //      range — this is the case that previously crashed with
          //      `TypeError: cannot access property "richText"`. Fail loudly
          //      with a typed ExcelError so callers get file-corruption
          //      context.
          if (options.sharedStrings) {
            const ssIndex = model.value;
            model.value = options.sharedStrings.getString(ssIndex);
            if (model.value === undefined) {
              throw cellContentError(
                model.address,
                `<v>${ssIndex}</v> names a shared string the shared strings do not have`
              );
            }
          }
        }
        if (model.value && model.value.richText) {
          model.type = Enums.ValueType.RichText;
        }
        break;

      case Enums.ValueType.Number:
        if (format && formatShowsDate(format)) {
          // A serial Excel cannot show as a date (it displays `#####`) stays a number.
          const value = excelToDateIfInRange(model.value, options.date1904);
          if (value instanceof Date) {
            model.type = Enums.ValueType.Date;
            model.value = value;
          }
        }
        break;

      case Enums.ValueType.Formula:
        // Only convert formula result to date if the result is a number
        // String results (t="str") should not be converted even if the cell has a date format
        if (
          model.result !== undefined &&
          typeof model.result === "number" &&
          format &&
          formatShowsDate(format)
        ) {
          model.result = excelToDateIfInRange(model.result, options.date1904);
        }
        if (model.shareType === "shared") {
          if (model.ref) {
            // master
            options.formulae[model.si] = model.address;
            if (options.sharedFormulaText) {
              options.sharedFormulaText[model.si] = model.formula;
            }
          } else {
            // slave
            model.sharedFormula = options.formulae[model.si];
            delete model.shareType;
            if (model.sharedFormula === undefined && options.pendingSharedFormulas) {
              // Its master has not been reached: it comes later in the sheet, or not at all. Settled once every
              // cell has been seen — see `settleSharedFormulas`.
              options.pendingSharedFormulas.push({ model, si: model.si });
            }
          }
          delete model.si;
        }
        // Convert cm metadata index into isDynamicArray flag.
        // The cm attribute (1-indexed) links to a cellMetadata record in
        // xl/metadata.xml. We use the precise dynamicArrayCmIndices set
        // (built by MetadataXform) to check whether this specific cm value
        // maps to an XLDAPR metadataType. Falls back to the coarser
        // hasDynamicArrayMetadata boolean for backwards compatibility.
        // We strip cm from the model — it will be reassigned during write prepare.
        if (model.cm) {
          if (options.dynamicArrayCmIndices) {
            if (options.dynamicArrayCmIndices.has(model.cm)) {
              model.isDynamicArray = true;
            }
          } else if (options.hasDynamicArrayMetadata) {
            model.isDynamicArray = true;
          }
        }
        delete model.cm;
        if (!model.isDynamicArray && model.shareType !== "array") {
          markStoredOrdinaryFormula(model);
        }
        break;

      default:
        break;
    }
  }
}

/**
 * Turn a reconciled cell model into a hyperlink cell pointing at `hyperlink`.
 *
 * Must run after the cell's own reconcile, because the display text comes from the resolved value — a shared string
 * index is not a display.
 */
function attachHyperlink(model, hyperlink: string, tooltip?: string): void {
  // CellHyperlinkValue.text is typed as string; if the shared-string
  // resolution produced a rich-text payload ({ richText: [...] }) we must
  // flatten it for `text` AND preserve the runs on `richText` so formatted
  // display survives round-trip.
  let source: unknown;
  if (model.type === Enums.ValueType.Formula) {
    // Formula + hyperlink: surface as a Hyperlink cell whose display is
    // the formula's evaluated result, but keep `model.formula` (and the
    // original result) on the model so write-time can re-emit both the
    // formula <c> and the <hyperlink> entry. The cell value layer ignores
    // unknown model fields, so the public Hyperlink shape stays clean
    // while round-trip data is preserved internally.
    source = model.result;
  } else {
    source = model.value;
    model.value = undefined;
  }
  const display = extractHyperlinkDisplay(source);
  model.text = display.text;
  if (display.richText) {
    model.richText = display.richText;
  } else {
    delete model.richText;
  }
  model.type = Enums.ValueType.Hyperlink;
  model.hyperlink = hyperlink;
  // The screen tip is the link's, and used to be dropped on read while every writer wrote it.
  if (tooltip !== undefined && tooltip !== "") {
    model.tooltip = tooltip;
  }
}

/**
 * Make a formula cell whose formula text is not in the file a plain value cell holding its cached result.
 *
 * That is a shared-formula dependent whose group has no master: the text lives only on the master, so the file holds
 * the result and nothing else.
 */
function formulaResultAsValue(model): void {
  const { result } = model;
  model.formula = undefined;
  model.sharedFormula = undefined;
  model.result = undefined;
  model.shareType = undefined;
  model.ref = undefined;
  model.value = result;
  model.type = getValueType(result);
}

export { CellXform, attachHyperlink, formulaResultAsValue };
