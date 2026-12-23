import { Enums } from "@excel/core/enums";
import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { ExcelLimitExceededError } from "@excel/errors";
import type { Style } from "@excel/types";
import type { ArrayRange } from "@excel/utils/array-ranges";
import { colCache } from "@excel/utils/col-cache";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { readCellColumn, readRowNumber } from "@excel/xlsx/xform/sheet/cell-reference";
import { CellXform } from "@excel/xlsx/xform/sheet/cell-xform";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface RowXformOptions {
  maxItems?: number;
  /** Collapse styled blank cells instead of materialising them — see the call site. */
  blankCells?: "keep" | "collapse";
  /** Called for each collapsed cell, with zero-based row and column. */
  collectStyledBlank?: (row: number, column: number, styleId: number) => void;
}

/**
 * Write/parse options threaded through the sheet xform tree. The style
 * manager is carried loosely (the stream writer types it as `object`); row
 * xform narrows it to the style-manager surface at the call site.
 */
interface StyleManagerLike {
  addStyleModel(model: Partial<Style>): number;
  getStyleModel(id: number): Style | null;
}
interface RowXformPrepareOptions {
  styles: object;
  /**
   * Whether the workbook counts days from 1904.
   *
   * Not read here — it is forwarded whole to `CellXform.prepare`, which stamps it onto every date cell so that
   * `toXml` converts against the right epoch. Declared anyway, because it *was* travelling through this object
   * undeclared: the streaming writer simply did not put it in, and nothing said it was missing. A field a type
   * does not mention is a field a caller cannot be told to supply.
   */
  date1904?: boolean;
  /** The name of the table containing a cell address, forwarded to `CellXform.prepare` — see `tableNameAt`. */
  tableNameAt?: (address: string) => string | undefined;
  /**
   * The sheet's array ranges claimed so far, forwarded to `CellXform.prepare`, which writes a master inside an earlier
   * range as its cached result — see `claimArrayRange`. One list per sheet, kept across rows.
   */
  arrayRanges?: ArrayRange[];
  /** The style id the sheet's `<col>` gives a one-based column, once the columns are prepared. */
  columnStyleId?: (column: number) => number | undefined;
}

interface RowModel {
  number: number;
  min?: number;
  max?: number;
  cells: unknown[];
  styleId?: number;
  hidden?: boolean;
  bestFit?: boolean;
  height?: number;
  customHeight?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
  style?: Partial<Style>;
  dyDescent?: number;
}

/**
 * Whether a parsed cell carries formatting and nothing else.
 *
 * **Asked of the type `CellXform` gave the cell, not of its fields.** That parser types a cell `Null` exactly when it
 * has a style and nothing else — no value, and no `<f>` — and it is the one place that knows: listing the fields here
 * instead missed a cell that only points at a shared formula, `<f t="shared" si="0"/>`, which has no formula text and
 * no `sharedFormula` until `reconcile`, so it was collapsed as a blank.
 *
 * A hyperlink or a comment cannot be seen from here at all: both reach the cell after `<sheetData>` is read.
 * `WorkSheetXform.reconcile` takes such a cell back out of its rectangle (`restoreAnnotatedBlanks`) before attaching
 * either.
 */
function isStyledBlank(cell: { readonly type?: number }): boolean {
  return cell.type === Enums.ValueType.Null;
}

/** What a `<row>`'s model holds; the rest — `thickTop`, `thickBot`, `ph` — is kept as read. */
const MODELLED = new Set([
  "r",
  "spans",
  "s",
  "customFormat",
  "ht",
  "hidden",
  "bestFit",
  "customHeight",
  "outlineLevel",
  "collapsed"
]);

/**
 * A `<row>`'s own attributes as its model, with no cells: shared with the streaming reader, so the two read a row the
 * same way. `previousRow` is the number of the row before, which a row with no `r` follows.
 */
export function readRowModel(
  attributes: Readonly<Record<string, string>>,
  previousRow: number
): RowModel {
  const spans = attributes.spans;
  let spanMin: number | undefined;
  let spanMax: number | undefined;
  if (spans) {
    const colonIdx = spans.indexOf(":");
    spanMin = parseInt(spans, 10); // parses up to non-digit
    spanMax = colonIdx > -1 ? parseInt(spans.substring(colonIdx + 1), 10) : undefined;
  }
  // `r` is optional (ECMA-376 §18.3.1.73): a row without one follows the previous row, which is not the same
  // as the count of rows seen once an explicit `r` has skipped ahead.
  const rowNumber = readRowNumber(attributes.r, previousRow);
  const model: RowModel = { number: rowNumber, min: spanMin, max: spanMax, cells: [] };
  // A row's `s` applies only with `customFormat` (ECMA-376 §18.3.1.73), and Excel ignores it otherwise: a row
  // that names a format without it shows its empty cells in the default one.
  if (attributes.s && parseXsdBoolean(attributes.customFormat)) {
    model.styleId = parseInt(attributes.s, 10);
  }
  if (parseXsdBoolean(attributes.hidden)) {
    model.hidden = true;
  }
  if (parseXsdBoolean(attributes.bestFit)) {
    model.bestFit = true;
  }
  if (attributes.ht) {
    model.height = parseFloat(attributes.ht);
  }
  if (parseXsdBoolean(attributes.customHeight)) {
    model.customHeight = true;
  } else if (attributes.ht) {
    // A height Excel worked out from the row's content rather than one a person set, which it works out again on open
    // (measured: an `ht` of 45 on a one-line row opened as 15). Left unstated, the writer took it for a set height and
    // wrote it back with `customHeight`, so the row stopped fitting its content.
    model.customHeight = false;
  }
  if (attributes.outlineLevel) {
    model.outlineLevel = parseInt(attributes.outlineLevel, 10);
  }
  // Stated either way: a file's row is collapsed exactly where it says so, whatever its outline level.
  model.collapsed = parseXsdBoolean(attributes.collapsed) ?? false;
  withKeptAttributes(
    model,
    "row",
    keepAttributes(attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.row)
  );
  if (attributes["x14ac:dyDescent"] !== undefined) {
    model.dyDescent = parseFloat(attributes["x14ac:dyDescent"]);
  }
  return model;
}

/**
 * Whether a parsed `<row>` is one the sheet holds: it has a cell, or a setting of its own — the same test
 * `rowCarriesSettings` applies on write, asked of the parsed model. `spans` and `x14ac:dyDescent` are hints Excel writes
 * on every row and say nothing about it.
 *
 * A row that fails it is not modelled, and so is counted against neither `maxRows` nor `maxEmptyRows`. Excel writes
 * such a row around the styled blanks `blankCells: "collapse"` takes out of it, and counting the `<row>` elements meant
 * a sheet of three rows of data under a formatted region was refused as one of thousands, though the read held three
 * (issue #305). The XLSB and `.xls` readers model and count rows this way already.
 */
function rowModelIsHeld(model: RowModel): boolean {
  return (
    model.cells.length > 0 ||
    !!model.styleId ||
    model.height !== undefined ||
    model.hidden === true ||
    (model.outlineLevel ?? 0) > 0 ||
    model.collapsed === true ||
    keptAttributesOf(model, "row") !== undefined
  );
}

class RowXform extends BaseXform<RowModel> {
  declare private maxItems?: number;
  declare private options?: RowXformOptions;
  declare public map: Record<string, BaseXform>;
  declare public parser?: BaseXform;
  declare private lastRowNumber: number;
  declare private lastCellCol: number;
  /** Whether a `<row>` is open — only then is a `<c>` this parser's to take. */
  declare private inRow: boolean;
  /** Depth inside an element of a row this parser does not model, whose subtree is skipped. */
  declare private skipping: number;

  constructor(options?: RowXformOptions) {
    super();

    this.maxItems = options && options.maxItems;
    this.options = options;
    this.map = {
      c: new CellXform()
    };
  }

  get tag(): string {
    return "row";
  }

  reset(): void {
    super.reset();
    this.lastRowNumber = 0;
    this.lastCellCol = 0;
    this.inRow = false;
    this.skipping = 0;
  }

  prepare(model: RowModel, options: RowXformPrepareOptions): void {
    const styles = options.styles as StyleManagerLike;
    const styleId = styles.addStyleModel(model.style ?? {});
    if (styleId) {
      model.styleId = styleId;
    }
    const cellXform = this.map.c as CellXform;
    model.cells.forEach(cellModel => {
      cellXform.prepare(cellModel, options);
      // **A blank cell in the default style still says something under a styled row or column**: that this cell is
      // *not* formatted like its neighbours. Written as nothing, it took the row's or column's style instead — and the
      // dimension, counted from the model, still included it, so the next read moved the dimension.
      const cell = cellModel as { type?: number; styleId?: number; address?: string };
      if (
        cell.type === Enums.ValueType.Null &&
        cell.styleId === undefined &&
        (model.styleId || options.columnStyleId?.(colCache.decodeCol(cell.address ?? "A")))
      ) {
        cell.styleId = 0;
      }
    });
  }

  render(xmlStream: XmlSink, model?: RowModel, _options?: unknown): void {
    if (!model) {
      return;
    }
    xmlStream.openNode("row");
    xmlStream.addAttribute("r", model.number);
    if (model.height != null && model.height > 0) {
      xmlStream.addAttribute("ht", model.height);
      if (model.customHeight !== false) {
        xmlStream.addAttribute("customHeight", "1");
      }
    } else if (model.height === 0) {
      // height=0 signals auto-height: write a minimal ht hint without
      // customHeight so Excel recalculates the row height on open.
      xmlStream.addAttribute("ht", 1);
    }
    if (model.hidden) {
      xmlStream.addAttribute("hidden", "1");
    }
    if (model.min! > 0 && model.max! > 0 && model.min! <= model.max!) {
      xmlStream.addAttribute("spans", `${model.min}:${model.max}`);
    }
    if (model.styleId) {
      xmlStream.addAttribute("s", model.styleId);
      xmlStream.addAttribute("customFormat", "1");
    }
    // Output dyDescent if present (MS extension for font descent)
    if (model.dyDescent !== undefined) {
      xmlStream.addAttribute("x14ac:dyDescent", model.dyDescent);
    }
    if (model.outlineLevel) {
      xmlStream.addAttribute("outlineLevel", model.outlineLevel);
    }
    if (model.collapsed) {
      xmlStream.addAttribute("collapsed", "1");
    }
    for (const [name, value] of Object.entries(keptAttributesOf(model, "row") ?? {})) {
      xmlStream.addAttribute(name, value);
    }

    const cellXform = this.map.c as CellXform;
    model.cells.forEach(cellModel => {
      // CellXform.render takes (xmlStream, model); the row's `options` is not
      // consumed by it (it was silently ignored under the previous any typing).
      cellXform.render(xmlStream, cellModel);
    });

    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      if (node.name !== "c") {
        this.parser.parseOpen(node);
        return true;
      }
      // **A `<c>` inside a cell ends that cell**, as a sibling's start would; the streaming reader does the same. It
      // used to restart the open cell, discarding what it held and leaving its own `</c>` to end the row.
      this.parser.parseClose("c");
      this.addCell();
    }
    if (this.skipping > 0) {
      this.skipping++;
      return true;
    }
    if (node.name === "row") {
      this.inRow = true;
      // Reset lastCellCol for each new row
      this.lastCellCol = 0;
      const model: RowModel = (this.model = readRowModel(node.attributes, this.lastRowNumber));
      this.lastRowNumber = model.number;
      return true;
    }

    // **A cell belongs to an open row, or to nothing.** A `<c>` directly inside `<sheetData>` reached this parser
    // through its list, which offers every element to its child; taking it put the cell in whichever row had last
    // closed, and before the first row it dereferenced a row that did not exist — an untyped `TypeError` out of
    // `parseClose`. Declining it lets the list skip it, which is what the streaming reader does with the same markup.
    if (!this.inRow) {
      return false;
    }
    this.parser = this.map[node.name];
    if (this.parser) {
      this.parser.parseOpen(node);
      if (node.name === "c") {
        // Placed before its content is read, so that a refusal of the content names the cell even when `r` is absent.
        this.placeCell();
      }
      return true;
    }
    // Something else inside the row (an `extLst`, a foreign element): its subtree is skipped. Returning false here
    // left its closing tag to be read as the row's own, which ended the row early.
    this.skipping = 1;
    return true;
  }

  parseText(text: string): void {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.addCell();
      }
      return true;
    }
    if (this.skipping > 0) {
      this.skipping--;
      return true;
    }
    if (name !== "row") {
      // The surplus `</c>` of a cell ended early by a nested one: it closes nothing, and must not close the row.
      return true;
    }
    this.inRow = false;
    return false;
  }

  /** Give the cell the cell parser has just opened its address in the open row. */
  private placeCell(): void {
    const cellModel = this.parser!.model;
    // See `cell-reference.ts`: a missing `r` follows the previous cell, a present one must name a cell of this row.
    const written = cellModel.address;
    this.lastCellCol = readCellColumn(written, this.model!.number, this.lastCellCol);
    if (!written || colCache.decodePlainRow(written) === 0) {
      // Absent, or spelled `$A$1`: the address is the one the cell was placed at.
      cellModel.address = colCache.encodeAddress(this.model!.number, this.lastCellCol);
    }
  }

  /** Place the cell the cell parser has just finished in the open row. */
  private addCell(): void {
    const cellModel = this.parser!.model;
    // **A styled cell with no value is collapsed rather than materialised.**
    //
    // `<c r="A9" s="3"/>` is what Excel writes for formatting applied past the data, one per cell — 62,400 of them
    // for an eight-column region against 200 rows of actual data, costing 36.8 MB retained and reporting 8,000
    // physical rows where there are 200. The binary container has the identical shape and the identical cost.
    //
    // **Collapsed, not dropped.** The run is handed to `collectStyledBlank`, which accumulates rectangles into the
    // same `styledBlankRanges` the XLSB reader fills and both writers expand again — so a formatted region survives
    // a round trip through either container and nothing is owed to a fidelity report. That shared field is why this
    // is not the lossy sibling of a lossless option: making them differ would have been the worse API.
    if (this.options?.blankCells === "collapse" && isStyledBlank(cellModel)) {
      this.options.collectStyledBlank?.(
        this.model!.number - 1,
        colCache.decodeCol(cellModel.address) - 1,
        cellModel.styleId ?? 0
      );
    } else {
      this.model!.cells.push(cellModel);
    }
    if (this.maxItems && this.model!.cells.length > this.maxItems) {
      throw new ExcelLimitExceededError("column", this.maxItems, { limit: "maxCols" });
    }
    this.parser = undefined;
  }

  reconcile(model: RowModel, options: RowXformPrepareOptions): void {
    const styles = options.styles as StyleManagerLike;
    // Format 0 is the default, which a row with no `s` has too (`s` defaults to 0).
    model.style = model.styleId ? (styles.getStyleModel(model.styleId) ?? undefined) : {};
    if (model.styleId !== undefined) {
      model.styleId = undefined;
    }

    const cellXform = this.map.c as CellXform;
    model.cells.forEach(cellModel => {
      cellXform.reconcile(cellModel, options);
    });
  }
}

export { RowXform, rowModelIsHeld, type RowModel };
