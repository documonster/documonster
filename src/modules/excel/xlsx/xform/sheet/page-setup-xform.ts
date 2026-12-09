import { addKeptAttributes, keepAttributes, withKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean, parseXsdIntOrText } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

function booleanToXml(model: boolean): string | undefined {
  return model ? "1" : undefined;
}
// Each of these omits the schema's default and writes anything else as it is: a value outside the vocabulary that
// reaches here is one a reader kept as read (`withKeptSheetSettings`), since a caller's is refused before.
function pageOrderToXml(model: string | undefined): string | undefined {
  return model === "downThenOver" ? undefined : model;
}
function cellCommentsToXml(model: string | undefined): string | undefined {
  switch (model) {
    case "None":
    case "none":
      return undefined;
    // ST_CellComments spells it `asDisplayed`. `asDisplyed` is how this library used to spell it, and it was written
    // out as given — a value Excel repairs — while the correct spelling, which the reader returns, was dropped.
    case "asDisplayed":
    case "asDisplyed":
      return "asDisplayed";
    default:
      return model;
  }
}
function errorsToXml(model: string | undefined): string | undefined {
  return model === "displayed" ? undefined : model;
}
interface PageSetupModel {
  paperSize?: number;
  orientation?: string;
  horizontalDpi?: number;
  verticalDpi?: number;
  pageOrder?: string;
  blackAndWhite?: boolean;
  draft?: boolean;
  cellComments?: string;
  errors?: string;
  scale?: number;
  fitToWidth?: number;
  fitToHeight?: number;
  firstPageNumber?: number;
  useFirstPageNumber?: boolean;
  usePrinterDefaults?: boolean;
  copies?: number;
  /**
   * `r:id` of the printer-settings part, when the source sheet had one.
   *
   * Not a modelled page-setup property — it is the only thing that connects the
   * sheet to a preserved `xl/printerSettings/printerSettingsN.bin`. Dropping it
   * while preserving the part and its relationship produces a package that
   * carries printer settings no sheet refers to, which is the same as not having
   * preserved them at all. The writer re-emits whatever id that relationship
   * ended up with, since a preserved id can collide with a freshly allocated one.
   */
  rId?: string;
}

/**
 * A DPI attribute as a number, or `undefined` when the file does not state one.
 *
 * **Two ways a file says nothing, and both mean `undefined`.** The attribute may be missing, or it may be
 * present holding 4294967295 — which is `0xFFFFFFFF`, the value Excel and older versions of this library write
 * to mean "unset" rather than a resolution of four billion dots per inch. `_dpiToXml` below has always dropped
 * it on the way out, so an XLSX round trip was already treating it as absence; letting it into the model meant
 * only the XLSX writer knew that, and the XLSB writer put it into `BrtPageSetup` verbatim where the schema's
 * default is 600.
 *
 * Fixing only the missing-attribute case left the asymmetry in place for any file that states the sentinel
 * explicitly — `examples/data/test.xlsx` is one, and it was the single remaining offender out of 221
 * `BrtPageSetup` records once the examples were regenerated. One rule, applied wherever the value comes from.
 */
function parseDpi(value: string | undefined): number | string | undefined {
  // The sentinel is outside `xsd:int`, so it is recognised before the value is parsed as one.
  if (value === undefined || value.trim() === String(DPI_UNSET)) {
    return undefined;
  }
  return parseXsdIntOrText(value);
}

/** `0xFFFFFFFF` — what a file writes into a DPI attribute when nothing chose one. */
const DPI_UNSET = 4294967295;

/** What a `<pageSetup>`'s model holds; anything else the file says is kept as read. */
const MODELLED = new Set([
  "paperSize",
  "orientation",
  "horizontalDpi",
  "verticalDpi",
  "pageOrder",
  "blackAndWhite",
  "draft",
  "cellComments",
  "errors",
  "scale",
  "fitToWidth",
  "fitToHeight",
  "firstPageNumber",
  "useFirstPageNumber",
  "usePrinterDefaults",
  "copies"
]);

class PageSetupXform extends BaseXform {
  get tag(): string {
    return "pageSetup";
  }

  private _dpiToXml(value: number | string | undefined): number | string | undefined {
    // Excel commonly omits these attributes. 4294967295 is used as a sentinel default
    // when parsing missing values; it should never be serialized back out.
    if (value === undefined) {
      return undefined;
    }
    // Text a reader kept as read (`withKeptSheetSettings`).
    if (typeof value === "string") {
      return value;
    }
    if (!Number.isFinite(value)) {
      return undefined;
    }
    if (value === 4294967295) {
      return undefined;
    }
    return value;
  }

  render(xmlStream: XmlSink, model: PageSetupModel): void {
    if (model) {
      const useFirstPageNumber = model.useFirstPageNumber ?? model.firstPageNumber !== undefined;
      const attributes = {
        paperSize: model.paperSize,
        orientation: model.orientation,
        horizontalDpi: this._dpiToXml(model.horizontalDpi),
        verticalDpi: this._dpiToXml(model.verticalDpi),
        pageOrder: pageOrderToXml(model.pageOrder),
        blackAndWhite: booleanToXml(model.blackAndWhite!),
        draft: booleanToXml(model.draft!),
        cellComments: cellCommentsToXml(model.cellComments),
        errors: errorsToXml(model.errors),
        // Only output non-default values (matches Excel behavior)
        scale: model.scale !== 100 ? model.scale : undefined,
        fitToWidth: model.fitToWidth !== 1 ? model.fitToWidth : undefined,
        fitToHeight: model.fitToHeight !== 1 ? model.fitToHeight : undefined,
        firstPageNumber: useFirstPageNumber ? model.firstPageNumber : undefined,
        useFirstPageNumber: booleanToXml(useFirstPageNumber),
        // The schema's default is true: only `false` says anything a file without it does not.
        usePrinterDefaults: model.usePrinterDefaults === false ? "0" : undefined,
        // `copies` belongs to the same "only non-default values" policy as the three above and was the one
        // attribute missing from it. The reader used to supply 1 when the file stated nothing, so a
        // read-modify-write grew a `copies="1"` the original did not have — a no-op edit produced a diff, which is how this was
        // found: an unrelated sparkline round-trip check reported the sheet 11 bytes larger.
        //
        // Fixed here rather than in the reader. The reader fabricates defaults for `verticalDpi`, `pageOrder`,
        // `cellComments`, `errors`, `scale`, `fitToWidth` and `fitToHeight` too, and that is the deeper wart —
        // `firstPageNumber` shows the right shape, reporting `undefined` when the attribute is absent. But those
        // are suppressed on the way out, so they change no file today, and making the reader stop inventing them
        // changes what every consumer of `pageSetup` sees. That is a decision worth taking on its own.
        copies: model.copies !== 1 ? model.copies : undefined,
        "r:id": model.rId
      };
      const all = addKeptAttributes(attributes as Record<string, unknown>, model, "pageSetup");
      if (Object.values(all).some((value: unknown) => value !== undefined)) {
        xmlStream.leafNode(this.tag, all as Record<string, string | number | undefined>);
      }
    }
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case this.tag:
        this.model = {
          // A number that is not one keeps its text, for the reader to set aside (`sheet-settings-checks`).
          paperSize: parseXsdIntOrText(node.attributes.paperSize),
          orientation: node.attributes.orientation ?? "portrait",
          // **Absent is `undefined`, not a sentinel.** These used to parse to 4294967295 when the attribute was
          // missing, and `_dpiToXml` below knew to strip that on the way back out — which made an XLSX round
          // trip correct and left every other writer holding a value that means "absent" while looking like a
          // number. The XLSB writer duly wrote 0xFFFFFFFF into `BrtPageSetup` where the schema's default is
          // 600, so a sheet with no stated resolution printed at the consumer's resolution rather than the
          // author's. One representation of absence, and no writer needs to know about a magic number.
          horizontalDpi: parseDpi(node.attributes.horizontalDpi),
          verticalDpi: parseDpi(node.attributes.verticalDpi),
          pageOrder: node.attributes.pageOrder ?? "downThenOver",
          blackAndWhite: parseXsdBoolean(node.attributes.blackAndWhite) ?? false,
          draft: parseXsdBoolean(node.attributes.draft) ?? false,
          cellComments: node.attributes.cellComments ?? "None",
          errors: node.attributes.errors ?? "displayed",
          scale: parseXsdIntOrText(node.attributes.scale) ?? 100,
          fitToWidth: parseXsdIntOrText(node.attributes.fitToWidth) ?? 1,
          fitToHeight: parseXsdIntOrText(node.attributes.fitToHeight) ?? 1,
          firstPageNumber: parseXsdIntOrText(node.attributes.firstPageNumber),
          useFirstPageNumber: parseXsdBoolean(node.attributes.useFirstPageNumber) ?? false,
          // The schema's default is true, which is what a file without the attribute says.
          usePrinterDefaults: parseXsdBoolean(node.attributes.usePrinterDefaults) ?? true,
          // Absent stays absent, as `firstPageNumber` does: the model's `copies` is optional and means one.
          copies: parseXsdIntOrText(node.attributes.copies),
          rId: node.attributes["r:id"]
        };
        withKeptAttributes(
          this.model,
          "pageSetup",
          keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.pageSetup)
        );
        return true;
      default:
        return false;
    }
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { PageSetupXform };
