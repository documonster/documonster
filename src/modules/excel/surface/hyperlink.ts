/**
 * `Hyperlink` namespace surface — a sheet's hyperlinks, by cell or range, over any kind of value.
 *
 * `import { Hyperlink } from "documonster/excel"` →
 *   `Hyperlink.add(ws, "B2", { target: "https://example.com" })`, `Hyperlink.add(ws, "A1:C1", { location: "Data!A1" })`,
 *   `Hyperlink.find(ws, "B2")`, `Hyperlink.get(ws, "A1:C1")`, `Hyperlink.list(ws)`, `Hyperlink.remove(ws, "B2")`,
 *   `Hyperlink.clear(ws)`.
 *
 * A link annotates a cell or a range and leaves the values under it alone: a number keeps being a number, a date a
 * date. A link over a single text or formula cell is the same link the `{ text, hyperlink }` cell value form has
 * always written, and is read back in that form by `Cell.getValue`; this namespace answers for both, so a link is
 * listed the same whichever holder carries it (see `core/hyperlink.ts`).
 *
 * Links go in and come out as copies. `add` also takes a streaming worksheet writer (`Stream.WorksheetWriter`), whose
 * links are written when it is committed.
 */
import type { SheetHyperlink } from "@excel/core/hyperlink";
import { normalizeLinkRef } from "@excel/core/hyperlink";
import {
  attachHyperlink,
  clearHyperlinks,
  findHyperlink,
  getHyperlink,
  listHyperlinks,
  partlyOverlappingLinks,
  removeHyperlink
} from "@excel/core/sheet-hyperlinks";
import type { WorksheetData } from "@excel/core/worksheet-core";
import { checkWorksheet, checkWorksheetAttached } from "@excel/core/worksheet-core";
import type { StreamWorksheet } from "@excel/surface/stream-targets";
import { asStreamWorksheet, refuseStreamWorksheet } from "@excel/surface/stream-targets";
import type { CellPosition } from "@excel/types";
import { argumentChecks, checkSchema } from "@excel/utils/arguments";
import { colCache } from "@excel/utils/col-cache";
import { s } from "@utils/schema";
import type { SchemaMatches } from "@utils/schema";

/**
 * What a link leads to and how it is shown — {@link add}. At least one of `target` and `location` is given; both
 * together are a place inside an external destination (`other.xlsx` and `Sheet1!A1`).
 */
export interface AddHyperlinkOptions {
  /** An external destination — a URL, a `mailto:` address or a file path, optionally with a `#fragment`. */
  target?: string;
  /**
   * A place in this workbook — `"Sheet2!A1"`, `"'My Sheet'!B3"` or a defined name — with or without a leading `#`;
   * with `target`, the place inside that destination.
   */
  location?: string;
  /**
   * The screen tip Excel shows when the pointer rests on the link. XLSX and XLSB write it as it is; `.xls` holds at
   * most 255 characters, and writing a longer one there cuts it to fit and reports it in the write's `lost`.
   */
  tooltip?: string;
  /**
   * The display string the file records for the link. Excel shows the cell's own value whatever this says. It is
   * kept by a link the sheet holds — over a range, or over a value that is not text or a formula — and ignored for a
   * single text or formula cell, whose value carries the link and is its display.
   */
  display?: string;
}

const addOptionsSchema = s.object({
  target: s.string({ nonEmpty: true }).optional(),
  location: s.string({ nonEmpty: true }).optional(),
  tooltip: s.string().optional(),
  display: s.string().optional()
});
const _addOptionsMatch: SchemaMatches<typeof addOptionsSchema, AddHyperlinkOptions> = true;

/** `ref` checked as a cell or range of the sheet and put in the form links are kept under. */
function linkRef(where: string, argument: string, ref: unknown, range: boolean): string {
  const check = argumentChecks(where);
  check.required(argument, ref);
  check.reference(argument, ref, { range });
  return normalizeLinkRef(ref as string);
}

/** The sheet a read names; a streaming writer keeps no links to read back. */
function readable(ws: WorksheetData, where: string): WorksheetData {
  refuseStreamWorksheet(
    ws,
    where,
    "writes its links when it is committed and keeps none to read back"
  );
  checkWorksheet(ws);
  return ws;
}

/**
 * Link the cell or range `ref` to `options.target` (outside the workbook) or `options.location` (inside it), and
 * return a copy of the link. The values under it are left as they are, and the link stays when they change: setting a
 * new value on a linked cell keeps the cell linked (`remove` is how a link goes), and a value that brings a link of
 * its own (`{ text, hyperlink }`) replaces it — inside a linked range, the range gives that cell up.
 *
 * A link already inside `ref` is replaced. A link that `ref` would cut in two is refused rather than cut: remove it
 * first. On a streaming writer, whose written rows cannot give a cell back, `ref` may not overlap any link at all.
 *
 * @throws {ExcelArgumentError} when the options name neither `target` nor `location`, when `target` starts with `#`
 * or `location` is empty, or when `ref` cuts another link.
 * @throws {ExcelInvalidAddressError} when `ref` is not a cell or range of the sheet.
 */
export function add(
  ws: WorksheetData | StreamWorksheet,
  ref: string,
  options: AddHyperlinkOptions
): SheetHyperlink {
  const where = "Hyperlink.add";
  const check = argumentChecks(where);
  check.required("ws", ws);
  const local = linkRef(where, "ref", ref, true);
  check.required("options", options);
  checkSchema(where, "options", addOptionsSchema, options);
  if (options.target === undefined && options.location === undefined) {
    check.fail("options", "an object with a target, a location or both", options);
  }
  if (options.target?.startsWith("#")) {
    // `#Sheet2!A1` as a target would be written as a place in the workbook and read back as a `location`.
    check.fail(
      "options.target",
      "an external destination (a place in the workbook is a location)",
      options.target
    );
  }
  const location = options.location?.startsWith("#") ? options.location.slice(1) : options.location;
  if (location === "") {
    check.fail("options.location", "a place in the workbook", options.location);
  }
  const link: SheetHyperlink = {
    ref: local,
    ...(options.target === undefined ? {} : { target: options.target }),
    ...(location === undefined ? {} : { location }),
    ...(options.tooltip === undefined || options.tooltip === ""
      ? {}
      : { tooltip: options.tooltip }),
    ...(options.display === undefined ? {} : { display: options.display })
  };
  const writer = asStreamWorksheet(ws);
  if (writer !== undefined) {
    writer._checkOpen("add a hyperlink");
    // Rows already written cannot give a cell back, so a streamed link may not overlap another at all.
    const taken = writer._linkedRef(link.ref);
    if (taken !== undefined) {
      check.fail("ref", `a range no other link covers (${taken} is linked already)`, ref);
    }
    const own = writer._pendingValueLinkIn(link.ref);
    if (own !== undefined) {
      check.fail("ref", `a range no other link covers (${own} carries a link of its own)`, ref);
    }
    writer._addHyperlink(link);
    return { ...link };
  }
  checkWorksheetAttached(ws as WorksheetData);
  const cut = partlyOverlappingLinks(ws as WorksheetData, local);
  if (cut.length > 0) {
    check.fail("ref", `a range that does not cut the link over ${cut[0].ref}`, ref);
  }
  return attachHyperlink(ws as WorksheetData, link);
}

/** A copy of the link whose `ref` is exactly `ref` (`"B2"` or `"A1:C3"`), or `undefined`. */
export function get(ws: WorksheetData, ref: string): SheetHyperlink | undefined {
  const local = linkRef("Hyperlink.get", "ref", ref, true);
  return getHyperlink(readable(ws, "Hyperlink.get"), local);
}

/**
 * A copy of the link covering the cell `addr` — its own, or the range it lies in — or `undefined`. Creates nothing.
 */
export function find(ws: WorksheetData, addr: string | CellPosition): SheetHyperlink | undefined {
  const where = "Hyperlink.find";
  let row: number;
  let col: number;
  if (typeof addr === "string") {
    ({ row, col } = colCache.decodeAddress(linkRef(where, "addr", addr, false)));
  } else {
    const check = argumentChecks(where);
    check.required("addr", addr);
    check.record("addr", addr);
    check.number("addr.row", addr.row, { integer: true, min: 1, max: 1048576 });
    check.number("addr.col", addr.col, { integer: true, min: 1, max: 16384 });
    ({ row, col } = addr);
  }
  return findHyperlink(readable(ws, where), row, col);
}

/** Copies of every link on the sheet, ordered by their top-left cell. */
export function list(ws: WorksheetData): SheetHyperlink[] {
  return listHyperlinks(readable(ws, "Hyperlink.list"));
}

/**
 * Remove the link whose `ref` is exactly `ref`. Returns `true` if there was one. A text cell that carried it keeps its
 * text.
 */
export function remove(ws: WorksheetData, ref: string): boolean {
  const local = linkRef("Hyperlink.remove", "ref", ref, true);
  const sheet = readable(ws, "Hyperlink.remove");
  checkWorksheetAttached(sheet);
  return removeHyperlink(sheet, local);
}

/** Remove every link on the sheet; the values stay. */
export function clear(ws: WorksheetData): void {
  const sheet = readable(ws, "Hyperlink.clear");
  checkWorksheetAttached(sheet);
  clearHyperlinks(sheet);
}
