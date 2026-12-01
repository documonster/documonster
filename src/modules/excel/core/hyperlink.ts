/**
 * Hyperlinks: what makes one *internal*, and the sheet-level record a link over any cell or range is kept in.
 *
 * A link within the workbook is spelled `#'Sheet Name'!A1` in the model, and the distinction decides how it is written
 * in both containers: OOXML puts it in `<hyperlink location="…">` with **no** relationship, and BIFF12 puts it in
 * `BrtHLink`'s location field with an empty relationship id.
 *
 * **This lives here because three writers ask the question and the answer has to be one answer.** `xlsx/xform/sheet/`
 * owned it, `stream/sheet-rels-writer.ts` imported it from there, and the XLSB writer asked it again with its own
 * `startsWith("#")` — which is how the XLSB path came to allocate a relationship for every link and turn `#Linked!A1`
 * into an *external* URL that navigated nowhere. Excel's own save of the same workbook carries no hyperlink
 * relationship at all.
 *
 * **A link is an annotation over a range, not part of a cell's value.** Every container stores it that way — XLSX's
 * `<hyperlink ref>`, BIFF8's `HLink`, BIFF12's `BrtHLink` all name a range and say nothing about the value under it —
 * and so does a worksheet: every link is a {@link SheetHyperlink} in `WorksheetData._hyperlinks`, the one place a link
 * is kept. The `{ text, hyperlink }` form a cell value and a cell model have always had exists only at the public
 * boundary: a text or ordinary-formula cell under a link over that cell alone *reads* as that form
 * ({@link carriesLinkOnValue} is the rule, applied when the cell is read), and a value or model in that form is
 * stored as its plain value plus a sheet link. The model keeps the same split, so the same workbook reads to the same
 * model from any container.
 *
 * Layer 4 `core/` rather than either writer's tree, so `xlsb/` can reach it without a sideways import. It imports
 * nothing from the cell or worksheet modules, which both consult it.
 */
import { colCache } from "@excel/utils/col-cache";

/**
 * A hyperlink over a cell or a range of a worksheet — `Hyperlink.list`, `Hyperlink.get`, `Hyperlink.find`.
 *
 * At least one of `target` and `location` is set. Both together are a place inside an external destination — XLSX's
 * `r:id` with a `location`, a workbook link to `other.xlsx` and its `Sheet1!A1` — and such a link is always kept by
 * the sheet, because the single-string `{ text, hyperlink }` form cannot tell `other.xlsx#Sheet1!A1` written as one
 * target from the same two parts written apart, and a file writes them back the way they were read.
 */
export interface SheetHyperlink {
  /** The cell or range the link covers: `"B2"` or `"B2:C4"`. */
  ref: string;
  /** An external destination — a URL, a `mailto:` address or a file path, optionally with a `#fragment`. */
  target?: string;
  /**
   * A place in this workbook — `"Sheet2!A1"`, `"'My Sheet'!B3"` or a defined name — without a leading `#`; with a
   * `target`, the place inside that destination.
   */
  location?: string;
  /**
   * The screen tip Excel shows when the pointer rests on the link. XLSX and XLSB write it as it is; `.xls`
   * (`HLinkTooltip`) holds at most 255 characters, and a longer one is cut to fit and reported in `lost`.
   */
  tooltip?: string;
  /**
   * The display string the file records for the link. Excel shows the cell's own value, so this is informational;
   * it is kept and written back by a link the sheet holds, and is not kept by a link a text or formula cell's value
   * carries, whose value is the display.
   */
  display?: string;
}

/** Whether `target` names a place inside the workbook rather than an external resource. */
export function isInternalLink(target: string): boolean {
  return target.startsWith("#");
}

/**
 * The `location` an internal link declares, without the leading `#`.
 *
 * Returns `undefined` for an external target, so a caller writes the relationship instead — the two are exclusive and
 * this is the seam that says so.
 */
export function internalLinkLocation(target: string): string | undefined {
  return isInternalLink(target) ? target.slice(1) : undefined;
}

/**
 * A link's destination in the single-string form a cell value's `hyperlink` uses: the URL, `#` and the location, or
 * — for a place inside an external destination — the two joined by `#`.
 */
export function linkDestination(link: Pick<SheetHyperlink, "target" | "location">): string {
  if (link.location === undefined) {
    return link.target ?? "";
  }
  return `${link.target ?? ""}#${link.location}`;
}

/** The `target` / `location` pair a single-string destination stands for — the inverse of {@link linkDestination}. */
export function linkFromDestination(
  destination: string
): { target: string } | { location: string } {
  const location = internalLinkLocation(destination);
  return location === undefined ? { target: destination } : { location };
}

/** One-based inclusive bounds of a link's `ref`. */
export interface LinkBounds {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** The bounds `ref` covers. Throws `ExcelInvalidAddressError` for a reference that is not a cell or a range. */
export function linkBounds(ref: string): LinkBounds {
  const decoded = colCache.decode(ref) as Partial<LinkBounds> & { row?: number; col?: number };
  if (decoded.top !== undefined) {
    return {
      top: decoded.top,
      left: decoded.left!,
      bottom: decoded.bottom!,
      right: decoded.right!
    };
  }
  return { top: decoded.row!, left: decoded.col!, bottom: decoded.row!, right: decoded.col! };
}

/** `ref` in the form writers emit: `"B2"` for one cell, `"B2:C4"` for a range, without `$`. */
export function normalizeLinkRef(ref: string): string {
  return boundsRef(linkBounds(ref.replace(/\$/g, "")));
}

/** The reference `bounds` names. */
export function boundsRef(bounds: LinkBounds): string {
  const tl = colCache.n2l(bounds.left) + bounds.top;
  if (bounds.top === bounds.bottom && bounds.left === bounds.right) {
    return tl;
  }
  return `${tl}:${colCache.n2l(bounds.right)}${bounds.bottom}`;
}

/** Whether `bounds` covers the one-based cell `(row, col)`. */
export function boundsCover(bounds: LinkBounds, row: number, col: number): boolean {
  return row >= bounds.top && row <= bounds.bottom && col >= bounds.left && col <= bounds.right;
}

/** Whether two bounds share a cell. */
export function boundsIntersect(a: LinkBounds, b: LinkBounds): boolean {
  return a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
}

/** Rows per band of a {@link LinkIndex}. */
const BAND = 32;
/** A link spanning more bands than this goes in {@link LinkIndex.tall}, so a whole-column link is one entry. */
const MAX_BANDS = 64;

/**
 * An overlap index over links, by row band — the shape `core/merge-index.ts` uses for merges. Asking every cell of a
 * sheet "which link covers you" by walking the links was O(cells × links): the PDF and Word bridges ask it of every
 * cell they render.
 */
export interface LinkIndex<T> {
  readonly bands: Map<number, { bounds: LinkBounds; item: T }[]>;
  readonly tall: { bounds: LinkBounds; item: T }[];
}

export function createLinkIndex<T>(): LinkIndex<T> {
  return { bands: new Map(), tall: [] };
}

export function linkIndexAdd<T>(index: LinkIndex<T>, bounds: LinkBounds, item: T): void {
  const entry = { bounds, item };
  const first = Math.floor(bounds.top / BAND);
  const last = Math.floor(bounds.bottom / BAND);
  if (last - first + 1 > MAX_BANDS) {
    index.tall.push(entry);
    return;
  }
  for (let band = first; band <= last; band++) {
    const entries = index.bands.get(band);
    if (entries === undefined) {
      index.bands.set(band, [entry]);
    } else {
      entries.push(entry);
    }
  }
}

/** An indexed item whose bounds intersect `bounds`, when one does. */
export function linkIndexFind<T>(index: LinkIndex<T>, bounds: LinkBounds): T | undefined {
  const hit = (entries: readonly { bounds: LinkBounds; item: T }[] | undefined): T | undefined =>
    entries?.find(entry => boundsIntersect(entry.bounds, bounds))?.item;
  const tall = hit(index.tall);
  if (tall !== undefined) {
    return tall;
  }
  const first = Math.floor(bounds.top / BAND);
  const last = Math.floor(bounds.bottom / BAND);
  // A tall query visits the bands that exist rather than every band it spans.
  if (last - first + 1 > index.bands.size) {
    for (const [band, entries] of index.bands) {
      const found = band >= first && band <= last ? hit(entries) : undefined;
      if (found !== undefined) {
        return found;
      }
    }
    return undefined;
  }
  for (let band = first; band <= last; band++) {
    const found = hit(index.bands.get(band));
    if (found !== undefined) {
      return found;
    }
  }
  return undefined;
}

/** Every indexed item whose bounds intersect `bounds`, each once. */
export function linkIndexFindAll<T>(index: LinkIndex<T>, bounds: LinkBounds): T[] {
  const found = new Set<T>();
  const collect = (entries: readonly { bounds: LinkBounds; item: T }[] | undefined): void => {
    for (const entry of entries ?? []) {
      if (boundsIntersect(entry.bounds, bounds)) {
        found.add(entry.item);
      }
    }
  };
  collect(index.tall);
  const first = Math.floor(bounds.top / BAND);
  const last = Math.floor(bounds.bottom / BAND);
  if (last - first + 1 > index.bands.size) {
    for (const [band, entries] of index.bands) {
      if (band >= first && band <= last) {
        collect(entries);
      }
    }
  } else {
    for (let band = first; band <= last; band++) {
      collect(index.bands.get(band));
    }
  }
  return [...found];
}

/**
 * The index of a sheet's links. The index belongs to the array: every change gives the sheet a new array
 * (`WorksheetData._hyperlinks` is `readonly`), except {@link setCellLink}'s append, which adds to the index as well — so
 * it cannot go stale.
 */
const SHEET_LINK_INDEXES = new WeakMap<readonly SheetHyperlink[], LinkIndex<SheetHyperlink>>();

/** The sheet-level link covering `(row, col)`, when one does. Links never overlap, so at most one does. */
export function sheetLinkAt(
  links: readonly SheetHyperlink[] | undefined,
  row: number,
  col: number
): SheetHyperlink | undefined {
  if (links === undefined || links.length === 0) {
    return undefined;
  }
  return linkIndexFind(sheetLinkIndex(links), { top: row, left: col, bottom: row, right: col });
}

/** The sheet-level links intersecting `bounds`, in no particular order. */
export function sheetLinksIn(
  links: readonly SheetHyperlink[] | undefined,
  bounds: LinkBounds
): SheetHyperlink[] {
  if (links === undefined || links.length === 0) {
    return [];
  }
  return linkIndexFindAll(sheetLinkIndex(links), bounds);
}

function sheetLinkIndex(links: readonly SheetHyperlink[]): LinkIndex<SheetHyperlink> {
  let index = SHEET_LINK_INDEXES.get(links);
  if (index === undefined) {
    index = createLinkIndex();
    for (const link of links) {
      linkIndexAdd(index, linkBounds(link.ref), link);
    }
    SHEET_LINK_INDEXES.set(links, index);
  }
  return index;
}

/** The kind of value a cell holds, as {@link carriesLinkOnValue} asks it. */
export type LinkValueKind = "text" | "formula" | "other";

/**
 * Whether a link reads as carried by its cell's value (`{ text, hyperlink }`) rather than as a link beside it.
 *
 * Only a single cell holding text (plain or rich) or an ordinary formula carries one: those are the values the
 * `{ text, hyperlink }` form has always stood for, and reading them as anything else would change what an existing
 * workbook reads back as. A link over anything else, or over a range, stays beside the values, so the value keeps its
 * type — and so does a link to a place inside an external destination (see {@link SheetHyperlink}).
 *
 * This is asked whenever the cell is read (`shownValue` in `core/cell.ts`), so how a link reads never depends on what
 * the cell held when the link was made.
 */
export function carriesLinkOnValue(
  link: Pick<SheetHyperlink, "ref" | "target" | "location">,
  kind: LinkValueKind | undefined
): boolean {
  return (
    kind !== undefined &&
    kind !== "other" &&
    !link.ref.includes(":") &&
    !(link.target !== undefined && link.location !== undefined)
  );
}

/**
 * `link` with `hole` taken out: the rectangles above, below, left and right of it, each a copy of the link. A link
 * `hole` does not touch comes back whole; one it covers comes back as nothing.
 */
export function subtractLink(link: SheetHyperlink, hole: LinkBounds): SheetHyperlink[] {
  const a = linkBounds(link.ref);
  if (!boundsIntersect(a, hole)) {
    return [link];
  }
  const pieces: LinkBounds[] = [];
  if (hole.top > a.top) {
    pieces.push({ top: a.top, left: a.left, bottom: hole.top - 1, right: a.right });
  }
  if (hole.bottom < a.bottom) {
    pieces.push({ top: hole.bottom + 1, left: a.left, bottom: a.bottom, right: a.right });
  }
  const top = Math.max(a.top, hole.top);
  const bottom = Math.min(a.bottom, hole.bottom);
  if (hole.left > a.left) {
    pieces.push({ top, left: a.left, bottom, right: hole.left - 1 });
  }
  if (hole.right < a.right) {
    pieces.push({ top, left: hole.right + 1, bottom, right: a.right });
  }
  return pieces.map(bounds => ({ ...copySheetLink(link), ref: boundsRef(bounds) }));
}

/**
 * Give the single cell `link.ref` names the link `link` — the sheet's own object from then on — replacing the link
 * that covered it: one over that cell alone goes, and one over a range gives the cell up ({@link subtractLink}).
 *
 * The common case, a cell no link covers yet, appends to the sheet's list and to its index in place, so a reader
 * loading many linked cells does not copy the list once per cell.
 */
export function setCellLink(
  holder: { _hyperlinks?: readonly SheetHyperlink[] },
  link: SheetHyperlink
): void {
  const links = holder._hyperlinks;
  const at = linkBounds(link.ref);
  if (links === undefined || links.length === 0) {
    holder._hyperlinks = [link];
    return;
  }
  const over = sheetLinkAt(links, at.top, at.left);
  if (over === undefined) {
    (links as SheetHyperlink[]).push(link);
    const index = SHEET_LINK_INDEXES.get(links);
    if (index !== undefined) {
      linkIndexAdd(index, at, link);
    }
    return;
  }
  holder._hyperlinks = [
    ...links.flatMap(other => (other === over ? subtractLink(other, at) : [other])),
    link
  ];
}

/** A copy of `link` with only the fields it has, so a caller's object never becomes the sheet's. */
export function copySheetLink(link: SheetHyperlink): SheetHyperlink {
  return {
    ref: link.ref,
    ...(link.target === undefined ? {} : { target: link.target }),
    ...(link.location === undefined ? {} : { location: link.location }),
    ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
    ...(link.display === undefined ? {} : { display: link.display })
  };
}
