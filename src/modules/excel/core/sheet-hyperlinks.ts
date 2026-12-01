/**
 * A worksheet's hyperlinks — see `core/hyperlink.ts` for the model.
 *
 * Every link is a {@link SheetHyperlink} in `ws._hyperlinks`, and nothing else holds one: a cell stores its plain value,
 * and the `{ text, hyperlink }` form a text or ordinary-formula cell reads as is built when it is read (`shownValue` in
 * `core/cell.ts`). So a value change needs nothing here — a link is an annotation, and setting a plain value on a linked
 * cell leaves it linked, as typing over a linked cell does in Excel; a value that brings a link of its own replaces the
 * cell's (`setCellLink`), and a link over a range gives that cell up. `Hyperlink.remove` is how a link goes.
 *
 * **The invariant:** a cell is covered by at most one link, and links never overlap. An edit that moves cells moves the
 * links itself (a splice, a duplicate, a table's relayout) and {@link settleHyperlinks} splits whatever came to
 * overlap.
 *
 * What a reader sees of a link a cell's value carries is what that value says: no `display`, the destination as one
 * string (see {@link shownLink}).
 */
import type { CellData } from "@excel/core/cell";
import { cellCarriedLink, cellSetValue } from "@excel/core/cell";
import type { LinkBounds, SheetHyperlink } from "@excel/core/hyperlink";
import {
  boundsIntersect,
  boundsRef,
  copySheetLink,
  createLinkIndex,
  linkBounds,
  linkFromDestination,
  linkDestination,
  linkIndexAdd,
  linkIndexFindAll,
  setCellLink,
  sheetLinkAt,
  subtractLink
} from "@excel/core/hyperlink";
import type { WorksheetData } from "@excel/core/worksheet-core";
import type { CellValueInput } from "@excel/types";

/** The existing cell at the one-based `(row, col)`, creating nothing. */
function cellAt(ws: WorksheetData, row: number, col: number): CellData | undefined {
  return ws._rows[row - 1]?.cells[col - 1];
}

function setLinks(ws: WorksheetData, links: readonly SheetHyperlink[]): void {
  ws._hyperlinks = links.length === 0 ? undefined : links;
}

/** Whether `link` is the one the cell under it reads as carrying on its value. */
function isCarried(ws: WorksheetData, link: SheetHyperlink): boolean {
  if (link.ref.includes(":")) {
    return false;
  }
  const { top, left } = linkBounds(link.ref);
  const cell = cellAt(ws, top, left);
  return cell !== undefined && cellCarriedLink(cell) === link;
}

/**
 * `link` as a reader sees it, a copy: a link a cell's value carries reads as that value states it — the destination
 * as one string, no `display` and no empty tooltip — and any other as the sheet holds it.
 */
function shownLink(ws: WorksheetData, link: SheetHyperlink): SheetHyperlink {
  if (!isCarried(ws, link)) {
    return copySheetLink(link);
  }
  return {
    ref: link.ref,
    ...linkFromDestination(linkDestination(link)),
    ...(link.tooltip === undefined || link.tooltip === "" ? {} : { tooltip: link.tooltip })
  };
}

function isInside(inner: LinkBounds, outer: LinkBounds): boolean {
  return (
    inner.top >= outer.top &&
    inner.bottom <= outer.bottom &&
    inner.left >= outer.left &&
    inner.right <= outer.right
  );
}

/**
 * The links that share a cell with `bounds` but are not wholly inside it — what `Hyperlink.add` refuses to replace,
 * because replacing them would cut another link in two.
 */
export function partlyOverlappingLinks(ws: WorksheetData, ref: string): SheetHyperlink[] {
  const bounds = linkBounds(ref);
  return (ws._hyperlinks ?? []).filter(link => {
    const other = linkBounds(link.ref);
    return boundsIntersect(bounds, other) && !isInside(other, bounds);
  });
}

/**
 * Take the content of the one-based `(row, col)`, which is about to move, off its link: a link over that cell alone is
 * removed from the sheet and returned, for {@link placeCell}. Call it for every source before any write, since a
 * destination is often another move's source.
 */
export function liftCellLink(
  ws: WorksheetData,
  row: number,
  col: number
): SheetHyperlink | undefined {
  const over = sheetLinkAt(ws._hyperlinks, row, col);
  if (over === undefined || over.ref !== boundsRef(cellBounds(row, col))) {
    return undefined;
  }
  setLinks(
    ws,
    ws._hyperlinks!.filter(link => link !== over)
  );
  return over;
}

/**
 * Set `cell` to a moved `value`, which brings `lifted` — what {@link liftCellLink} gave its source — with it, winning
 * the cell from a link over a range it lands in. What the cell held is displaced, so a link its value carried goes.
 */
export function placeCell(
  ws: WorksheetData,
  cell: CellData,
  value: CellValueInput,
  lifted: SheetHyperlink | undefined
): void {
  const displaced = cellCarriedLink(cell);
  if (displaced !== undefined) {
    setLinks(
      ws,
      ws._hyperlinks!.filter(link => link !== displaced)
    );
  }
  cellSetValue(cell, value);
  if (lifted !== undefined) {
    setCellLink(ws, { ...copySheetLink(lifted), ref: cell.address });
  }
}

/**
 * The sheet links with no two overlapping: where they do, the later one in the list — the newer or the moved piece —
 * keeps the cells they share and the earlier is split around it, as {@link subtractLink} does. A list without overlaps
 * is returned as it is.
 */
function withoutOverlaps(links: readonly SheetHyperlink[]): readonly SheetHyperlink[] {
  const kept = createLinkIndex<SheetHyperlink>();
  const result: SheetHyperlink[] = [];
  let changed = false;
  for (let i = links.length - 1; i >= 0; i--) {
    const link = links[i];
    const at = linkBounds(link.ref);
    let pieces: SheetHyperlink[] = [link];
    for (const winner of linkIndexFindAll(kept, at)) {
      changed = true;
      const hole = linkBounds(winner.ref);
      pieces = pieces.flatMap(piece => subtractLink(piece, hole));
    }
    for (const piece of pieces) {
      linkIndexAdd(kept, linkBounds(piece.ref), piece);
      result.push(piece);
    }
  }
  return changed ? result.reverse() : links;
}

/** Restore the invariant after an edit that moved links (a row or column splice, a duplicate, a cell splice). */
export function settleHyperlinks(ws: WorksheetData): void {
  if (ws._hyperlinks !== undefined) {
    setLinks(ws, withoutOverlaps(ws._hyperlinks));
  }
}

/**
 * Attach `link` to the sheet, replacing the links wholly inside it and taking its cells out of any link it partly
 * overlaps. `link.ref` must already be normalised (`normalizeLinkRef`) and is copied, so the caller's object never
 * becomes the sheet's. Returns the link as a reader sees it.
 *
 * `Hyperlink.add` refuses a partial overlap before it gets here; a reader, which has to take a file as it is, has the
 * later link win the cells the two share — so no link is dropped whole, and none overlaps another.
 */
export function attachHyperlink(ws: WorksheetData, link: SheetHyperlink): SheetHyperlink {
  const bounds = linkBounds(link.ref);
  const own = copySheetLink(link);
  setLinks(ws, [...(ws._hyperlinks ?? []).flatMap(other => subtractLink(other, bounds)), own]);
  return shownLink(ws, own);
}

/** Every link on the sheet, as a reader sees it, ordered by its top-left cell. */
export function listHyperlinks(ws: WorksheetData): SheetHyperlink[] {
  const keyed = (ws._hyperlinks ?? []).map(link => ({ link, at: linkBounds(link.ref) }));
  keyed.sort((a, b) => a.at.top - b.at.top || a.at.left - b.at.left);
  return keyed.map(entry => shownLink(ws, entry.link));
}

/** The link whose `ref` is exactly `ref` (normalised), as a reader sees it. */
export function getHyperlink(ws: WorksheetData, ref: string): SheetHyperlink | undefined {
  const link = ws._hyperlinks?.find(other => other.ref === ref);
  return link === undefined ? undefined : shownLink(ws, link);
}

/** The link covering the one-based cell `(row, col)`, as a reader sees it. */
export function findHyperlink(
  ws: WorksheetData,
  row: number,
  col: number
): SheetHyperlink | undefined {
  const link = sheetLinkAt(ws._hyperlinks, row, col);
  return link === undefined ? undefined : shownLink(ws, link);
}

/** Remove the link whose `ref` is exactly `ref` (normalised). Returns whether one was removed. */
export function removeHyperlink(ws: WorksheetData, ref: string): boolean {
  const links = ws._hyperlinks ?? [];
  const kept = links.filter(link => link.ref !== ref);
  if (kept.length === links.length) {
    return false;
  }
  setLinks(ws, kept);
  return true;
}

/** Remove every link on the sheet. */
export function clearHyperlinks(ws: WorksheetData): void {
  ws._hyperlinks = undefined;
}

/**
 * The sheet's links as `WorksheetModel.hyperlinks`, copies: those a cell's value does not carry, since the cell model
 * carries the rest (`cellGetModel`).
 */
export function sheetHyperlinksModel(ws: WorksheetData): SheetHyperlink[] | undefined {
  const links = (ws._hyperlinks ?? []).filter(link => !isCarried(ws, link)).map(copySheetLink);
  return links.length === 0 ? undefined : links;
}

/**
 * Add the sheet-level links of a model, after its cells — whose `{ text, hyperlink }` models have given the sheet their
 * links already (`cellSetModel`). Where two overlap the later wins, as a reader has it, and a cell's own link wins over
 * a model link at the same cell.
 */
export function setSheetHyperlinksModel(
  ws: WorksheetData,
  links: readonly SheetHyperlink[] | undefined
): void {
  const fromModel = (links ?? []).map(link => ({
    ...copySheetLink(link),
    ref: boundsRef(linkBounds(link.ref.replace(/\$/g, "")))
  }));
  setLinks(ws, withoutOverlaps([...fromModel, ...(ws._hyperlinks ?? [])]));
}

/**
 * The sheet links of row `row` for a cell splice of that row (`Row.spliceCells`): `count` cells from column `start`
 * removed and `inserted` put in their place, the cells to the right moving with them. A link within the row moves,
 * shrinks or goes with its cells; an inserted cell takes no link. A link that spans other rows is left where it is, as
 * the splice leaves those rows — and so is the part of the row it covers.
 */
export function spliceRowHyperlinks(
  ws: WorksheetData,
  row: number,
  start: number,
  count: number,
  inserted: number
): void {
  if (ws._hyperlinks === undefined) {
    return;
  }
  const shift = inserted - count;
  const moved = (col: number): number | undefined =>
    col < start ? col : col >= start + count ? col + shift : undefined;
  const kept: SheetHyperlink[] = [];
  const movedLinks = ws._hyperlinks.flatMap(link => {
    const b = linkBounds(link.ref);
    if (b.top !== row || b.bottom !== row) {
      kept.push(link);
      return [];
    }
    const pieces: SheetHyperlink[] = [];
    // The part before the splice and the part after it, each moved as a block: an inserted cell takes no link.
    const before = { left: b.left, right: Math.min(b.right, start - 1) };
    const after = { left: Math.max(b.left, start + count), right: b.right };
    for (const part of [before, after]) {
      if (part.left <= part.right) {
        pieces.push({
          ...copySheetLink(link),
          ref: boundsRef({
            top: row,
            bottom: row,
            left: moved(part.left)!,
            right: moved(part.right)!
          })
        });
      }
    }
    return pieces;
  });
  // The row's links go last, so where one moves onto a link spanning other rows it wins the cells they share and
  // `settleHyperlinks` splits the other around it.
  setLinks(ws, [...kept, ...movedLinks]);
}

/**
 * Take rows `top`–`bottom`, which an overwriting `Row.duplicate` replaces, out of the sheet's links: a link wholly
 * inside them goes, and one spanning other rows too keeps only those — the rows lose their links as they lose their
 * values, whichever shape the link has.
 */
export function dropRowsHyperlinks(ws: WorksheetData, top: number, bottom: number): void {
  if (ws._hyperlinks !== undefined && bottom >= top) {
    const replaced = { top, left: 1, bottom, right: 16384 };
    setLinks(
      ws,
      ws._hyperlinks.flatMap(link => subtractLink(link, replaced))
    );
  }
}

/**
 * Copy `source` — the links within row `row` that cover no other row — to the `count` rows below it, for
 * `Row.duplicate`, whose copies take the row's values and their links with them.
 */
export function copyRowHyperlinks(
  ws: WorksheetData,
  row: number,
  count: number,
  source: readonly SheetHyperlink[]
): void {
  if (source.length === 0) {
    return;
  }
  let links = ws._hyperlinks ?? [];
  for (let i = 1; i <= count; i++) {
    for (const link of source) {
      const b = linkBounds(link.ref);
      links = [
        ...links,
        { ...copySheetLink(link), ref: boundsRef({ ...b, top: row + i, bottom: row + i }) }
      ];
    }
  }
  setLinks(ws, links);
  settleHyperlinks(ws);
}

/** The links the sheet holds wholly within row `row`, for {@link copyRowHyperlinks}. */
export function rowOnlyHyperlinks(ws: WorksheetData, row: number): SheetHyperlink[] {
  return (ws._hyperlinks ?? []).filter(link => {
    const b = linkBounds(link.ref);
    return b.top === row && b.bottom === row;
  });
}

/** The single-cell bounds of `(row, col)`. */
export function cellBounds(row: number, col: number): LinkBounds {
  return { top: row, left: col, bottom: row, right: col };
}
