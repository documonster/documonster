import type { DataValidationRule } from "@excel/types";
import { colCache } from "@excel/utils/col-cache";
import { slideFormula } from "@excel/utils/shared-formula";
import { deepEqual } from "@utils/object";

/**
 * Where a data validation's relative references are measured from, and how to move them.
 *
 * A file states a validation once for a whole `sqref`, its relative references measured from the top-left of the
 * bounding box of every range in it (`BrtDVal` in XLSB, `<dataValidation>` in XLSX).
 * The model keys a rule by each range on its own, so a rule in the model is relative to *its key's* top-left. Reading
 * `B2:B4 D6:D8` as two entries that both kept the formula stated for `B2` made `D6:D8` validate against the cells
 * beside `B2`; each entry has to be slid to its own corner on read, and back to the shared one on write.
 */

/**
 * The top-left cell, as an address, of the bounding box of `references` (`A1` or `A1:B2` each), or `undefined` when
 * one of them is not a cell or range.
 */
export function validationAnchor(references: readonly string[]): string | undefined {
  let row = Infinity;
  let col = Infinity;
  for (const reference of references) {
    for (const end of reference.replace(/\$/g, "").split(":")) {
      const m = /^([A-Za-z]{1,3})([1-9]\d*)$/.exec(end);
      if (m === null) {
        return undefined;
      }
      const column = colCache.decodeCol(m[1].toUpperCase());
      if (!(column >= 1 && column <= 16384) || Number(m[2]) > 1048576) {
        return undefined;
      }
      row = Math.min(row, Number(m[2]));
      col = Math.min(col, column);
    }
  }
  return row === Infinity ? undefined : colCache.encodeAddress(row, col);
}

/**
 * `rule` with its formulae moved from `from` to `to`, or `undefined` when a reference would leave the sheet.
 *
 * Returns `rule` itself when nothing moves, so a rule with no relative reference stays the one object it was.
 */
export function slideValidation<T extends DataValidationRule>(
  rule: T,
  from: string,
  to: string
): T | undefined {
  const formulae = (rule as { formulae?: unknown[] }).formulae;
  if (from === to || !Array.isArray(formulae)) {
    return rule;
  }
  let changed = false;
  const slid: unknown[] = [];
  for (const formula of formulae) {
    if (typeof formula !== "string") {
      slid.push(formula);
      continue;
    }
    const moved = slideFormula(formula, from, to);
    if (moved.includes("#REF!") && !formula.includes("#REF!")) {
      return undefined;
    }
    changed ||= moved !== formula;
    slid.push(moved);
  }
  return changed ? ({ ...rule, formulae: slid } as T) : rule;
}

/** Whether `a` at `anchorA` and `b` at `anchorB` are the same validation, once both are measured from `anchorA`. */
export function isSameValidation(
  a: DataValidationRule,
  anchorA: string,
  b: DataValidationRule,
  anchorB: string
): boolean {
  const moved = slideValidation(b, anchorB, anchorA);
  return moved !== undefined && deepEqual(a, moved);
}

/**
 * Validations that are one rule, merged into one entry over all their ranges.
 *
 * Each input's formulae are relative to the top-left of its own `ranges`; each output's are relative to the top-left
 * of its merged `ranges`, which is what a writer states for an `sqref`. Inputs are merged in order and only when the
 * result is exact — a rule that would need a reference moved off the sheet stays on its own.
 */
export function mergeValidations<T extends DataValidationRule>(
  entries: readonly { readonly ranges: readonly string[]; readonly rule: T }[]
): { ranges: string[]; rule: T }[] {
  const groups: { ranges: string[]; rule: T; anchor: string }[] = [];
  for (const entry of entries) {
    const anchor = validationAnchor(entry.ranges);
    if (anchor === undefined) {
      groups.push({ ranges: [...entry.ranges], rule: entry.rule, anchor: "" });
      continue;
    }
    let joined = false;
    for (const group of groups) {
      if (group.anchor === "") {
        continue;
      }
      const merged = validationAnchor([group.anchor, anchor])!;
      const groupRule = slideValidation(group.rule, group.anchor, merged);
      const entryRule = slideValidation(entry.rule, anchor, merged);
      if (groupRule === undefined || entryRule === undefined) {
        continue;
      }
      if (deepEqual(groupRule, entryRule)) {
        group.ranges.push(...entry.ranges);
        group.rule = groupRule;
        group.anchor = merged;
        joined = true;
        break;
      }
    }
    if (!joined) {
      groups.push({ ranges: [...entry.ranges], rule: entry.rule, anchor });
    }
  }
  return groups.map(({ ranges, rule }) => ({ ranges, rule }));
}

/** A worksheet's validations as the model keys them: a cell address, or `range:` and an `sqref`, to its rule. */
export type ValidationModel = Readonly<Record<string, DataValidationRule | undefined>>;

/**
 * A worksheet's validations as a file states them: one entry per distinct rule, over every range it covers, its
 * formulae relative to the top-left of those ranges.
 *
 * The model keys a rule by each cell it was added to, so a rule added row by row is a thousand entries. Neighbouring
 * cells that are one rule are joined into rectangles first — down, then across — and the rectangles, with the ranges
 * the model already holds, are then merged by rule. Every writer states its validations from this: the XLSX writer
 * alone used to join the cells, and the XLSB and XLS writers wrote a thousand single-cell ranges into one record,
 * which an `.xls` record cannot hold.
 */
export function groupValidations(
  model: ValidationModel | undefined
): { ranges: string[]; rule: DataValidationRule }[] {
  if (!model) {
    return [];
  }
  const entries: { ranges: string[]; rule: DataValidationRule }[] = [];
  const cells: Record<string, DataValidationRule> = {};
  for (const [key, value] of Object.entries(model)) {
    // The model is sparse: a removed validation leaves its key with no rule.
    if (value === undefined || value === null || typeof value !== "object") {
      continue;
    }
    if (key.startsWith("range:")) {
      // A key may name several ranges, space-separated as an `sqref` does (`range:B2:B4 D6:D8`), each one a range of
      // the same rule.
      const { sqref: _sqref, ...rule } = value as DataValidationRule & { sqref?: string };
      entries.push({
        ranges: key
          .slice("range:".length)
          .split(/\s+/)
          .filter(range => range !== ""),
        rule: rule as DataValidationRule
      });
    } else {
      cells[key] = value;
    }
  }
  entries.push(...joinCells(cells));
  return mergeValidations(entries);
}

/** Single-cell entries joined into the largest rectangles of one rule, scanning down and then across. */
function joinCells(
  cells: Record<string, DataValidationRule>
): { ranges: string[]; rule: DataValidationRule }[] {
  const list = Object.keys(cells).sort((a, b) => colCache.compareAddress(a, b));
  const marked = new Set<string>();
  const sameAt = (rule: DataValidationRule, address: string, other: string): boolean => {
    const candidate = cells[other];
    return (
      candidate !== undefined &&
      !marked.has(other) &&
      isSameValidation(rule, address, candidate, other)
    );
  };
  const joined: { ranges: string[]; rule: DataValidationRule }[] = [];
  for (const address of list) {
    if (marked.has(address)) {
      continue;
    }
    const rule = cells[address]!;
    const decoded = colCache.decodeEx(address) as {
      row: number;
      col: number;
      dimensions?: string;
    };
    // A key that is itself a range without the `range:` prefix is written as it is.
    if (decoded.dimensions !== undefined) {
      marked.add(address);
      joined.push({ ranges: [address], rule });
      continue;
    }
    let height = 1;
    while (sameAt(rule, address, colCache.encodeAddress(decoded.row + height, decoded.col))) {
      height++;
    }
    let width = 1;
    const columnMatches = (col: number): boolean => {
      for (let offset = 0; offset < height; offset++) {
        if (!sameAt(rule, address, colCache.encodeAddress(decoded.row + offset, col))) {
          return false;
        }
      }
      return true;
    };
    while (columnMatches(decoded.col + width)) {
      width++;
    }
    for (let row = 0; row < height; row++) {
      for (let col = 0; col < width; col++) {
        marked.add(colCache.encodeAddress(decoded.row + row, decoded.col + col));
      }
    }
    joined.push({
      ranges: [
        height > 1 || width > 1
          ? `${address}:${colCache.encodeAddress(decoded.row + height - 1, decoded.col + width - 1)}`
          : address
      ],
      rule
    });
  }
  return joined;
}

/**
 * One file entry split into entries of at most `size` ranges each, every one's formulae moved to its own ranges'
 * top-left — or `undefined` when a part's formula would leave the sheet.
 *
 * For a container whose record cannot hold every range of a rule: two records stating one rule over two halves of its
 * ranges are the same validation.
 */
export function splitValidation<T extends DataValidationRule>(
  entry: { readonly ranges: readonly string[]; readonly rule: T },
  size: number
): { ranges: string[]; rule: T }[] | undefined {
  if (entry.ranges.length <= size) {
    return [{ ranges: [...entry.ranges], rule: entry.rule }];
  }
  const anchor = validationAnchor(entry.ranges);
  if (anchor === undefined) {
    return undefined;
  }
  const parts: { ranges: string[]; rule: T }[] = [];
  for (let start = 0; start < entry.ranges.length; start += size) {
    const ranges = entry.ranges.slice(start, start + size);
    const corner = validationAnchor(ranges);
    const rule = corner === undefined ? undefined : slideValidation(entry.rule, anchor, corner);
    if (rule === undefined) {
      return undefined;
    }
    parts.push({ ranges, rule });
  }
  return parts;
}
