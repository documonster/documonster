/** The columns of a sheet, XFD being the last. */
const SHEET_COLUMNS = 16_384;

/**
 * A sheet's column ranges (`<col>` in XLSX, `BrtColInfo` in XLSB) as Excel applies them: in the order the file lists
 * them, each one overwriting the columns it covers, so where two ranges share a column the later one describes it.
 *
 * The result covers each column at most once, in column order, a range split where a later one overwrote part of it.
 * The input is not sorted by `min` first, because Excel goes by the order of the elements: `B:C` hidden followed by
 * `A:D` visible shows B and C.
 *
 * Worked out over the ranges' boundaries rather than column by column, so the cost follows the number of ranges and
 * not their widths: a file's `max` is whatever it says, and ten thousand ranges over every column were 164 million
 * steps. The ranges are taken last first, each claiming the stretches no later one has — a stretch claimed is skipped
 * from then on (`nextFree`), so each is visited once.
 *
 * Columns are a sheet's, 1 to 16,384: what a range claims outside them is not a column, and is dropped. Kept, a `max`
 * of a thousand million made every consumer that walks the columns one by one walk them all.
 */
export function resolveColumnRanges<T extends { readonly min: number; readonly max: number }>(
  ranges: readonly T[]
): T[] {
  // The columns each range has on the sheet: from 1, to XFD.
  const valid = ranges
    .map((range, index) => ({
      index,
      min: Math.max(1, range.min),
      max: Math.min(SHEET_COLUMNS, range.max)
    }))
    .filter(({ min, max }) => Number.isFinite(min) && Number.isFinite(max) && max >= min);
  // The stretches between consecutive boundaries: stretch `i` is columns `bounds[i]` to `bounds[i + 1] - 1`.
  const bounds = [...new Set(valid.flatMap(({ min, max }) => [min, max + 1]))].sort(
    (a, b) => a - b
  );
  const position = new Map(bounds.map((bound, at) => [bound, at]));
  const owner: (number | undefined)[] = Array.from({ length: Math.max(0, bounds.length - 1) });
  // The first unclaimed stretch at or after each one, path-compressed as stretches are claimed.
  const next = Array.from({ length: bounds.length }, (_, at) => at);
  const nextFree = (at: number): number => {
    let root = at;
    while (next[root] !== root) {
      root = next[root]!;
    }
    while (next[at] !== root) {
      const following = next[at]!;
      next[at] = root;
      at = following;
    }
    return root;
  };
  for (let item = valid.length - 1; item >= 0; item--) {
    const { index, min, max } = valid[item]!;
    const end = position.get(max + 1)!;
    for (let at = nextFree(position.get(min)!); at < end; at = nextFree(at)) {
      owner[at] = index;
      next[at] = at + 1;
    }
  }
  const resolved: T[] = [];
  for (let at = 0; at < owner.length;) {
    const index = owner[at];
    let last = at;
    while (last + 1 < owner.length && owner[last + 1] === index) {
      last++;
    }
    if (index !== undefined) {
      const range = ranges[index]!;
      const min = bounds[at]!;
      const max = bounds[last + 1]! - 1;
      resolved.push(range.min === min && range.max === max ? range : { ...range, min, max });
    }
    at = last + 1;
  }
  return resolved;
}
