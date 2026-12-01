/**
 * An overlap index over a worksheet's merges, so that adding one does not compare it with every merge already there.
 *
 * Checking each new merge against all existing ones made loading a sheet of n merges O(n²) — a reader replaying
 * 100,000 merges spent minutes in the check. Merges are bucketed by row band; a new range is compared only with the
 * merges sharing a band with it. A merge taller than {@link MAX_BANDS} bands is kept in a short list every lookup
 * checks, so a whole-column merge does not register in thousands of bands.
 *
 * The index belongs to the merges *object*: a sheet whose `_merges` is replaced (a load, a row splice) gets a fresh
 * index built on first use. Additions and removals made through {@link addToMergeIndex} /
 * {@link removeFromMergeIndex} keep it current; every lookup also re-checks a candidate against the object, so a
 * removal the index was not told of cannot report a conflict that is no longer there.
 */
import type { RangeData } from "@excel/core/range";

/** Rows per band. */
const BAND = 32;
/** A merge spanning more bands than this goes in {@link MergeIndex.tall}. */
const MAX_BANDS = 64;

interface MergeIndex {
  readonly bands: Map<number, Map<string, RangeData>>;
  readonly tall: Map<string, RangeData>;
}

type Merges = { [key: string]: RangeData };

const INDEXES = new WeakMap<Merges, MergeIndex>();

function insert(index: MergeIndex, key: string, range: RangeData): void {
  const first = Math.floor(range.top / BAND);
  const last = Math.floor(range.bottom / BAND);
  if (last - first + 1 > MAX_BANDS) {
    index.tall.set(key, range);
    return;
  }
  for (let band = first; band <= last; band++) {
    let entries = index.bands.get(band);
    if (entries === undefined) {
      entries = new Map();
      index.bands.set(band, entries);
    }
    entries.set(key, range);
  }
}

function indexOf(merges: Merges): MergeIndex {
  let index = INDEXES.get(merges);
  if (index === undefined) {
    index = { bands: new Map(), tall: new Map() };
    for (const [key, range] of Object.entries(merges)) {
      insert(index, key, range);
    }
    INDEXES.set(merges, index);
  }
  return index;
}

/** Whether `range` intersects any merge in `merges`. */
export function mergeOverlaps(
  merges: Merges,
  range: RangeData,
  intersects: (a: RangeData, b: RangeData) => boolean
): boolean {
  const index = indexOf(merges);
  const live = (key: string, merge: RangeData) => merges[key] === merge && intersects(merge, range);
  for (const [key, merge] of index.tall) {
    if (live(key, merge)) {
      return true;
    }
  }
  const first = Math.floor(range.top / BAND);
  const last = Math.floor(range.bottom / BAND);
  // A tall query (a whole column) visits the bands that exist rather than every band it spans.
  const bands =
    last - first + 1 > index.bands.size
      ? [...index.bands]
          .filter(([band]) => band >= first && band <= last)
          .map(([, entries]) => entries)
      : bandRange(index, first, last);
  for (const entries of bands) {
    for (const [key, merge] of entries) {
      if (live(key, merge)) {
        return true;
      }
    }
  }
  return false;
}

function* bandRange(
  index: MergeIndex,
  first: number,
  last: number
): Generator<Map<string, RangeData>> {
  for (let band = first; band <= last; band++) {
    const entries = index.bands.get(band);
    if (entries !== undefined) {
      yield entries;
    }
  }
}

/** Record that `merges[key] = range` was set. */
export function addToMergeIndex(merges: Merges, key: string, range: RangeData): void {
  const index = INDEXES.get(merges);
  if (index !== undefined) {
    insert(index, key, range);
  }
}

/** Record that `merges[key]` (which was `range`) was deleted. */
export function removeFromMergeIndex(merges: Merges, key: string, range: RangeData): void {
  const index = INDEXES.get(merges);
  if (index === undefined) {
    return;
  }
  if (index.tall.delete(key)) {
    return;
  }
  const last = Math.floor(range.bottom / BAND);
  for (let band = Math.floor(range.top / BAND); band <= last; band++) {
    index.bands.get(band)?.delete(key);
  }
}
