/**
 * An overlap index over a worksheet's merges, so that adding one does not compare it with every merge already there.
 *
 * Checking each new merge against all existing ones made loading a sheet of n merges O(n²) — a reader replaying
 * 100,000 merges spent minutes in the check. Merges are filed by size class in a grid whose side fits the class
 * ({@link SizeClass}), so a merge registers in at most four buckets whatever its size, and a lookup reads one bucket
 * per class present. Banding by rows alone kept every tall merge in a list each lookup scanned, so with a merge down
 * each of four thousand columns every check and every read of a covered slot compared against all of them.
 *
 * The index belongs to the merges *object*: a sheet whose `_merges` is replaced (a load, a row splice) gets a fresh
 * index built on first use. Additions and removals made through {@link addToMergeIndex} /
 * {@link removeFromMergeIndex} keep it current; every lookup also re-checks a candidate against the object, so a
 * removal the index was not told of cannot report a conflict that is no longer there.
 *
 * It also answers which merges a range meets ({@link mergesMeeting}), which merge covers a slot ({@link findMergeAt}), which merges reach a row ({@link mergesOnRow}) and
 * how far they reach ({@link mergeExtent}): a covered slot holds no cell unless it has something of its own (see
 * `findMergeMaster` in `core/worksheet-core`), so a reader asks the merges about it, and every cell made asks too.
 */
import type { RangeData } from "@excel/core/range";
import { rangeIntersects } from "@excel/core/range";

/**
 * The smallest bucket side, as a power of two: a bucket of 8 × 8 slots meets few enough merges to scan, and a merge of
 * a few cells registers in no more Maps than one of a few hundred.
 */
const MIN_SHIFT = 3;

type Bucket = Map<string, RangeData>;

/**
 * The merges of one size class: at most `2^rowShift` rows tall and `2^colShift` columns wide, and — above the smallest
 * class — more than half that in each. Each is filed under every bucket of that side it touches, which is at most two
 * per axis; and since merges do not overlap, the ones touching one bucket number at most a few dozen, however many the
 * sheet has.
 */
interface SizeClass {
  readonly rowShift: number;
  readonly colShift: number;
  /** Row bucket → column bucket → the merges touching that bucket. */
  readonly rows: Map<number, Map<number, Bucket>>;
}

/**
 * The largest of a multiset of numbers as they are added and removed: a max-heap, with a removal applied once the
 * number reaches the top. Appending a row asks how far the merges reach, and an edit that takes the bottom merge off
 * and puts it back (`Row.spliceCells` on the row just appended) made every such question re-measure all of them:
 * 40,000 rows took over three minutes on a streaming writer. Unmerging a sheet from the bottom up between writes was
 * quadratic the same way.
 *
 * A removal below the top stays in the heap until it surfaces, which it need never do while a larger number stays:
 * merging and unmerging in place beside one merge that is kept grew the heap with every cycle. So once the removals
 * waiting outnumber the numbers still held, the heap is rebuilt from those alone — linear work, paid for by as many
 * removals, so it stays at most twice what it holds.
 */
interface MaxTracker {
  readonly heap: number[];
  /** How many of each number have been removed but are still in {@link heap}. */
  readonly removed: Map<number, number>;
  /** The sum of {@link removed}'s counts. */
  pending: number;
}

function createTracker(): MaxTracker {
  return { heap: [], removed: new Map(), pending: 0 };
}

/** Let `heap[i]` sink below every child larger than it. */
function siftDown(heap: number[], i: number): void {
  const value = heap[i]!;
  for (;;) {
    let child = 2 * i + 1;
    if (child >= heap.length) {
      break;
    }
    if (child + 1 < heap.length && heap[child + 1]! > heap[child]!) {
      child++;
    }
    if (heap[child]! <= value) {
      break;
    }
    heap[i] = heap[child]!;
    i = child;
  }
  heap[i] = value;
}

function trackerAdd(tracker: MaxTracker, value: number): void {
  const heap = tracker.heap;
  let i = heap.push(value) - 1;
  while (i > 0) {
    const parent = (i - 1) >> 1;
    if (heap[parent]! >= value) {
      break;
    }
    heap[i] = heap[parent]!;
    i = parent;
  }
  heap[i] = value;
}

/** Take one `value` out; the caller removes only a number it added and has not removed since. */
function trackerRemove(tracker: MaxTracker, value: number): void {
  const { heap, removed } = tracker;
  removed.set(value, (removed.get(value) ?? 0) + 1);
  tracker.pending++;
  if (tracker.pending * 2 <= heap.length) {
    return;
  }
  let kept = 0;
  for (const v of heap) {
    const count = removed.get(v);
    if (count === undefined) {
      heap[kept++] = v;
    } else if (count === 1) {
      removed.delete(v);
    } else {
      removed.set(v, count - 1);
    }
  }
  heap.length = kept;
  tracker.pending = 0;
  for (let i = (kept >> 1) - 1; i >= 0; i--) {
    siftDown(heap, i);
  }
}

function trackerMax(tracker: MaxTracker): number | undefined {
  const { heap, removed } = tracker;
  while (heap.length > 0) {
    const top = heap[0]!;
    const count = removed.get(top);
    if (count === undefined) {
      return top;
    }
    if (count === 1) {
      removed.delete(top);
    } else {
      removed.set(top, count - 1);
    }
    tracker.pending--;
    const last = heap.pop()!;
    if (heap.length > 0) {
      heap[0] = last;
      siftDown(heap, 0);
    }
  }
  return undefined;
}

interface MergeIndex {
  /** Keyed by `rowShift * 32 + colShift`; only the classes some merge is in. */
  readonly classes: Map<number, SizeClass>;
  /** The bottom row and the right column of every merge, for {@link mergeExtent}. */
  readonly bottoms: MaxTracker;
  readonly rights: MaxTracker;
  /** {@link mergeExtent}'s last answer, until a merge is added or removed. */
  extent?: MergeExtent | null;
}

/** The last row and column, 1-based, that any of a sheet's merges reaches. */
export interface MergeExtent {
  readonly bottom: number;
  readonly right: number;
}

type Merges = { [key: string]: RangeData };

/**
 * A sheet's merges keyed by master address — what answers for a covered slot the sheet holds no cell for — or
 * `undefined` for a sheet that keeps none, as a streaming reader's does. A streaming writer keeps them as a worksheet
 * does.
 */
export function sheetMerges(ws: unknown): Merges | undefined {
  return (ws as { _merges?: Merges } | undefined)?._merges ?? undefined;
}

/** Whether `(row, col)`, a slot of `merge`, is its master — the one slot of a merge that is not covered. */
export function isMasterSlot(merge: RangeData, row: number, col: number): boolean {
  return row === merge.top && col === merge.left;
}

/**
 * The rows, as `[first, last]`, in which `merge` covers a slot besides its master — in column `col`, one of its own,
 * when given — or `undefined` when it covers none there.
 */
export function coveredRowsOf(merge: RangeData, col?: number): [number, number] | undefined {
  const besideMaster = col === undefined ? merge.right > merge.left : col > merge.left;
  const first = besideMaster ? merge.top : merge.top + 1;
  return first <= merge.bottom ? [first, merge.bottom] : undefined;
}

const INDEXES = new WeakMap<Merges, MergeIndex>();

/** The smallest shift whose side, `2^shift`, holds `span` slots. */
function shiftFor(span: number): number {
  return Math.max(MIN_SHIFT, span <= 1 ? 0 : 32 - Math.clz32(span - 1));
}

/** The buckets of `cls` that `range` touches, as `[row bucket, column bucket]` pairs. */
function bucketsOf(cls: SizeClass, range: RangeData): [number, number][] {
  const buckets: [number, number][] = [];
  const lastRow = (range.bottom - 1) >> cls.rowShift;
  const lastCol = (range.right - 1) >> cls.colShift;
  for (let rb = (range.top - 1) >> cls.rowShift; rb <= lastRow; rb++) {
    for (let cb = (range.left - 1) >> cls.colShift; cb <= lastCol; cb++) {
      buckets.push([rb, cb]);
    }
  }
  return buckets;
}

function insert(index: MergeIndex, key: string, range: RangeData): void {
  index.extent = undefined;
  trackerAdd(index.bottoms, range.bottom);
  trackerAdd(index.rights, range.right);
  const rowShift = shiftFor(range.bottom - range.top + 1);
  const colShift = shiftFor(range.right - range.left + 1);
  const id = rowShift * 32 + colShift;
  let cls = index.classes.get(id);
  if (cls === undefined) {
    cls = { rowShift, colShift, rows: new Map() };
    index.classes.set(id, cls);
  }
  for (const [rb, cb] of bucketsOf(cls, range)) {
    let cols = cls.rows.get(rb);
    if (cols === undefined) {
      cols = new Map();
      cls.rows.set(rb, cols);
    }
    let bucket = cols.get(cb);
    if (bucket === undefined) {
      bucket = new Map();
      cols.set(cb, bucket);
    }
    bucket.set(key, range);
  }
}

function indexOf(merges: Merges): MergeIndex {
  let index = INDEXES.get(merges);
  if (index === undefined) {
    index = { classes: new Map(), bottoms: createTracker(), rights: createTracker() };
    for (const [key, range] of Object.entries(merges)) {
      insert(index, key, range);
    }
    INDEXES.set(merges, index);
  }
  return index;
}

/**
 * The entries of `map` keyed from `first` to `last`: looked up one by one, or — when the span is wider than the map
 * holds (a query over a whole column) — read off the map, so the cost is the smaller of the two.
 */
function* keyedBetween<T>(map: Map<number, T>, first: number, last: number): Generator<T> {
  if (last - first + 1 > map.size) {
    for (const [k, value] of map) {
      if (k >= first && k <= last) {
        yield value;
      }
    }
    return;
  }
  for (let k = first; k <= last; k++) {
    const value = map.get(k);
    if (value !== undefined) {
      yield value;
    }
  }
}

/** Every bucket that could hold a merge meeting `range`, one size class after another. */
function* bucketsMeeting(index: MergeIndex, range: RangeData): Generator<Bucket> {
  for (const cls of index.classes.values()) {
    const rows = keyedBetween(
      cls.rows,
      (range.top - 1) >> cls.rowShift,
      (range.bottom - 1) >> cls.rowShift
    );
    for (const cols of rows) {
      yield* keyedBetween(
        cols,
        (range.left - 1) >> cls.colShift,
        (range.right - 1) >> cls.colShift
      );
    }
  }
}

/** The merges in `merges` that `range` intersects, each with its key, found from the merges near it; a merge may recur. */
function* meeting(
  merges: Merges,
  range: RangeData
): Generator<{ readonly key: string; readonly range: RangeData }> {
  for (const bucket of bucketsMeeting(indexOf(merges), range)) {
    for (const [key, merge] of bucket) {
      if (merges[key] === merge && rangeIntersects(merge, range)) {
        yield { key, range: merge };
      }
    }
  }
}

/** The keys of the merges in `merges` that `range` intersects. */
export function mergesMeeting(merges: Merges, range: RangeData): string[] {
  return [...new Set(Array.from(meeting(merges, range), found => found.key))];
}

/** Whether `range` intersects any merge in `merges`. */
export function mergeOverlaps(merges: Merges, range: RangeData): boolean {
  return !meeting(merges, range).next().done;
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
  const id = shiftFor(range.bottom - range.top + 1) * 32 + shiftFor(range.right - range.left + 1);
  const cls = index.classes.get(id);
  if (cls === undefined) {
    return;
  }
  let found = false;
  for (const [rb, cb] of bucketsOf(cls, range)) {
    const cols = cls.rows.get(rb);
    const bucket = cols?.get(cb);
    if (bucket?.get(key) !== range) {
      continue;
    }
    found = true;
    bucket.delete(key);
    if (bucket.size === 0) {
      cols!.delete(cb);
      if (cols!.size === 0) {
        cls.rows.delete(rb);
      }
    }
  }
  if (cls.rows.size === 0) {
    index.classes.delete(id);
  }
  // Only a merge the index holds leaves the extent: removing one it does not would take another's place in it.
  if (found) {
    index.extent = undefined;
    trackerRemove(index.bottoms, range.bottom);
    trackerRemove(index.rights, range.right);
  }
}

/** The merge in `merges` that covers row `row`, column `col` (1-based), with its key — or `undefined`. */
export function findMergeAt(
  merges: Merges,
  row: number,
  col: number
): { readonly key: string; readonly range: RangeData } | undefined {
  for (const cls of indexOf(merges).classes.values()) {
    const bucket = cls.rows.get((row - 1) >> cls.rowShift)?.get((col - 1) >> cls.colShift);
    if (bucket === undefined) {
      continue;
    }
    for (const [key, merge] of bucket) {
      if (
        merges[key] === merge &&
        merge.top <= row &&
        merge.bottom >= row &&
        merge.left <= col &&
        merge.right >= col
      ) {
        return { key, range: merge };
      }
    }
  }
  return undefined;
}

/** The merges in `merges` that reach row `row`, ordered by their first column. */
export function mergesOnRow(merges: Merges, row: number): RangeData[] {
  const found = new Set<RangeData>();
  for (const cls of indexOf(merges).classes.values()) {
    cls.rows.get((row - 1) >> cls.rowShift)?.forEach(bucket =>
      bucket.forEach((merge, key) => {
        if (merges[key] === merge && merge.top <= row && merge.bottom >= row) {
          found.add(merge);
        }
      })
    );
  }
  return [...found].sort((a, b) => a.left - b.left);
}

/**
 * How many edges the index of `merges` keeps for {@link mergeExtent}, removed ones still waiting included: never more
 * than four per merge it holds. For a test of that bound.
 */
export function trackedEdgeCount(merges: Merges): number {
  const index = INDEXES.get(merges);
  return index === undefined ? 0 : index.bottoms.heap.length + index.rights.heap.length;
}

/** The last row and column any merge in `merges` reaches, or `undefined` when there are none. */
export function mergeExtent(merges: Merges): MergeExtent | undefined {
  const index = indexOf(merges);
  if (index.extent === undefined) {
    const bottom = trackerMax(index.bottoms);
    index.extent = bottom === undefined ? null : { bottom, right: trackerMax(index.rights)! };
  }
  return index.extent ?? undefined;
}
