import {
  addToMergeIndex,
  findMergeAt,
  mergeExtent,
  mergeOverlaps,
  mergesMeeting,
  mergesOnRow,
  removeFromMergeIndex,
  sheetMerges,
  trackedEdgeCount
} from "@excel/core/merge-index";
import type { RangeData } from "@excel/core/range";
import { rangeCreate } from "@excel/core/range";
import { describe, expect, it } from "vitest";

function mergesOf(...ranges: string[]): Record<string, RangeData> {
  const merges: Record<string, RangeData> = {};
  for (const range of ranges) {
    const merge = rangeCreate(range);
    merges[range.split(":")[0]] = merge;
  }
  return merges;
}

describe("merge index", () => {
  it("finds the merge covering a slot, its master included", () => {
    // Of two size classes: a small merge, and a tall one filed in buckets of its own height.
    const merges = mergesOf("B2:D3", "A40:A2000");
    expect(findMergeAt(merges, 3, 4)?.key).toBe("B2");
    expect(findMergeAt(merges, 2, 2)?.key).toBe("B2");
    expect(findMergeAt(merges, 1500, 1)?.key).toBe("A40");
    expect(findMergeAt(merges, 4, 2)).toBeUndefined();
    expect(findMergeAt(merges, 1500, 2)).toBeUndefined();
  });

  it("finds every merge a range meets, once each", () => {
    // E5:Z6 is filed under several buckets of its size class; a range across them all names it once.
    const merges = mergesOf("E5:Z6", "A40:A2000", "B2:C3");
    expect(mergesMeeting(merges, rangeCreate("A1:XFD10")).sort()).toEqual(["B2", "E5"]);
    expect(mergesMeeting(merges, rangeCreate("A1000:A1000"))).toEqual(["A40"]);
    expect(mergeOverlaps(merges, rangeCreate("D4:D4"))).toBe(false);
    expect(mergeOverlaps(merges, rangeCreate("Z6:Z9"))).toBe(true);
  });

  it("lists the merges on a row in column order", () => {
    const merges = mergesOf("E5:F6", "A40:A2000", "A5:B5");
    expect(mergesOnRow(merges, 5).map(m => m.left)).toEqual([1, 5]);
    expect(mergesOnRow(merges, 50).map(m => m.left)).toEqual([1]);
    expect(mergesOnRow(merges, 7)).toEqual([]);
  });

  it("keeps the extent current as merges come and go", () => {
    const merges = mergesOf("B2:D3");
    expect(mergeExtent(merges)).toEqual({ bottom: 3, right: 4 });
    merges.F10 = rangeCreate("F10:G12");
    addToMergeIndex(merges, "F10", merges.F10);
    merges.A5 = rangeCreate("A5:A6");
    addToMergeIndex(merges, "A5", merges.A5);
    expect(mergeExtent(merges)).toEqual({ bottom: 12, right: 7 });
    // One inside the extent leaves it as it was; the one at its edge moves it.
    for (const key of ["A5", "F10"]) {
      const removed = merges[key];
      delete merges[key];
      removeFromMergeIndex(merges, key, removed);
      expect(mergeExtent(merges)).toEqual(
        key === "A5" ? { bottom: 12, right: 7 } : { bottom: 3, right: 4 }
      );
    }
    expect(findMergeAt(merges, 11, 6)).toBeUndefined();
  });

  it("keeps no more than it holds, however long merges come and go beside one that stays", () => {
    // The kept merge is the extent throughout, so no removal ever reaches the top of the heap: they were kept for
    // good, one per cycle, and a sheet holding two merges grew without bound.
    const merges: Record<string, RangeData> = {};
    const kept = { top: 5000, left: 900, bottom: 5001, right: 901 } as RangeData;
    merges.AHP5000 = kept;
    addToMergeIndex(merges, "AHP5000", kept);
    for (let cycle = 0; cycle < 20_000; cycle++) {
      const range = {
        top: 1 + (cycle % 400),
        left: 1,
        bottom: 1 + (cycle % 400),
        right: 3
      } as RangeData;
      const key = `A${range.top}`;
      merges[key] = range;
      addToMergeIndex(merges, key, range);
      if (cycle % 3 === 0) {
        expect(mergeExtent(merges)).toEqual({ bottom: 5001, right: 901 });
      }
      delete merges[key];
      removeFromMergeIndex(merges, key, range);
      expect(trackedEdgeCount(merges)).toBeLessThanOrEqual(4 * Object.keys(merges).length);
    }
    expect(mergeExtent(merges)).toEqual({ bottom: 5001, right: 901 });
    delete merges.AHP5000;
    removeFromMergeIndex(merges, "AHP5000", kept);
    expect(trackedEdgeCount(merges)).toBe(0);
    expect(mergeExtent(merges)).toBeUndefined();
  });

  it("keeps the extent exact through any order of additions and removals", () => {
    // One merge per row band, at a pseudo-random width, added and removed in a scrambled order: the extent must always
    // be what measuring every merge says — and cost nothing like that, however the removals fall.
    const merges: Record<string, RangeData> = {};
    mergeExtent(merges);
    let seed = 7;
    const next = (n: number) => (seed = (seed * 1103515245 + 12345) % 2 ** 31) % n;
    for (let step = 0; step < 4000; step++) {
      const row = 1 + next(500) * 3;
      const key = `A${row}`;
      if (merges[key] === undefined) {
        merges[key] = { top: row, left: 1, bottom: row + 1, right: 2 + next(50) } as RangeData;
        addToMergeIndex(merges, key, merges[key]);
      } else {
        const removed = merges[key];
        delete merges[key];
        removeFromMergeIndex(merges, key, removed);
      }
      const all = Object.values(merges);
      expect(trackedEdgeCount(merges)).toBeLessThanOrEqual(4 * all.length);
      expect(mergeExtent(merges)).toEqual(
        all.length === 0
          ? undefined
          : {
              bottom: Math.max(...all.map(m => m.bottom)),
              right: Math.max(...all.map(m => m.right))
            }
      );
    }
    // A removal the index was not told of, or told twice, moves nothing.
    const kept = Object.values(merges)[0]!;
    removeFromMergeIndex(merges, "Z9", kept);
    expect(mergeExtent(merges)?.bottom).toBe(Math.max(...Object.values(merges).map(m => m.bottom)));
  });

  it("answers for no sheet that keeps no merges", () => {
    expect(sheetMerges({})).toBeUndefined();
    expect(sheetMerges({ _merges: {} })).toEqual({});
  });

  it("compares a lookup with the merges near it, however many the sheet has", () => {
    // A merge down each of four thousand columns, and one across each of four thousand rows below them.
    const target: Record<string, RangeData> = {};
    for (let i = 1; i <= 4000; i++) {
      target[`col${i}`] = { top: 1, left: i, bottom: 500_000, right: i } as RangeData;
      target[`row${i}`] = {
        top: 500_000 + i,
        left: 1,
        bottom: 500_000 + i,
        right: 16_384
      } as RangeData;
    }
    // Every candidate a lookup weighs is re-checked against the record, so the reads of it count the comparisons.
    let reads = 0;
    const merges = new Proxy(target, {
      get: (object, key) => {
        reads++;
        return object[key as string];
      }
    });
    findMergeAt(merges, 1, 1);
    reads = 0;
    for (let i = 1; i <= 4000; i++) {
      expect(findMergeAt(merges, 250_000, i)?.key).toBe(`col${i}`);
      expect(findMergeAt(merges, 500_000 + i, 9000)?.key).toBe(`row${i}`);
    }
    expect(reads / 8000).toBeLessThan(16);
    const removed = target.col7;
    delete target.col7;
    removeFromMergeIndex(merges, "col7", removed);
    expect(findMergeAt(merges, 3, 7)).toBeUndefined();
    expect(mergesOnRow(merges, 3)).toHaveLength(3999);
  });
});
