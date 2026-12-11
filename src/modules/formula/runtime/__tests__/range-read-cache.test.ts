import { RangeReadCache } from "@formula/runtime/range-read-cache";
import { rvArray, rvNumber } from "@formula/runtime/values";
import { describe, expect, it } from "vitest";

const array = rvArray([[rvNumber(1)], [rvNumber(2)]]);

/** A cache that holds a read of S!B2:C5, made at the cache's current stamp. */
function keeping(): RangeReadCache {
  const cache = new RangeReadCache();
  for (let i = 0; i < 2; i++) {
    cache.offer("S!2:2:5:3", array, cache.stamp(), "S", 2, 2, 5, 3);
  }
  return cache;
}

describe("RangeReadCache", () => {
  it("forgets old changes, still seeing those a kept read needs", () => {
    const cache = keeping();
    cache.noteCell("S", 3, 3);
    // Every other row, so that the changes stay apart.
    for (let i = 0; i < 150_000; i++) {
      cache.noteCell("S", 100 + 2 * i, 9);
    }
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
    const kept = keeping();
    for (let i = 0; i < 150_000; i++) {
      kept.noteCell("S", 100 + 2 * i, 9);
    }
    expect(kept.get("S!2:2:5:3")).toBe(array);
  });

  it("keeps a read of a row when the next row changes", () => {
    const cache = new RangeReadCache();
    cache.noteCell("S", 1, 1);
    for (let i = 0; i < 2; i++) {
      cache.offer("S!1:1:1:1", array, cache.stamp(), "S", 1, 1, 1, 1);
    }
    cache.noteCell("S", 2, 1);
    expect(cache.get("S!1:1:1:1")).toBe(array);
    cache.noteCell("S", 1, 1);
    expect(cache.get("S!1:1:1:1")).toBeUndefined();
  });

  it("records a column changed row by row as one change", () => {
    const cache = keeping();
    for (let row = 6; row <= 200_000; row++) {
      cache.noteCell("S", row, 3);
    }
    expect(cache.get("S!2:2:5:3")).toBe(array);
    cache.noteCell("S", 5, 3);
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
  });

  it("keeps a range from its second read on", () => {
    const cache = new RangeReadCache();
    cache.offer("S!2:2:5:3", array, cache.stamp(), "S", 2, 2, 5, 3);
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
    cache.offer("S!2:2:5:3", array, cache.stamp(), "S", 2, 2, 5, 3);
    expect(cache.get("S!2:2:5:3")).toBe(array);
  });

  it("stops handing out a read once a value inside it changes", () => {
    const inside = keeping();
    inside.noteCell("S", 5, 3);
    expect(inside.get("S!2:2:5:3")).toBeUndefined();
    const overlapping = keeping();
    overlapping.noteArea("S", 4, 1, 9, 2);
    expect(overlapping.get("S!2:2:5:3")).toBeUndefined();
  });

  it("goes on handing it out after changes outside it", () => {
    const cache = keeping();
    cache.noteCell("S", 6, 3);
    cache.noteCell("S", 2, 4);
    cache.noteCell("T", 3, 3);
    cache.noteArea("S", 1, 1, 1, 9);
    expect(cache.get("S!2:2:5:3")).toBe(array);
  });

  it("does not trust a read past a change made while it was being read", () => {
    const cache = new RangeReadCache();
    cache.offer("S!2:2:5:3", array, cache.stamp(), "S", 2, 2, 5, 3);
    const stamp = cache.stamp();
    cache.noteCell("S", 3, 2);
    cache.offer("S!2:2:5:3", array, stamp, "S", 2, 2, 5, 3);
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
  });

  it("drops everything on a change it cannot place", () => {
    const cache = keeping();
    const stamp = cache.stamp();
    cache.flush();
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
    cache.offer("S!2:2:5:3", array, stamp, "S", 2, 2, 5, 3);
    expect(cache.get("S!2:2:5:3")).toBeUndefined();
  });
});
