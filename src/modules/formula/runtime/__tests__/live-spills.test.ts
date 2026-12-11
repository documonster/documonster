import { LiveSpills } from "@formula/runtime/live-spills";
import { describe, expect, it } from "vitest";

describe("LiveSpills", () => {
  it("finds the spill filling a cell, not its master's own cell", () => {
    const spills = new LiveSpills();
    spills.add("S!2:2", "S", 2, 2, 3, 2);
    expect(spills.find("S", 4, 3)).toMatchObject({ masterKey: "S!2:2", top: 2, left: 2 });
    expect(spills.find("S", 2, 2)).toBeUndefined();
    expect(spills.find("S", 5, 2)).toBeUndefined();
    expect(spills.find("T", 3, 2)).toBeUndefined();
    expect(spills.hasSheet("S")).toBe(true);
  });

  it("forgets a spill, and replaces one its master spills again", () => {
    const spills = new LiveSpills();
    spills.add("S!1:1", "S", 1, 1, 4, 1);
    spills.add("S!1:1", "S", 1, 1, 2, 1);
    expect(spills.find("S", 3, 1)).toBeUndefined();
    expect(spills.remove("S!1:1")).toMatchObject({ top: 1, bottom: 2 });
    expect(spills.find("S", 2, 1)).toBeUndefined();
    expect(spills.hasSheet("S")).toBe(false);
  });

  it("lists the spills reaching into an area, each once", () => {
    const spills = new LiveSpills();
    spills.add("a", "S", 1, 1, 3, 3);
    spills.add("b", "S", 10, 2, 1, 1);
    spills.add("c", "T", 1, 1, 1, 1);
    const masters = (top: number, left: number, bottom: number, right: number) =>
      [...spills.overlapping("S", top, left, bottom, right)].map(f => f.masterKey).sort();
    expect(masters(2, 2, 10, 2)).toEqual(["a", "b"]);
    expect(masters(4, 1, 9, 16384)).toEqual([]);
    expect(masters(1, 1, 1048576, 16384)).toEqual(["a", "b"]);
  });
});
