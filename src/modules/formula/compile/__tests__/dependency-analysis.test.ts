/**
 * Unit tests for the dependency analysis layer.
 *
 * Covers `buildDependencyGraphFromDeps` and `topologicalSort`:
 * - Single-cell and range dependency expansion
 * - Cross-sheet dependency graphs
 * - Topological ordering respects dependencies
 * - Direct and indirect cycles are flagged via Tarjan's SCC
 * - Self-loops are detected
 * - Producer-map remapping (CSE / spill distribution)
 * - What formulas with dynamic references read, added to their dependencies
 */

import type { DynamicReads } from "@formula/compile/dependency-analysis";
import {
  buildDependencyGraphFromDeps,
  topologicalSort
} from "@formula/compile/dependency-analysis";
import { describe, it, expect } from "vitest";

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Build the same cell key that the dependency module emits internally. */
function key(sheet: string, row: number, col: number): string {
  return `${sheet}!${row}:${col}`;
}

interface Cell {
  readonly sheet: string;
  readonly row: number;
  readonly col: number;
}

interface Area {
  readonly sheet: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

interface FormulaDescriptor {
  readonly sheet: string;
  readonly row: number;
  readonly col: number;
  readonly deps?: readonly Cell[];
  readonly areas?: readonly Area[];
}

type CompiledMap = Map<
  string,
  {
    instance: { sheetName: string; row: number; col: number };
    staticDeps: { cells: readonly Cell[]; areas: readonly Area[] };
  }
>;

function buildCompiled(formulas: readonly FormulaDescriptor[]): CompiledMap {
  const map: CompiledMap = new Map();
  for (const f of formulas) {
    const k = key(f.sheet, f.row, f.col);
    map.set(k, {
      instance: { sheetName: f.sheet, row: f.row, col: f.col },
      staticDeps: {
        cells: f.deps ?? [],
        areas: f.areas ?? []
      }
    });
  }
  return map;
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe("dependency-analysis — single-cell dependencies", () => {
  it("records no edge to a cell holding a value, which cannot change during a calculation", () => {
    // B1 = A1. Only B1 is a formula.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);

    const b1 = key("S", 1, 2);
    const a1 = key("S", 1, 1);

    expect(graph.formulaKeys).toEqual([b1]);
    expect(graph.dependsOn.get(b1)).toEqual(new Set());
    expect(graph.dependedBy.has(a1)).toBe(false);
    expect(graph.circularKeys.size).toBe(0);
  });

  it("records a forward edge between two formula cells", () => {
    // A1 = (literal), B1 = A1, C1 = B1
    const compiled = buildCompiled([
      {
        sheet: "S",
        row: 1,
        col: 2,
        deps: [{ sheet: "S", row: 1, col: 1 }]
      },
      {
        sheet: "S",
        row: 1,
        col: 3,
        deps: [{ sheet: "S", row: 1, col: 2 }]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);

    const b1 = key("S", 1, 2);
    const c1 = key("S", 1, 3);

    expect(graph.dependsOn.get(c1)).toEqual(new Set([b1]));
    expect(graph.dependedBy.get(b1)?.has(c1)).toBe(true);
  });

  it("builds no edges for a formula with no dependencies", () => {
    const compiled = buildCompiled([{ sheet: "S", row: 1, col: 1 }]);
    const graph = buildDependencyGraphFromDeps(compiled);

    const a1 = key("S", 1, 1);
    expect(graph.dependsOn.get(a1)?.size ?? 0).toBe(0);
  });
});

describe("dependency-analysis — range dependencies", () => {
  it("depends on every formula inside a range, and on nothing else in it", () => {
    // C1 depends on the range A1:B3; A2 and B3 are formulas, D1 is one outside it.
    const compiled = buildCompiled([
      { sheet: "S", row: 2, col: 1 },
      { sheet: "S", row: 3, col: 2 },
      { sheet: "S", row: 1, col: 4 },
      {
        sheet: "S",
        row: 1,
        col: 3,
        areas: [{ sheet: "S", top: 1, left: 1, bottom: 3, right: 2 }]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);

    const c1 = key("S", 1, 3);
    expect(graph.dependsOn.get(c1)).toEqual(new Set([key("S", 2, 1), key("S", 3, 2)]));
    expect(graph.dependedBy.get(key("S", 2, 1))).toEqual(new Set([c1]));
    expect(graph.dependedBy.get(key("S", 3, 2))).toEqual(new Set([c1]));
  });

  it("finds the formulas of a range by position, however many columns it spans", () => {
    // A whole row 2 and the columns B:XFD, against formulas at B2, Z2 and C9.
    const compiled = buildCompiled([
      { sheet: "S", row: 2, col: 2 },
      { sheet: "S", row: 2, col: 26 },
      { sheet: "S", row: 9, col: 3 },
      {
        sheet: "S",
        row: 20,
        col: 1,
        areas: [{ sheet: "S", top: 2, left: 1, bottom: 2, right: 16384 }]
      },
      {
        sheet: "S",
        row: 21,
        col: 1,
        areas: [{ sheet: "S", top: 1, left: 2, bottom: 1048576, right: 16384 }]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.dependsOn.get(key("S", 20, 1))).toEqual(
      new Set([key("S", 2, 2), key("S", 2, 26)])
    );
    expect(graph.dependsOn.get(key("S", 21, 1))).toEqual(
      new Set([key("S", 2, 2), key("S", 2, 26), key("S", 9, 3)])
    );
  });

  it("uses sparse scanning for a large range and only includes formula cells in-range", () => {
    // Dependent references the whole of column A (rows 1..1_048_576).
    // Only formula cells that actually fall inside the range should be
    // recorded as dependencies.
    const compiled = buildCompiled([
      // Formula cells inside the column:
      { sheet: "S", row: 10, col: 1 },
      { sheet: "S", row: 100, col: 1 },
      // Formula cell outside the column:
      { sheet: "S", row: 5, col: 2 },
      // Dependent formula.
      {
        sheet: "S",
        row: 1,
        col: 5,
        areas: [{ sheet: "S", top: 1, left: 1, bottom: 1_048_576, right: 1 }]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);

    const dep = key("S", 1, 5);
    const deps = graph.dependsOn.get(dep)!;
    expect(deps.has(key("S", 10, 1))).toBe(true);
    expect(deps.has(key("S", 100, 1))).toBe(true);
    expect(deps.has(key("S", 5, 2))).toBe(false);
  });

  it("tracks cross-sheet range dependencies", () => {
    const compiled = buildCompiled([
      { sheet: "S2", row: 1, col: 2 },
      { sheet: "S1", row: 1, col: 2 },
      {
        sheet: "S1",
        row: 1,
        col: 1,
        areas: [{ sheet: "S2", top: 1, left: 1, bottom: 1, right: 2 }]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.dependsOn.get(key("S1", 1, 1))).toEqual(new Set([key("S2", 1, 2)]));
  });
});

describe("dependency-analysis — topological sort", () => {
  it("orders a simple chain A → B → C", () => {
    // A1 independent, B1 = A1, C1 = B1
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1 },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] },
      { sheet: "S", row: 1, col: 3, deps: [{ sheet: "S", row: 1, col: 2 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    const order = topologicalSort(graph);

    const a = order.indexOf(key("S", 1, 1));
    const b = order.indexOf(key("S", 1, 2));
    const c = order.indexOf(key("S", 1, 3));
    expect(a).toBeLessThan(b);
    expect(b).toBeLessThan(c);
    expect(order).toHaveLength(3);
  });

  it("orders a diamond so both mid nodes precede the sink", () => {
    // A → B, A → C, B → D, C → D
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1 },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] },
      { sheet: "S", row: 1, col: 3, deps: [{ sheet: "S", row: 1, col: 1 }] },
      {
        sheet: "S",
        row: 1,
        col: 4,
        deps: [
          { sheet: "S", row: 1, col: 2 },
          { sheet: "S", row: 1, col: 3 }
        ]
      }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    const order = topologicalSort(graph);

    const a = order.indexOf(key("S", 1, 1));
    const b = order.indexOf(key("S", 1, 2));
    const c = order.indexOf(key("S", 1, 3));
    const d = order.indexOf(key("S", 1, 4));
    expect(a).toBeLessThan(b);
    expect(a).toBeLessThan(c);
    expect(b).toBeLessThan(d);
    expect(c).toBeLessThan(d);
  });

  it("appends circular-reference nodes at the end in original order", () => {
    // A → B → A (cycle). C is independent.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1, deps: [{ sheet: "S", row: 1, col: 2 }] },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] },
      { sheet: "S", row: 1, col: 3 }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    const order = topologicalSort(graph);

    const a = key("S", 1, 1);
    const b = key("S", 1, 2);
    const c = key("S", 1, 3);

    // C (independent) is ordered before the circular pair.
    expect(order.indexOf(c)).toBeLessThan(order.indexOf(a));
    expect(order.indexOf(c)).toBeLessThan(order.indexOf(b));
    // Circular entries appear in original insertion order.
    expect(order.indexOf(a)).toBeLessThan(order.indexOf(b));
  });
});

describe("dependency-analysis — circular reference detection", () => {
  it("detects a direct two-node cycle A ↔ B", () => {
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1, deps: [{ sheet: "S", row: 1, col: 2 }] },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.circularKeys.has(key("S", 1, 1))).toBe(true);
    expect(graph.circularKeys.has(key("S", 1, 2))).toBe(true);
  });

  it("detects a self-loop A = A", () => {
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.circularKeys.has(key("S", 1, 1))).toBe(true);
  });

  it("detects a three-node cycle A → B → C → A", () => {
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1, deps: [{ sheet: "S", row: 1, col: 2 }] },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 3 }] },
      { sheet: "S", row: 1, col: 3, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.circularKeys.size).toBe(3);
  });

  it("does not flag a DAG as circular", () => {
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1 },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.circularKeys.size).toBe(0);
  });

  it("flags every node in a cycle even when additional DAG edges feed it", () => {
    // Cycle A → B → A; plus independent D → A.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1, deps: [{ sheet: "S", row: 1, col: 2 }] },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] },
      { sheet: "S", row: 1, col: 4, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const graph = buildDependencyGraphFromDeps(compiled);
    expect(graph.circularKeys.has(key("S", 1, 1))).toBe(true);
    expect(graph.circularKeys.has(key("S", 1, 2))).toBe(true);
    // D is NOT part of the cycle, only observes it.
    expect(graph.circularKeys.has(key("S", 1, 4))).toBe(false);
  });
});

describe("dependency-analysis — producer map (CSE/spill)", () => {
  it("redirects a dependency away from a non-formula cell to its producer", () => {
    // Setup: formula at B1 produces a spill into C1 (not itself a formula).
    // D1 references C1 — after remapping, D1 depends on the producer B1.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 2 }, // B1 — producer (no deps)
      { sheet: "S", row: 1, col: 4, deps: [{ sheet: "S", row: 1, col: 3 }] } // D1 → C1
    ]);
    const areas = [
      { sheet: "S", top: 1, left: 2, bottom: 1, right: 3, producer: key("S", 1, 2), precedence: 0 }
    ];
    const graph = buildDependencyGraphFromDeps(compiled, areas);

    const d = key("S", 1, 4);
    expect(graph.dependsOn.get(d)?.has(key("S", 1, 2))).toBe(true);
    expect(graph.dependsOn.get(d)?.has(key("S", 1, 3))).toBe(false);
  });

  it("does not depend on a producer for the cells of its area that hold formulas", () => {
    // B1 spilled into B1:B3 last time, but B2 and B3 now hold formulas of their own; D1 reads
    // B2:B3, D2 reads B2:B4.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 2 },
      { sheet: "S", row: 2, col: 2 },
      { sheet: "S", row: 3, col: 2 },
      { sheet: "S", row: 1, col: 4, areas: [{ sheet: "S", top: 2, left: 2, bottom: 3, right: 2 }] },
      { sheet: "S", row: 2, col: 4, areas: [{ sheet: "S", top: 2, left: 2, bottom: 4, right: 2 }] }
    ]);
    const areas = [
      { sheet: "S", top: 1, left: 2, bottom: 4, right: 2, producer: key("S", 1, 2), precedence: 0 }
    ];
    const graph = buildDependencyGraphFromDeps(compiled, areas);
    expect(graph.dependsOn.get(key("S", 1, 4))).toEqual(new Set([key("S", 2, 2), key("S", 3, 2)]));
    expect(graph.dependsOn.get(key("S", 2, 4))).toEqual(
      new Set([key("S", 2, 2), key("S", 3, 2), key("S", 1, 2)])
    );
  });

  it("takes a cell two producers cover to be the one's of the higher precedence", () => {
    // B1 spilled into B1:B5 last time; the CSE array at A3 now holds A3:B4. D1 reads B3:B4 (the
    // CSE array's), D2 reads B2:B4 (B2 is still the spill's), D3 reads B4 alone.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 2 },
      { sheet: "S", row: 3, col: 1 },
      { sheet: "S", row: 1, col: 4, areas: [{ sheet: "S", top: 3, left: 2, bottom: 4, right: 2 }] },
      { sheet: "S", row: 2, col: 4, areas: [{ sheet: "S", top: 2, left: 2, bottom: 4, right: 2 }] },
      { sheet: "S", row: 3, col: 4, deps: [{ sheet: "S", row: 4, col: 2 }] }
    ]);
    const spill = key("S", 1, 2);
    const cse = key("S", 3, 1);
    const areas = [
      { sheet: "S", top: 1, left: 2, bottom: 5, right: 2, producer: spill, precedence: 0 },
      { sheet: "S", top: 3, left: 1, bottom: 4, right: 2, producer: cse, precedence: 1 }
    ];
    const graph = buildDependencyGraphFromDeps(compiled, areas);
    expect(graph.dependsOn.get(key("S", 1, 4))).toEqual(new Set([cse]));
    expect(graph.dependsOn.get(key("S", 2, 4))).toEqual(new Set([cse, spill]));
    expect(graph.dependsOn.get(key("S", 3, 4))).toEqual(new Set([cse]));
  });

  it("finds the producer of cells a large area covers without walking them", () => {
    // B1 spills into C1:C50000 (not formulas); D1 = SUM(C:C).
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 2 },
      {
        sheet: "S",
        row: 1,
        col: 4,
        areas: [{ sheet: "S", top: 1, left: 3, bottom: 1048576, right: 3 }]
      }
    ]);
    const areas = [
      {
        sheet: "S",
        top: 1,
        left: 2,
        bottom: 50000,
        right: 3,
        producer: key("S", 1, 2),
        precedence: 0
      }
    ];
    const graph = buildDependencyGraphFromDeps(compiled, areas);
    expect(graph.dependsOn.get(key("S", 1, 4))).toEqual(new Set([key("S", 1, 2)]));
  });
});

describe("dependency-analysis — what dynamic references read", () => {
  function dynamic(entries: ReadonlyArray<readonly [string, Partial<DynamicReads>]>) {
    return new Map<string, DynamicReads>(
      entries.map(([k, reads]) => [k, { cells: reads.cells ?? [], areas: reads.areas ?? [] }])
    );
  }

  it("adds the formulas a formula read, with both forward and reverse edges", () => {
    // A1 (independent), Z99 (independent), B1 = A1, and B1 dynamically read Z99 and Y1.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1 },
      { sheet: "S", row: 99, col: 26 },
      { sheet: "S", row: 1, col: 2, deps: [{ sheet: "S", row: 1, col: 1 }] }
    ]);
    const reads = dynamic([
      [
        key("S", 1, 2),
        {
          cells: [
            { sheet: "S", row: 99, col: 26 },
            { sheet: "S", row: 1, col: 25 }
          ]
        }
      ]
    ]);
    const graph = buildDependencyGraphFromDeps(compiled, undefined, reads);
    expect(graph.dependsOn.get(key("S", 1, 2))).toEqual(
      new Set([key("S", 1, 1), key("S", 99, 26)])
    );
    expect(graph.dependedBy.get(key("S", 99, 26))?.has(key("S", 1, 2))).toBe(true);
  });

  it("expands an area it read as a static area expands", () => {
    // C1 read S!A1:A1000000 through INDIRECT; A7 is a formula, B1 spills into A20:A30.
    const compiled = buildCompiled([
      { sheet: "S", row: 7, col: 1 },
      { sheet: "S", row: 1, col: 2 },
      { sheet: "S", row: 1, col: 3 }
    ]);
    const areas = [
      {
        sheet: "S",
        top: 20,
        left: 1,
        bottom: 30,
        right: 1,
        producer: key("S", 1, 2),
        precedence: 0
      }
    ];
    const reads = dynamic([
      [key("S", 1, 3), { areas: [{ sheet: "S", top: 1, left: 1, bottom: 1000000, right: 1 }] }]
    ]);
    const graph = buildDependencyGraphFromDeps(compiled, areas, reads);
    expect(graph.dependsOn.get(key("S", 1, 3))).toEqual(new Set([key("S", 7, 1), key("S", 1, 2)]));
  });

  it("detects the cycles what was read closes", () => {
    // Static: A1 and B1 independent. Dynamic adds A1 → B1 and B1 → A1.
    const compiled = buildCompiled([
      { sheet: "S", row: 1, col: 1 },
      { sheet: "S", row: 1, col: 2 }
    ]);
    expect(buildDependencyGraphFromDeps(compiled).circularKeys.size).toBe(0);
    const reads = dynamic([
      [key("S", 1, 1), { cells: [{ sheet: "S", row: 1, col: 2 }] }],
      [key("S", 1, 2), { cells: [{ sheet: "S", row: 1, col: 1 }] }]
    ]);
    const graph = buildDependencyGraphFromDeps(compiled, undefined, reads);
    expect(graph.circularKeys.has(key("S", 1, 1))).toBe(true);
    expect(graph.circularKeys.has(key("S", 1, 2))).toBe(true);
  });
});
