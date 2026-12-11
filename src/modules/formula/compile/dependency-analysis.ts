/**
 * Dependency Graph for Formula Calculation
 *
 * Builds a dependency graph from compiled formulas' static dependencies,
 * then produces a topological evaluation order with circular reference
 * detection.
 *
 * Key exports:
 * - `buildDependencyGraphFromDeps()` — build graph from CompiledFormula static deps and what
 *   formulas with dynamic references read
 * - `topologicalSort()` — produce evaluation order, detecting circular refs
 */

import type { CellIndex } from "@formula/compile/cell-index";
import { forEachIndexedIn, indexCells } from "@formula/compile/cell-index";

// ============================================================================
// Types
// ============================================================================

/**
 * A rectangular range of cells used as a dependency target.
 */
interface RangeCoord {
  sheet: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/**
 * The dependency graph structure.
 *
 * - `dependsOn`: formula cell key → set of formula cell keys it reads, directly or through the
 *   cells a spill or CSE array fills
 * - `dependedBy`: formula cell key → set of formula cell keys that read it
 * - `formulaKeys`: ordered list of all formula cell keys
 * - `circularKeys`: set of formula cell keys involved in circular references
 */
export interface DependencyGraph {
  /** Forward edges: formula → formulas it depends on */
  readonly dependsOn: ReadonlyMap<string, ReadonlySet<string>>;
  /** Reverse edges: formula → formulas that depend on it */
  readonly dependedBy: ReadonlyMap<string, ReadonlySet<string>>;
  /** All formula cell keys in insertion order */
  readonly formulaKeys: readonly string[];
  /** Formula cell keys that are part of a circular reference cycle */
  readonly circularKeys: ReadonlySet<string>;
}

// ============================================================================
// Cell Key Helpers
// ============================================================================

function makeKey(sheet: string, row: number, col: number): string {
  return `${sheet}!${row}:${col}`;
}

/**
 * The rectangle of cells `producer` produces besides its own — a dynamic array's spill, or a CSE
 * array's target range: a dependency on one of them is a dependency on `producer`. Where two
 * producers' rectangles meet, a cell is the one's with the higher `precedence`: a CSE array's
 * range holds its cells over the footprint a dynamic array spilled last time.
 */
export interface ProducerArea extends RangeCoord {
  readonly producer: string;
  readonly precedence: number;
}

/**
 * What a formula with dynamic references (INDIRECT / OFFSET) read while it was evaluated: single
 * cells, and every area it read as a whole, as a rectangle — an area is a dependency on
 * its cells, which a large one cannot be listed by.
 */
export interface DynamicReads {
  readonly cells: readonly { readonly sheet: string; readonly row: number; readonly col: number }[];
  readonly areas: readonly RangeCoord[];
}

/** The formula cells of each sheet, by key. */
function indexFormulas(
  compiled: ReadonlyMap<string, { instance: { sheetName: string; row: number; col: number } }>
): Map<string, CellIndex<string>> {
  const bySheet = new Map<string, string[]>();
  for (const [key, cf] of compiled) {
    let keys = bySheet.get(cf.instance.sheetName);
    if (!keys) {
      keys = [];
      bySheet.set(cf.instance.sheetName, keys);
    }
    keys.push(key);
  }
  const indexed = new Map<string, CellIndex<string>>();
  for (const [sheet, keys] of bySheet) {
    indexed.set(
      sheet,
      indexCells(keys, key => compiled.get(key)!.instance)
    );
  }
  return indexed;
}

/** The producers of one sheet: all of them, by the columns they cover, and the top precedence. */
interface SheetProducers {
  readonly all: ProducerArea[];
  readonly byColumn: Map<number, ProducerArea[]>;
  highest: number;
}

function indexProducers(areas: readonly ProducerArea[]): Map<string, SheetProducers> {
  const bySheet = new Map<string, SheetProducers>();
  for (const area of areas) {
    let sheet = bySheet.get(area.sheet);
    if (!sheet) {
      sheet = { all: [], byColumn: new Map(), highest: -Infinity };
      bySheet.set(area.sheet, sheet);
    }
    sheet.all.push(area);
    sheet.highest = Math.max(sheet.highest, area.precedence);
    for (let col = area.left; col <= area.right; col++) {
      let atColumn = sheet.byColumn.get(col);
      if (!atColumn) {
        atColumn = [];
        sheet.byColumn.set(col, atColumn);
      }
      atColumn.push(area);
    }
  }
  return bySheet;
}

/** The producers of `sheet` whose columns meet `area`'s — each once. */
function producersAcross(sheet: SheetProducers, area: RangeCoord): Iterable<ProducerArea> {
  if (area.right - area.left + 1 > sheet.byColumn.size) {
    return sheet.all;
  }
  const found = new Set<ProducerArea>();
  for (let col = area.left; col <= area.right; col++) {
    for (const produced of sheet.byColumn.get(col) ?? []) {
      found.add(produced);
    }
  }
  return found;
}

/**
 * Add to `keys` what reading `area` depends on: the formulas inside it, and every formula that
 * produces cells inside it (a spill or a CSE array reaching in, from inside or outside).
 */
function addAreaDependencies(
  keys: Set<string>,
  area: RangeCoord,
  formulas: ReadonlyMap<string, CellIndex<string>>,
  producerSheets: ReadonlyMap<string, SheetProducers>
): void {
  const sheet = formulas.get(area.sheet);
  forEachFormulaIn(sheet, area, key => keys.add(key));
  const producers = producerSheets.get(area.sheet);
  if (!producers) {
    return;
  }
  const candidates = producersAcross(producers, area);
  for (const produced of candidates) {
    const overlap = intersect(area, produced);
    if (!overlap) {
      continue;
    }
    // A cell holding a formula is that formula's, and a cell another producer takes precedence
    // over is that one's: the producer counts only where the overlap has a cell that is neither.
    let theirs: RangeCoord[] = [overlap];
    if (produced.precedence < producers.highest) {
      for (const other of candidates) {
        if (other.precedence > produced.precedence && intersect(overlap, other)) {
          theirs = theirs.flatMap(part => subtract(part, other));
        }
      }
    }
    const holdsOwnCell = theirs.some(part => {
      let formulasInPart = 0;
      forEachFormulaIn(sheet, part, () => formulasInPart++);
      return formulasInPart < (part.bottom - part.top + 1) * (part.right - part.left + 1);
    });
    if (holdsOwnCell) {
      keys.add(produced.producer);
    }
  }
}

/** The cells `a` and `b` share, or `undefined`. */
function intersect(a: RangeCoord, b: RangeCoord): RangeCoord | undefined {
  const top = Math.max(a.top, b.top);
  const left = Math.max(a.left, b.left);
  const bottom = Math.min(a.bottom, b.bottom);
  const right = Math.min(a.right, b.right);
  return top <= bottom && left <= right ? { sheet: a.sheet, top, left, bottom, right } : undefined;
}

/** `a` without the cells of `b`, as up to four rectangles. */
function subtract(a: RangeCoord, b: RangeCoord): RangeCoord[] {
  const shared = intersect(a, b);
  if (!shared) {
    return [a];
  }
  const parts: RangeCoord[] = [];
  const { sheet } = a;
  if (a.top < shared.top) {
    parts.push({ sheet, top: a.top, left: a.left, bottom: shared.top - 1, right: a.right });
  }
  if (shared.bottom < a.bottom) {
    parts.push({ sheet, top: shared.bottom + 1, left: a.left, bottom: a.bottom, right: a.right });
  }
  if (a.left < shared.left) {
    parts.push({
      sheet,
      top: shared.top,
      left: a.left,
      bottom: shared.bottom,
      right: shared.left - 1
    });
  }
  if (shared.right < a.right) {
    parts.push({
      sheet,
      top: shared.top,
      left: shared.right + 1,
      bottom: shared.bottom,
      right: a.right
    });
  }
  return parts;
}

/** Visit the key of every formula of `sheet` inside `area`. */
function forEachFormulaIn(
  sheet: CellIndex<string> | undefined,
  area: RangeCoord,
  visit: (key: string) => void
): void {
  forEachIndexedIn(sheet, area.top, area.left, area.bottom, area.right, key => {
    visit(key);
  });
}

// ============================================================================
// Build Dependency Graph from CompiledFormula StaticDeps
// ============================================================================

/**
 * Build a dependency graph from compiled formulas' static dependencies.
 *
 * Operates on the already-resolved `StaticDependencySet` from each compiled
 * formula. Since names and structured references are already resolved by
 * the binder, the dependency edges are complete.
 *
 * An edge always ends at a formula: a cell holding a value cannot change during a calculation,
 * so only the formulas a formula reads — directly, or through the cells a spill or CSE array
 * fills — order it. An area is not walked cell by cell: its formulas are looked up by position
 * and its producers by overlap, so `SUM($A$1:$A$5000)` in a thousand cells costs a thousand
 * lookups, not five million cell keys.
 *
 * @param compiled - Map from formula cell key to compiled formula with static deps
 * @param producers - The cells formulas produce beyond their own (via CSE
 *   distribution or dynamic-array spill). Allows dependency edges to be added
 *   to the producer even when the target cell isn't itself a formula.
 * @param dynamicReads - What each formula with dynamic references read when it
 *   was last evaluated, added to its static dependencies.
 * @returns The complete dependency graph
 */
export function buildDependencyGraphFromDeps(
  compiled: ReadonlyMap<
    string,
    {
      instance: {
        sheetName: string;
        row: number;
        col: number;
        isDynamicArray?: boolean;
      };
      staticDeps: {
        cells: readonly { sheet: string; row: number; col: number }[];
        areas: readonly {
          sheet: string;
          top: number;
          left: number;
          bottom: number;
          right: number;
        }[];
      };
    }
  >,
  producers: readonly ProducerArea[] = [],
  dynamicReads?: ReadonlyMap<string, DynamicReads>
): DependencyGraph {
  const formulaKeys = [...compiled.keys()];
  const formulas = indexFormulas(compiled);
  const producerSheets = indexProducers(producers);

  // Forward edges: formula key → the formulas it depends on
  const dependsOn = new Map<string, Set<string>>();
  // Reverse edges: formula key → the formulas that depend on it
  const dependedBy = new Map<string, Set<string>>();

  // A cell is a dependency when it is a formula, or one fills it (a spill's or a CSE array's).
  const addCell = (keys: Set<string>, sheet: string, row: number, col: number) => {
    const cellKey = makeKey(sheet, row, col);
    if (compiled.has(cellKey)) {
      keys.add(cellKey);
      return;
    }
    // The producers covering the cell, of the highest precedence among them.
    const areas = producerSheets.get(sheet)?.byColumn.get(col);
    if (areas === undefined) {
      return;
    }
    let precedence = -Infinity;
    for (const area of areas) {
      if (row >= area.top && row <= area.bottom) {
        precedence = Math.max(precedence, area.precedence);
      }
    }
    for (const area of areas) {
      if (row >= area.top && row <= area.bottom && area.precedence === precedence) {
        keys.add(area.producer);
      }
    }
  };

  for (const [key, cf] of compiled) {
    const deps = cf.staticDeps;
    const reads = dynamicReads?.get(key);
    const depKeys = new Set<string>();
    for (const cell of deps.cells) {
      addCell(depKeys, cell.sheet, cell.row, cell.col);
    }
    for (const area of deps.areas) {
      addAreaDependencies(depKeys, area, formulas, producerSheets);
    }
    if (reads) {
      for (const cell of reads.cells) {
        addCell(depKeys, cell.sheet, cell.row, cell.col);
      }
      for (const area of reads.areas) {
        addAreaDependencies(depKeys, area, formulas, producerSheets);
      }
    }
    dependsOn.set(key, depKeys);

    // Build reverse index
    for (const depKey of depKeys) {
      let set = dependedBy.get(depKey);
      if (!set) {
        set = new Set();
        dependedBy.set(depKey, set);
      }
      set.add(key);
    }
  }

  // Detect circular references
  const { circularKeys } = detectCircularRefs(formulaKeys, dependsOn);

  return {
    dependsOn,
    dependedBy,
    formulaKeys,
    circularKeys
  };
}

// ============================================================================
// Circular Reference Detection
// ============================================================================

/**
 * Detect circular references using Tarjan's SCC algorithm.
 *
 * A formula is "circular" if it belongs to a strongly connected component
 * of size > 1, or if it has a direct self-loop (A = f(A)).
 *
 * This correctly identifies ALL nodes in cycles, including nodes reachable
 * only through cross-edges to already-visited SCC members — a case that
 * a simple 3-color DFS misses (e.g. diamond cycles like A→B→C→A plus A→D→C).
 */
function detectCircularRefs(
  formulaKeys: readonly string[],
  dependsOn: ReadonlyMap<string, ReadonlySet<string>>
): { circularKeys: Set<string> } {
  const circularKeys = new Set<string>();

  // Tarjan's iterative SCC
  const index = new Map<string, number>();
  const lowlink = new Map<string, number>();
  const onStack = new Set<string>();
  const sccStack: string[] = [];
  let nextIndex = 0;

  // DFS frame: [key, iterator, processingChild]
  // processingChild holds the key we just recursed into, so we can update
  // lowlink when we come back up.
  interface Frame {
    key: string;
    iter: Iterator<string>;
    pendingChild: string | null;
  }

  for (const startKey of formulaKeys) {
    if (index.has(startKey)) {
      continue;
    }

    const dfsStack: Frame[] = [];
    index.set(startKey, nextIndex);
    lowlink.set(startKey, nextIndex);
    nextIndex++;
    sccStack.push(startKey);
    onStack.add(startKey);
    dfsStack.push({
      key: startKey,
      iter: (dependsOn.get(startKey) ?? new Set<string>())[Symbol.iterator](),
      pendingChild: null
    });

    while (dfsStack.length > 0) {
      const frame = dfsStack[dfsStack.length - 1];

      // If we just returned from a child, update our lowlink
      if (frame.pendingChild !== null) {
        const childLow = lowlink.get(frame.pendingChild)!;
        lowlink.set(frame.key, Math.min(lowlink.get(frame.key)!, childLow));
        frame.pendingChild = null;
      }

      const next = frame.iter.next();
      if (next.done) {
        // Finished processing all children — check if this is an SCC root
        if (lowlink.get(frame.key) === index.get(frame.key)) {
          const scc: string[] = [];
          let node: string;
          do {
            node = sccStack.pop()!;
            onStack.delete(node);
            scc.push(node);
          } while (node !== frame.key);

          // Mark as circular if SCC has > 1 node, OR if it's a self-loop
          const hasSelfLoop = scc.length === 1 && dependsOn.get(scc[0])?.has(scc[0]);
          if (scc.length > 1 || hasSelfLoop) {
            for (const k of scc) {
              circularKeys.add(k);
            }
          }
        }
        dfsStack.pop();
        // Record returning to parent so it can update its lowlink
        if (dfsStack.length > 0) {
          dfsStack[dfsStack.length - 1].pendingChild = frame.key;
        }
        continue;
      }

      const depKey = next.value;
      if (!index.has(depKey)) {
        // Unvisited — push new frame
        index.set(depKey, nextIndex);
        lowlink.set(depKey, nextIndex);
        nextIndex++;
        sccStack.push(depKey);
        onStack.add(depKey);
        dfsStack.push({
          key: depKey,
          iter: (dependsOn.get(depKey) ?? new Set<string>())[Symbol.iterator](),
          pendingChild: null
        });
      } else if (onStack.has(depKey)) {
        // Back edge — update lowlink with dep's index
        lowlink.set(frame.key, Math.min(lowlink.get(frame.key)!, index.get(depKey)!));
      }
      // Cross edge to fully-processed SCC: skip (correct Tarjan behavior)
    }
  }

  return { circularKeys };
}

// ============================================================================
// Topological Sort (Kahn's Algorithm)
// ============================================================================

/**
 * Produce a topological evaluation order for formula cells using Kahn's algorithm.
 * Cells with no dependencies are evaluated first. Circular references are
 * appended at the end in their original order.
 */
export function topologicalSort(graph: DependencyGraph): string[] {
  const { formulaKeys, dependsOn, circularKeys } = graph;

  const formulaKeySet = new Set(formulaKeys);
  const inDegree = new Map<string, number>();

  for (const key of formulaKeys) {
    if (circularKeys.has(key)) {
      continue;
    }
    const deps = dependsOn.get(key);
    if (!deps) {
      inDegree.set(key, 0);
      continue;
    }
    let count = 0;
    for (const depKey of deps) {
      if (formulaKeySet.has(depKey) && !circularKeys.has(depKey)) {
        count++;
      }
    }
    inDegree.set(key, count);
  }

  const queue: string[] = [];
  for (const key of formulaKeys) {
    if (circularKeys.has(key)) {
      continue;
    }
    if ((inDegree.get(key) ?? 0) === 0) {
      queue.push(key);
    }
  }

  const sorted: string[] = [];
  let head = 0;

  while (head < queue.length) {
    const key = queue[head++];
    sorted.push(key);

    const dependents = graph.dependedBy.get(key);
    if (dependents) {
      for (const depKey of dependents) {
        if (circularKeys.has(depKey) || !formulaKeySet.has(depKey)) {
          continue;
        }
        const deg = (inDegree.get(depKey) ?? 1) - 1;
        inDegree.set(depKey, deg);
        if (deg === 0) {
          queue.push(depKey);
        }
      }
    }
  }

  // Append circular reference cells at the end in original order
  for (const key of formulaKeys) {
    if (circularKeys.has(key)) {
      sorted.push(key);
    }
  }

  return sorted;
}
