/**
 * ECMA-376 lets one attribute be written several ways that mean the same thing, and the files people have use all of
 * them: Excel writes a boolean as `1` and leaves out an attribute that holds its default; POI, LibreOffice and other
 * writers spell `true`, and spell every default out. A reader built against one producer's files reads another's
 * wrong, and no round trip of this library's own output can show it — the spelling never occurs until a file from
 * elsewhere carries it. Issue #276 was the first of the kind to be reported: `<brk id="3" man="1"/>` left `max` to
 * its default, and every save threw.
 *
 * So every XLSX fixture is rewritten from the schema (`@test/fixtures/ooxml-attributes`, generated from ECMA-376 by
 * `scripts/extract-ooxml-attributes.ts`), one way of spelling at a time, and must read as it did:
 *
 * - **a default spelt out** where the file left it out, and **left out** where the file spelt it;
 * - **a boolean the other way** (`1` ↔ `true`, `0` ↔ `false`);
 * - **a decimal with a trailing zero** (`15` → `15.0`).
 *
 * "Read as it did" is judged twice, because a reader can go wrong in two places. What the public API shows of every
 * cell, row and column must not change; and the XLSX a save writes must say the same thing, compared after
 * canonicalising both by the same schema (`canonicalPackage`: defaults left out, one spelling per value, and style
 * indices replaced by the formats they index, so a renumbered style table is not a difference). The model itself is
 * not compared: it may keep how the file spelt a value, to write it back, and that is not a difference in meaning.
 *
 * The converse is tried too: **a boolean turned to its opposite** must change what the package reads or writes. One
 * that changes nothing is a value a read drops, and a save loses — `thickBot`, `showZeros`, a picture's locks, a
 * workbook's `codeName` among the 161 this found. What rightly reads the same either way is listed, with why
 * (`UNCHANGED_EITHER_WAY`).
 *
 * Separately, **every optional attribute is left out** in turn. That changes what the file says — the value becomes
 * the default, or nothing — so only robustness is required of it: the workbook still reads, and still saves as XLSX
 * (with nothing set aside) and as XLSB and XLS.
 *
 * Each context is tried once — an element path, an attribute and a kind of rewrite — in the first fixture that has
 * it, and all of a fixture's rewrites of one kind are applied together. A batch that still reads as the original
 * clears every rewrite in it at once; one that does not is halved until each rewrite to blame is found alone
 * (`isolate`), and the failure names it: `worksheet/sheetViews/sheetView@showGridLines="false"`.
 *
 * `.node` because it reads fixtures off disk, which the browser config excludes by glob.
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join, relative } from "node:path";
import { Readable } from "node:stream";

import { extractAll } from "@archive/unzip/extract";
import {
  canonicalPackage,
  isDifferentialFormat
} from "@excel/__tests__/helpers/canonical-workbook";
import { testUtils } from "@excel/__tests__/shared";
import { Cell, Column, Row, Stream, Table, Workbook, Worksheet } from "@excel/index";
import type { Probe, ProbeKind, ScannedPackage } from "@test/ooxml-attribute-sweep";
import {
  describeFailures,
  EQUIVALENCE_KINDS,
  firstDifference,
  isolate,
  probesOf,
  scanPackage
} from "@test/ooxml-attribute-sweep";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const MODULE = join(__dirname, "../..");

/**
 * Every `.xlsx` the module's tests hold — but the encrypted ones, which need their password to be read at all, and the
 * ones of a megabyte or more, which are there to be large: the sweep reads each fixture dozens of times.
 */
function corpus(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true })
    .flatMap(entry => {
      const path = join(dir, entry.name);
      if (entry.isDirectory()) {
        return entry.name === "office-encrypted" ? [] : corpus(path);
      }
      return entry.name.endsWith(".xlsx") &&
        path.includes("__tests__") &&
        statSync(path).size < 1_000_000
        ? [path]
        : [];
    })
    .sort();
}

const CORPUS = corpus(MODULE);

/**
 * A workbook this library writes, with the settings the fixtures above happen not to hold: an Excel file leaves out
 * every attribute at its default, so a context such a file never spells is still tried in this library's output, which
 * spells many of them.
 */
async function libraryWritten(): Promise<Uint8Array> {
  const wb = testUtils.createTestBook(Workbook.create(), "xlsx", [
    "values",
    "dataValidations",
    "conditionalFormatting"
  ]) as Workbook.Handle;
  wb.calcProperties = { fullCalcOnLoad: true };
  const ws = Workbook.addWorksheet(wb, "settings", {
    properties: { ...testUtils.properties, outlineProperties: { summaryBelow: false } },
    pageSetup: testUtils.pageSetup,
    headerFooter: testUtils.headerFooter,
    views: [
      {
        state: "frozen",
        xSplit: 1,
        ySplit: 2,
        showGridLines: false,
        showRuler: false,
        zoomScale: 90
      }
    ]
  });
  for (let r = 1; r <= 6; r++) {
    Cell.setValue(ws, { row: r, col: 1 }, r);
  }
  Row.setOutlineLevel(ws, 3, 1);
  Row.setHidden(ws, 4, true);
  Column.setWidth(ws, 2, 20);
  Column.setHidden(ws, 3, true);
  Row.addPageBreak(ws, 4);
  Table.add(ws, {
    name: "Totals",
    ref: "E1",
    totalsRow: true,
    style: { theme: "TableStyleMedium2", showRowStripes: true, showFirstColumn: true },
    columns: [
      { name: "Name", totalsRowLabel: "Sum" },
      { name: "Value", totalsRowFunction: "sum" }
    ],
    rows: [
      ["a", 1],
      ["b", 2]
    ]
  });
  await Worksheet.protect(ws, {
    formatCells: true,
    insertRows: true,
    sort: true,
    autoFilter: true
  });
  return Workbook.toBuffer(wb);
}

function plain(value: unknown): string {
  return JSON.stringify(value, (_key, v) => {
    if (v instanceof Uint8Array) {
      return `bytes:${v.length}`;
    }
    if (v instanceof Map) {
      return Object.fromEntries(v);
    }
    return v;
  });
}

type Facet = "numFmt" | "font" | "fill" | "border" | "alignment" | "protection";

/**
 * What a reader of the workbook sees and what a save of it writes, by key: every cell, row and column as the public
 * API reads it, and every part of the XLSX it saves to, canonicalised.
 */
async function semantics(bytes: Uint8Array): Promise<Map<string, string>> {
  const wb = await Workbook.read(bytes);
  const defaults: Partial<Record<Facet, unknown>> = {
    ...Workbook.getDefaultStyle(wb),
    font: Workbook.getDefaultFont(wb),
    numFmt: Workbook.getDefaultStyle(wb)?.numFmt ?? "General"
  };
  // A facet reads as what it sets beyond the workbook's default, which is what Excel shows anything without one in:
  // a cell that names format 0 and a cell that names none are shown alike.
  const facets = (read: Record<Facet, () => unknown>) =>
    (Object.keys(read) as Facet[]).map(facet => {
      const value = read[facet]() ?? defaults[facet];
      return plain(value) === plain(defaults[facet]) ? null : value;
    });
  const out = new Map<string, string>();
  for (const ws of Workbook.listWorksheets(wb)) {
    const model = Worksheet.getModel(ws);
    for (const row of model.rows ?? []) {
      const r = row.number;
      out.set(
        `${model.name}!row ${r}`,
        plain([
          Row.getHeight(ws, r),
          Row.isHidden(ws, r),
          Row.getOutlineLevel(ws, r),
          ...facets({
            numFmt: () => Row.getNumFmt(ws, r),
            font: () => Row.getFont(ws, r),
            fill: () => Row.getFill(ws, r),
            border: () => Row.getBorder(ws, r),
            alignment: () => Row.getAlignment(ws, r),
            protection: () => Row.getProtection(ws, r)
          })
        ])
      );
      for (const cell of row.cells ?? []) {
        const a = cell.address;
        const value = Cell.getValue(ws, a);
        const shown = [
          value,
          Cell.getDisplayText(ws, a),
          Cell.getFormula(ws, a),
          Cell.getHyperlink(ws, a),
          Cell.getNote(ws, a),
          ...facets({
            numFmt: () => Cell.getNumFmt(ws, a),
            font: () => Cell.getFont(ws, a),
            fill: () => Cell.getFill(ws, a),
            border: () => Cell.getBorder(ws, a),
            alignment: () => Cell.getAlignment(ws, a),
            protection: () => Cell.getProtection(ws, a)
          })
        ];
        // An empty cell in the default format is no cell: whether a file lists one is not something it says.
        if (value !== null || shown.slice(2).some(x => x !== null && x !== undefined && x !== "")) {
          out.set(`${model.name}!${a}`, plain(shown));
        }
      }
    }
    (model.cols ?? []).forEach((_col, i) => {
      const c = i + 1;
      out.set(
        `${model.name}!col ${c}`,
        plain([
          Column.getWidth(ws, c),
          Column.isHidden(ws, c),
          ...facets({
            numFmt: () => Column.getNumFmt(ws, c),
            font: () => Column.getFont(ws, c),
            fill: () => Column.getFill(ws, c),
            border: () => Column.getBorder(ws, c),
            alignment: () => Column.getAlignment(ws, c),
            protection: () => Column.getProtection(ws, c)
          })
        ])
      );
    });
  }
  const parts = new Map<string, string>();
  for (const [path, file] of await extractAll(await Workbook.toBuffer(wb))) {
    // Document properties carry the time of the save.
    if (/\.(xml|rels)$/.test(path) && !path.startsWith("docProps/")) {
      parts.set(path, new TextDecoder().decode(file.data));
    }
  }
  for (const [path, xml] of canonicalPackage(parts)) {
    out.set(`written ${path}`, xml);
  }
  for (const [key, value] of await streamed(bytes)) {
    out.set(key, value);
  }
  return out;
}

/**
 * What the row-streaming reader shows of every cell it hands out, which has its own reading of a row and of a cell's
 * style beside the full reader's. A workbook it does not read at all (one it refuses) reads as nothing, so only a
 * difference between a file and its variant counts.
 */
async function streamed(bytes: Uint8Array): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  try {
    const reader = new Stream.WorkbookReader(Readable.from([bytes]), { styles: "cache" });
    let sheet = 0;
    for await (const event of reader.parse()) {
      if (event.eventType !== "worksheet") {
        continue;
      }
      sheet++;
      for await (const rows of event.value.parse()) {
        for (const row of rows) {
          if (row.eventType !== "row") {
            continue;
          }
          out.set(
            `streamed sheet ${sheet} row ${row.value.number}`,
            plain([row.value.height, row.value.hidden])
          );
          for (const cell of row.value.cells) {
            if (cell) {
              const view = Stream.getCellView(cell);
              out.set(
                `streamed sheet ${sheet}!${cell.address}`,
                plain([view.value, view.text, view.numFmt, view.font, view.alignment])
              );
            }
          }
        }
      }
    }
  } catch (error) {
    out.set("streamed", `throws ${(error as Error).message}`);
  }
  return out;
}

/**
 * Each context is tried in the first fixture that has it, so the probes of a fixture depend on the fixtures before it:
 * they are worked out for the whole corpus, in order, before any test runs.
 */
/**
 * Booleans whose value a read and a save rightly leave as they were, turned over or not — each with why. Every other
 * boolean must change what the package reads or writes when it is turned to its opposite: one that changes nothing is
 * a value a reader drops, which is how 161 of them were found and kept (`@excel/core/kept-attributes`). An entry is
 * for one fixture where what makes it so is that fixture's — an entry its style table does not use — and for every
 * file where it is the attribute's. An entry no probe meets fails below, so the list cannot outlive what it excuses.
 */
const UNCHANGED_EITHER_WAY: readonly {
  readonly label: RegExp;
  readonly file?: string;
  readonly reason: string;
}[] = [
  {
    label: /^calcChain\//,
    reason:
      "the calculation chain is a cache this writer does not write; `fullCalcOnLoad` has Excel rebuild it"
  },
  {
    label: /^metadata\/metadataTypes\/metadataType@/,
    reason:
      "`metadata.xml` is written anew for the dynamic arrays the model holds, with Excel's flags for their type"
  },
  {
    label: /^pivotCache(?:Definition|Records)\/.*\/[sn]@(?:b|i|st|un)=/,
    reason:
      "an OLAP member's bold, italic, strike and underline, which only a cache refreshed from a cube carries"
  },
  {
    label: /^pivotCacheDefinition\/cacheFields\/cacheField\/sharedItems@longText=/,
    reason:
      "`longText` says whether an item is longer than 255 characters, which the writer works out from the items"
  },
  {
    label: /^styleSheet\/(?:cellXfs|cellStyleXfs)\/xf@apply\w+=/,
    reason:
      "the `apply*` flags are written from the facets a format sets; a cell shows its own format whole whatever they say (measured, `style-inheritance.node.test.ts`)"
  },
  {
    label: /^styleSheet\/(?:borders\/border|dxfs\/dxf\/border)@outline=/,
    reason:
      "`outline` is whether a range's border is drawn round its outside, which a format of one cell cannot show"
  },
  {
    label: /\/(?:color|fgColor|bgColor)@auto="0"/,
    reason:
      'a colour that says `auto="0"` and nothing else names no colour, which is the automatic one, as `auto="1"` does'
  },
  {
    label: /^worksheet\/sheetData\/row@(?:customFormat|customHeight)=/,
    reason:
      "on a row with no `s` or no `ht`, there is no format or height for `customFormat` or `customHeight` to mark"
  },
  {
    label: /^styleSheet\/(?:cellXfs|cellStyleXfs)\/xf@(?:quotePrefix|pivotButton)=/,
    file: "chart-pivot-sample.xlsx",
    reason: "the probe reaches format 0, which the writer writes as the workbook's default format"
  },
  {
    label: /^styleSheet\/cellStyles\/cellStyle@(?:customBuiltin|hidden)=/,
    reason:
      "the probe reaches the `Normal` cell style, which the writer writes as the default style"
  },
  {
    label: /^styleSheet\/borders\/border@diagonal(?:Up|Down)=/,
    file: "unexpected-xml-node.xlsx",
    reason: "the border has no diagonal edge, so there is no line for either direction to draw"
  },
  {
    label:
      /^worksheet\/conditionalFormatting\/cfRule@(?:aboveAverage|bottom|equalAverage|percent)=/,
    file: "hyperlink-without-text.xlsx",
    reason:
      "the rule is a `cellIs`, which none of these attributes of the average and top-N rules applies to"
  },
  {
    label:
      /^worksheet\/extLst\/ext\/conditionalFormattings\/conditionalFormatting\/cfRule@(?:aboveAverage|bottom|equalAverage|percent|activePresent)=/,
    file: "relative-3d-references.excel.xlsx",
    reason:
      "the rules are expressions, which none of the average and top-N attributes applies to, and `activePresent` MUST be true only for a graphical rule with a formula (MS-XLSX 2.6.27), which these are not"
  },
  {
    label: /^styleSheet\/cellXfs\/xf\/alignment@(?:wrapText|shrinkToFit)=/,
    file: "inline-string-cells.xlsx",
    reason: "the probe reaches a format no cell, row or column of the workbook uses"
  },
  {
    label: /^styleSheet\/fonts\/font\/i@val=/,
    file: "content-type-element.xlsx",
    reason: "the probe reaches a font no format the workbook's cells use names"
  },
  {
    label: /^worksheet\/sheetViews\/sheetView@tabSelected=/,
    file: "chart-pivot-sample.xlsx",
    reason:
      "the probe reaches the active sheet's view, whose tab is selected whatever it says, as Excel selects it (`core/active-sheet.ts`)"
  }
];
const unchangedMet = new Set<(typeof UNCHANGED_EITHER_WAY)[number]>();

const PLAN = await (async () => {
  const seen = new Set<string>();
  const plan: { name: string; bytes: Uint8Array; probes: Map<ProbeKind, Probe[]> }[] = [];
  const sources: [string, () => Uint8Array | Promise<Uint8Array>][] = [
    ...CORPUS.map((file): [string, () => Uint8Array] => [
      relative(MODULE, file),
      () => new Uint8Array(readFileSync(file))
    ]),
    ["written by this library", libraryWritten]
  ];
  for (const [name, load] of sources) {
    const bytes = await load();
    // A fixture kept because it cannot be read (`invalid-xml.xlsx`, `missing-bits.xlsx`) has no reading to keep.
    if (
      !(await Workbook.read(bytes).then(
        () => true,
        () => false
      ))
    ) {
      continue;
    }
    // Scanned again by each fixture's tests: scans are deterministic, so the probes' tag indices still apply, and the
    // corpus's scans are not all held at once.
    const scanned = await scanPackage(bytes);
    const probes = new Map<ProbeKind, Probe[]>();
    for (const kind of [...EQUIVALENCE_KINDS, "boolean-negated", "optional-omitted"] as const) {
      probes.set(
        kind,
        [...scanned.parts].flatMap(([part, { tags }]) =>
          probesOf(part, tags, kind, seen, { noDefaults: isDifferentialFormat })
        )
      );
    }
    plan.push({ name, bytes, probes });
  }
  return plan;
})();

describe.each(PLAN)("$name", ({ name, bytes, probes }) => {
  let scanned: ScannedPackage;
  let original: Promise<Map<string, string>> | undefined;
  beforeAll(async () => {
    scanned = await scanPackage(bytes);
  });
  afterAll(() => {
    scanned = undefined as never;
    original = undefined;
  });
  const originalReading = () => (original ??= scanned.withProbes([]).then(semantics));

  it.each(EQUIVALENCE_KINDS)("%s reads as the original", async kind => {
    const before = await originalReading();
    const failures = await isolate(probes.get(kind)!, async batch => {
      try {
        return firstDifference(before, await semantics(await scanned.withProbes(batch)));
      } catch (error) {
        return `throws ${(error as Error).message}`;
      }
    });
    expect(describeFailures(failures)).toEqual([]);
  });

  it("a boolean turned to its opposite reads differently", async () => {
    const before = await originalReading();
    const found: string[] = [];
    for (const probe of probes.get("boolean-negated")!) {
      let after: Map<string, string>;
      try {
        after = await semantics(await scanned.withProbes([probe]));
      } catch (error) {
        found.push(`${probe.label}\n    throws ${(error as Error).message}`);
        continue;
      }
      if (firstDifference(before, after) !== undefined) {
        continue;
      }
      const unchanged = UNCHANGED_EITHER_WAY.find(
        entry =>
          entry.label.test(probe.label) && (entry.file === undefined || name.endsWith(entry.file))
      );
      if (unchanged === undefined) {
        found.push(`${probe.label}\n    reads and writes as the original: the value was not kept`);
      } else {
        unchangedMet.add(unchanged);
      }
    }
    expect(found).toEqual([]);
    // One probe at a time, so a fixture with many boolean contexts takes longer than the default allows.
  }, 600_000);

  it("every optional attribute left out still reads and saves", async () => {
    const failures = await isolate(probes.get("optional-omitted")!, async batch => {
      let wb;
      try {
        wb = await Workbook.read(await scanned.withProbes(batch));
      } catch (error) {
        return `read throws ${(error as Error).message}`;
      }
      for (const format of ["xlsx", "xlsb", "xls"] as const) {
        try {
          // XLSX expresses everything the reader takes in; the other formats may set aside what they cannot hold.
          await Workbook.toBuffer(wb, format === "xlsx" ? {} : { format, unsupported: "ignore" });
        } catch (error) {
          return `${format} save throws ${(error as Error).message}`;
        }
      }
      return undefined;
    });
    expect(describeFailures(failures)).toEqual([]);
  });
});

/**
 * The sweep reaches every schema a workbook is written in, so a fixture or a scanner that stopped typing one — and so
 * stopped probing it, in silence — fails here instead.
 */
it("meets every boolean that reads the same either way, so none is listed for nothing", () => {
  expect(
    UNCHANGED_EITHER_WAY.filter(entry => !unchangedMet.has(entry)).map(entry => entry.reason)
  ).toEqual([]);
});

it("probes the attributes of every schema a workbook is written in", () => {
  const prefixes = new Set(
    PLAN.flatMap(({ probes }) => [...probes.values()].flat().map(p => p.type.split(":")[0]))
  );
  expect([...prefixes].sort()).toEqual(expect.arrayContaining(["a", "c", "x", "x14", "xdr"]));
});
