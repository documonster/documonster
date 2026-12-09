/**
 * The document half of the attribute sweep: every `.docx` the module's tests hold, rewritten one way of spelling at a
 * time from the schemas (`@test/ooxml-attribute-sweep`), must read as it did. The workbook half
 * (`excel/xlsx/__tests__/optional-attributes.node.test.ts`) says why this exists and how it works; the two share
 * everything but what a package means.
 *
 * What a document means is judged twice. The model it reads into must not change — the content tree callers build
 * from, with any XML it keeps verbatim left out of the comparison, since that is written back as it came and judged
 * there — and the `.docx` a save writes must say the same thing, compared after canonicalising both by the schemas.
 *
 * A boolean turned to its opposite must read differently — the converse of a respelling, and what catches a reader
 * that looks at whether a `<w:keepNext/>` is there and not at what its `w:val` says.
 *
 * Only the respellings are equivalences here — a boolean, a decimal, an integer written another way. Spelling a
 * default out, or leaving one out, is not: a paragraph's or a run's property states what it overrides of its style,
 * attribute by attribute (`w:spacing w:before="0"` overrides the style's spacing before; leaving it out inherits it),
 * so the schema's defaults do not say what an absent attribute means. Leaving optional attributes out is still swept,
 * for robustness.
 *
 * WordprocessingML spells its own booleans as `ST_OnOff`, which is `xsd:boolean` with `on` and `off` beside it, so
 * those are respelt too; DrawingML inside a document is `xsd:boolean` only.
 *
 * `.node` because it reads fixtures off disk, which the browser config excludes by glob.
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join, relative } from "node:path";

import { extractAll } from "@archive/unzip/extract";
import {
  canonicalXml,
  describeFailures,
  firstDifference,
  isolate,
  probesOf,
  scanPackage
} from "@test/ooxml-attribute-sweep";
import type { Probe, ProbeKind, ScannedPackage } from "@test/ooxml-attribute-sweep";
import { Build, Document } from "@word/index";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const MODULE = join(__dirname, "..");

const KINDS: readonly ProbeKind[] = ["boolean-respelled", "double-respelled", "integer-respelled"];

/** Every `.docx` the module's tests hold — but the encrypted ones, and any of a megabyte or more. */
function corpus(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true })
    .flatMap(entry => {
      const path = join(dir, entry.name);
      if (entry.isDirectory()) {
        return entry.name === "office-encrypted" ? [] : corpus(path);
      }
      return entry.name.endsWith(".docx") &&
        path.includes("__tests__") &&
        statSync(path).size < 1_000_000
        ? [path]
        : [];
    })
    .sort();
}

/**
 * A document this library writes, with what the fixtures above happen not to hold — charts, whose every flag is a
 * DrawingML `CT_Boolean`, among them: this library's output spells many of them, so each is tried somewhere.
 */
async function libraryWritten(): Promise<Uint8Array> {
  const doc = Document.create();
  const series = [
    {
      name: "s",
      categories: ["a", "b", "c"],
      values: [1, 3, 2],
      showDataLabels: true,
      trendline: { type: "linear" as const, displayEquation: true, displayRSquared: true }
    }
  ];
  for (const type of ["bar", "line", "pie", "scatter"] as const) {
    Document.addContent(
      doc,
      Build.chart({
        type,
        title: type,
        series: type === "pie" ? series.map(({ trendline: _trendline, ...rest }) => rest) : series,
        legend: "b",
        ...(type === "pie" ? {} : { valueAxis: { min: 0, max: 4, hidden: true } })
      })
    );
  }
  return Document.toBuffer(doc);
}

/**
 * The model as plain data, without what it keeps of the file to write it back — the XML it holds verbatim, and the
 * internal `_` fields that record how the file spelt what the model also reads (`_frame`): those are judged by the
 * written comparison.
 */
function plain(value: unknown): string {
  return JSON.stringify(value, (key, v) => {
    if (key.startsWith("_")) {
      return undefined;
    }
    if (v instanceof Uint8Array) {
      return `bytes:${v.length}`;
    }
    if (v instanceof Map) {
      return Object.fromEntries(v);
    }
    if (typeof v === "string" && v.trimStart().startsWith("<")) {
      return "<kept xml>";
    }
    return v;
  });
}

async function semantics(bytes: Uint8Array): Promise<Map<string, string>> {
  const doc = await Document.read(bytes);
  const out = new Map<string, string>([["model", plain(doc)]]);
  for (const [path, file] of await extractAll(await Document.toBuffer(doc))) {
    // Document properties carry the time of the save.
    if (/\.(xml|rels)$/.test(path) && !path.startsWith("docProps/")) {
      out.set(`written ${path}`, canonicalXml(new TextDecoder().decode(file.data)));
    }
  }
  return out;
}

/**
 * Booleans a library construct writes as Word writes it, whatever the file said: turning them over changes nothing,
 * and that is the construct's contract rather than a value left unread. Each must still be met, or it is stale.
 */
const WRITTEN_BY_THE_CONSTRUCT: readonly { readonly label: RegExp; readonly reason: string }[] = [
  {
    label: /^hdr\/p\/r\/rPr\/noProof@/,
    reason:
      "a watermark is read as a watermark, and its run written as Word writes one, proofing off"
  },
  {
    label: /^document\/body\/sdt\/sdtPr\/docPartObj\/docPartUnique@/,
    reason:
      "a table of contents is read as one, and its gallery entry written as Word writes one, unique"
  }
];
const constructsMet = new Set<RegExp>();

const PLAN = await (async () => {
  const seen = new Set<string>();
  const plan: { name: string; bytes: Uint8Array; probes: Map<ProbeKind, Probe[]> }[] = [];
  const sources: [string, () => Uint8Array | Promise<Uint8Array>][] = [
    ...corpus(MODULE).map((file): [string, () => Uint8Array] => [
      relative(MODULE, file),
      () => new Uint8Array(readFileSync(file))
    ]),
    ["written by this library", libraryWritten]
  ];
  for (const [name, load] of sources) {
    const bytes = await load();
    // A fixture kept because it cannot be read has no reading to keep.
    if (
      !(await Document.read(bytes).then(
        () => true,
        () => false
      ))
    ) {
      continue;
    }
    const scanned = await scanPackage(bytes);
    const probes = new Map<ProbeKind, Probe[]>();
    for (const kind of [...KINDS, "boolean-negated", "optional-omitted"] as const) {
      probes.set(
        kind,
        [...scanned.parts].flatMap(([part, { tags }]) => probesOf(part, tags, kind, seen))
      );
    }
    // A fixture whose every context an earlier one already tried has nothing to add.
    if ([...probes.values()].some(list => list.length > 0)) {
      plan.push({ name, bytes, probes });
    }
  }
  return plan;
})();

describe.each(PLAN)("$name", ({ bytes, probes }) => {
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

  it.each(KINDS)("%s reads as the original", async kind => {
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
      if (firstDifference(before, after) === undefined) {
        const construct = WRITTEN_BY_THE_CONSTRUCT.find(entry => entry.label.test(probe.label));
        if (construct === undefined) {
          found.push(
            `${probe.label}\n    reads and writes as the original: the value was not read`
          );
        } else {
          constructsMet.add(construct.label);
        }
      }
    }
    expect(found).toEqual([]);
  });

  it("every optional attribute left out still reads and saves", async () => {
    const failures = await isolate(probes.get("optional-omitted")!, async batch => {
      try {
        await Document.toBuffer(await Document.read(await scanned.withProbes(batch)));
        return undefined;
      } catch (error) {
        return `throws ${(error as Error).message}`;
      }
    });
    expect(describeFailures(failures)).toEqual([]);
  });
});

it("meets every boolean a construct writes as Word does", () => {
  expect(WRITTEN_BY_THE_CONSTRUCT.filter(entry => !constructsMet.has(entry.label))).toEqual([]);
});

it("probes the attributes of every schema a document is written in", () => {
  const prefixes = new Set(
    PLAN.flatMap(({ probes }) => [...probes.values()].flat().map(p => p.type.split(":")[0]))
  );
  expect([...prefixes].sort()).toEqual(expect.arrayContaining(["a", "c", "m", "w", "w15", "wp"]));
});
