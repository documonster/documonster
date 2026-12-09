import { readFileSync } from "node:fs";
import { join } from "node:path";

import { Document, Query } from "@word/index";
import type { DocxDocument, Paragraph, ParagraphProperties, Run, RunProperties } from "@word/index";
import { describe, expect, it } from "vitest";

/**
 * Every spelling of a property, read as Microsoft Word reads it. `source.docx` spells one property one way in each
 * paragraph — an `ST_OnOff` as `<w:b/>`, `true`, `1`, `on`, `false`, `0` or `off`, a number with a sign or a leading
 * zero — and `word-shows.json` is what Word reported of each (`scripts/generate-word-spelling-fixture.ts`, which also
 * saved `word.docx`, Word's own writing of the same document).
 *
 * The attribute sweep (`optional-attributes.node.test.ts`) holds this library to the schema; this holds it to Word.
 */
const DIR = join(import.meta.dirname, "data/word-spellings");
const WORD = JSON.parse(readFileSync(join(DIR, "word-shows.json"), "utf8")) as {
  readonly word: string;
  readonly paragraphs: readonly {
    readonly label: string;
    readonly field: string;
    readonly word: string;
  }[];
};

/**
 * What this library reads of `field` in `paragraph`, in Word's terms — a boolean, or points — with the styles applied,
 * since Word reports the property in effect. Word's own saving leaves widow control out where it is on and writes
 * `w:val="0"` where it is off, with nothing in the styles: absent is on, as the layout engine also reads it
 * (`layout-full.ts`). Every other flag absent is off.
 */
function libraryShows(doc: DocxDocument, paragraph: Paragraph, field: string): string {
  // A run is the child with content and no `type` of its own.
  const run = paragraph.children.find(
    (child): child is Run => !("type" in child) && "content" in child
  );
  const resolved = Query.getParagraphStyle(doc, paragraph);
  const p: ParagraphProperties = { ...resolved.paragraphProperties, ...paragraph.properties };
  const r: RunProperties | undefined =
    run === undefined
      ? undefined
      : {
          ...Query.getRunStyle(doc, run, { paragraphRunProperties: resolved.runProperties })
            .runProperties,
          ...run.properties
        };
  switch (field) {
    case "bold":
    case "italic":
    case "strike":
    case "caps":
    case "smallCaps":
    case "vanish":
      return String(r?.[field] ?? false);
    case "size":
      return r?.size === undefined ? "?" : (r.size / 2).toFixed(1);
    case "keepNext":
    case "keepLines":
      return String(p[field] ?? false);
    case "widowControl":
      return String(p.widowControl !== false);
    case "spacingAfter":
      return p.spacing?.after === undefined ? "?" : (p.spacing.after / 20).toFixed(1);
    default:
      throw new Error(`no reading for ${field}`);
  }
}

function paragraphsOf(doc: DocxDocument): readonly Paragraph[] {
  return Query.listParagraphs(doc);
}

describe(`every spelling of a property, as ${WORD.word} reads it`, () => {
  it.each(["source.docx", "word.docx"])("%s", async file => {
    const doc = await Document.read(new Uint8Array(readFileSync(join(DIR, file))));
    const paragraphs = paragraphsOf(doc);
    expect(paragraphs.length).toBeGreaterThanOrEqual(WORD.paragraphs.length);
    const found = WORD.paragraphs.flatMap(({ label, field, word }, index) => {
      const ours = libraryShows(doc, paragraphs[index]!, field);
      return ours === word ? [] : [`${label} (${field}): ${ours}, Word ${word}`];
    });
    expect(found, found.join("\n")).toEqual([]);
  });
});
