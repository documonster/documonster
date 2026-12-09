/**
 * Builds the Word oracle fixture for `src/modules/word/__tests__/word-spellings.node.test.ts`: a document whose every
 * paragraph spells one property one way — an `ST_OnOff` as `<w:b/>`, `true`, `1`, `on`, `false`, `0` or `off`, a
 * number with a sign or a leading zero — and what Microsoft Word reports of each, read from Word itself.
 *
 * The attribute sweep (`optional-attributes.node.test.ts`) holds that every spelling the schema allows reads as the
 * one it respells. That is the schema's reading; this is Word's, which is the one a document's author saw.
 *
 * Run: `node --import @oxc-node/core/register scripts/generate-word-spelling-fixture.ts` (macOS, with Microsoft Word
 * installed and no document open in it; it asks for the Automation permission once).
 *
 * Writes, under `src/modules/word/__tests__/data/word-spellings/`:
 * - `source.docx`: the document;
 * - `word.docx`: Word's own saving of it;
 * - `word-shows.json`: for each paragraph, its label and what Word reports of the property it spells.
 */
import { execFileSync } from "node:child_process";
import { copyFileSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import process from "node:process";

import { packZipSync, unpackZipSync } from "../src/modules/archive/zip-one-shot.ts";
import { Build, Document } from "../src/modules/word/index.ts";

const OUT = join(import.meta.dirname, "../src/modules/word/__tests__/data/word-spellings");
const SANDBOX = join(
  homedir(),
  "Library/Containers/com.microsoft.Word/Data/documonster-word-spellings"
);

/** What Word is asked for each paragraph, and how: an AppleScript expression over paragraph `p`. */
const FIELDS = {
  bold: "bold of font object of text object of p",
  italic: "italic of font object of text object of p",
  strike: "strike through of font object of text object of p",
  caps: "all caps of font object of text object of p",
  smallCaps: "small caps of font object of text object of p",
  vanish: "hidden of font object of text object of p",
  size: "font size of font object of text object of p",
  keepNext: "keep with next of paragraph format of p",
  keepLines: "keep together of paragraph format of p",
  widowControl: "widow control of paragraph format of p",
  spacingAfter: "space after of paragraph format of p"
} as const;

type Field = keyof typeof FIELDS;

interface Case {
  readonly label: string;
  readonly field: Field;
  readonly rPr?: string;
  readonly pPr?: string;
}

const ON_OFF = [
  "",
  ' w:val="true"',
  ' w:val="1"',
  ' w:val="on"',
  ' w:val="false"',
  ' w:val="0"',
  ' w:val="off"'
];

const CASES: readonly Case[] = [
  ...(
    [
      ["bold", "b"],
      ["italic", "i"],
      ["strike", "strike"],
      ["caps", "caps"],
      ["smallCaps", "smallCaps"],
      ["vanish", "vanish"]
    ] as const
  ).flatMap(([field, tag]) =>
    ON_OFF.map((val): Case => ({ label: `<w:${tag}${val}/>`, field, rPr: `<w:${tag}${val}/>` }))
  ),
  ...(
    [
      ["keepNext", "keepNext"],
      ["keepLines", "keepLines"],
      ["widowControl", "widowControl"]
    ] as const
  ).flatMap(([field, tag]) =>
    ON_OFF.map((val): Case => ({ label: `<w:${tag}${val}/>`, field, pPr: `<w:${tag}${val}/>` }))
  ),
  ...["28", "+28", "028"].map((val): Case => ({
    label: `<w:sz w:val="${val}"/>`,
    field: "size",
    rPr: `<w:sz w:val="${val}"/>`
  })),
  ...["240", "+240", "0240"].map((val): Case => ({
    label: `<w:spacing w:after="${val}"/>`,
    field: "spacingAfter",
    pPr: `<w:spacing w:after="${val}"/>`
  }))
];

async function build(): Promise<Uint8Array> {
  const doc = Document.create();
  Document.addParagraph(doc, Build.textParagraph("placeholder"));
  const parts = new Map<string, Uint8Array | string>();
  for (const [name, entry] of unpackZipSync(await Document.toBuffer(doc))) {
    parts.set(name, entry.data);
  }
  const xml = new TextDecoder().decode(parts.get("word/document.xml") as Uint8Array);
  const paragraphs = CASES.map(
    ({ label, rPr, pPr }) =>
      `<w:p>${pPr === undefined ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r>${rPr === undefined ? "" : `<w:rPr>${rPr}</w:rPr>`}` +
      `<w:t xml:space="preserve">${label.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}</w:t></w:r></w:p>`
  ).join("");
  const edited = xml.replace(/<w:p\b(?:(?!<w:p\b)[\s\S])*?placeholder[\s\S]*?<\/w:p>/, paragraphs);
  if (edited === xml) {
    throw new Error("the placeholder paragraph was not found");
  }
  parts.set("word/document.xml", edited);
  return packZipSync(parts);
}

function osascript(script: string, timeout = 600_000): string {
  return execFileSync("osascript", ["-e", script], { encoding: "utf8", timeout }).trim();
}

function waitForDocument(name: string): void {
  for (let attempt = 0; attempt < 120; attempt++) {
    try {
      if (
        osascript(`tell application "Microsoft Word" to get name of document "${name}"`, 10_000) ===
        name
      ) {
        return;
      }
    } catch {
      // Not open yet.
    }
    execFileSync("sleep", ["1"]);
  }
  throw new Error(`Word did not open ${name}`);
}

function askWord(name: string): Record<string, string>[] {
  const fields = Object.entries(FIELDS);
  const script = `
tell application "Microsoft Word"
  set d to document "${name}"
  set out to ""
  repeat with i from 1 to ${CASES.length}
    set p to paragraph i of d
    set rowText to ""
${fields.map(([, expression]) => `    set rowText to rowText & ((${expression}) as text) & "|"`).join("\n")}
    set out to out & rowText & linefeed
  end repeat
  return out
end tell`;
  const lines = osascript(script).split("\n");
  return lines.slice(0, CASES.length).map(line => {
    const values = line.split("|");
    return Object.fromEntries(fields.map(([field], index) => [field, values[index]!]));
  });
}

async function main(): Promise<void> {
  mkdirSync(OUT, { recursive: true });
  writeFileSync(join(OUT, "source.docx"), await build());
  process.stdout.write(`wrote ${join(OUT, "source.docx")} (${CASES.length} paragraphs)\n`);

  rmSync(SANDBOX, { recursive: true, force: true });
  mkdirSync(SANDBOX, { recursive: true });
  const name = "documonster-word-spellings.docx";
  const path = join(SANDBOX, name);
  copyFileSync(join(OUT, "source.docx"), path);
  execFileSync("open", ["-a", "Microsoft Word", path]);
  waitForDocument(name);
  let current = name;
  try {
    const version = osascript(`tell application "Microsoft Word" to get application version`);
    const shown = askWord(name);
    const saved = join(SANDBOX, "word.docx");
    osascript(
      `tell application "Microsoft Word" to save as document "${name}" file name "${saved}" file format format document`
    );
    current = "word.docx";
    copyFileSync(saved, join(OUT, "word.docx"));
    writeFileSync(
      join(OUT, "word-shows.json"),
      `${JSON.stringify(
        {
          word: `Microsoft Word for Mac ${version}`,
          paragraphs: CASES.map((entry, index) => ({
            label: entry.label,
            field: entry.field,
            word: shown[index]![entry.field]
          }))
        },
        null,
        2
      )}\n`
    );
  } finally {
    osascript(`tell application "Microsoft Word"
  try
    close document "${current}" saving no
  end try
end tell`);
    rmSync(SANDBOX, { recursive: true, force: true });
  }
  process.stdout.write(`wrote ${join(OUT, "word.docx")} and word-shows.json\n`);
}

await main();
