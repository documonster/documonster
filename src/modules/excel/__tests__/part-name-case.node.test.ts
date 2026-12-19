/**
 * Part names are compared case-insensitively (OPC, ECMA-376 Part 2 §6.2.2.3), and Excel and LibreOffice open a package
 * whatever case its entries, relationship targets and content-type overrides spell a name in. Producers do vary it:
 * `xl/SharedStrings.xml` and `xl/sharedstrings.xml` are both in circulation.
 *
 * Every reader here matched names in one spelling. A package spelt otherwise was refused as "not a workbook", or lost
 * its shared strings, or — when only a relationship target differed — dropped the sheet it named, with nothing
 * reported. The gate is the whole committed corpus: each package, its names respelt, must read to what it read before.
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";

import { extractAll } from "@archive/unzip/extract";
import { createZip } from "@archive/zip/zip-bytes";
import { rowGetModel } from "@excel/core/row";
import { Cell, Stream, Workbook } from "@excel/index";
import { WorkbookReader as BrowserWorkbookReader } from "@excel/stream/workbook-reader.browser";
import { canonicalPartName } from "@excel/utils/ooxml-paths";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";

const encoder = new TextEncoder();
const decoder = new TextDecoder();

/** Every committed OOXML workbook — but the stress fixtures, which take a minute each and hold no part the others lack. */
function corpus(): string[] {
  const found: string[] = [];
  const walk = (dir: string): void => {
    for (const name of readdirSync(dir)) {
      const path = join(dir, name);
      if (statSync(path).isDirectory()) {
        // Encrypted packages are compound files, not ZIP packages: no part names to respell.
        if (name !== "office-encrypted" && name !== "node_modules") {
          walk(path);
        }
      } else if (
        /\.(xlsx|xlsm|xlsb)$/.test(name) &&
        path.includes("__tests__") &&
        statSync(path).size < 1024 * 1024
      ) {
        found.push(path);
      }
    }
  };
  walk("src");
  return found.sort();
}

type Respell = (name: string) => string;

/** How a package's names are respelt: its entries' own names, and the references to them — targets and overrides. */
interface Respelling {
  readonly entries: Respell;
  readonly references: Respell;
}

/** `bytes` with every part name — entry, internal relationship target, content-type override — respelt. */
async function respelt(bytes: Uint8Array, respelling: Respelling): Promise<Uint8Array> {
  const respell = respelling.references;
  const out: { name: string; data: Uint8Array }[] = [];
  for (const [name, { data }] of await extractAll(bytes)) {
    let text: string | undefined;
    if (/\.rels$/i.test(name)) {
      text = decoder
        .decode(data)
        .replace(/<Relationship\b[^>]*>/g, element =>
          /TargetMode="External"/.test(element)
            ? element
            : element.replace(/\bTarget="([^"]*)"/, (_match, target: string) =>
                /^[a-z][a-z0-9+.-]*:/i.test(target) ? _match : `Target="${respell(target)}"`
              )
        );
    } else if (name === "[Content_Types].xml") {
      text = decoder
        .decode(data)
        .replace(/PartName="([^"]*)"/g, (_match, part: string) => `PartName="${respell(part)}"`);
    }
    out.push({
      name: respelling.entries(name),
      data: text === undefined ? data : encoder.encode(text)
    });
  }
  return createZip(out, { noSort: true });
}

/**
 * A written package as a comparison sees it: parts by name, compared case-insensitively. Relationships and content
 * types legitimately keep a preserved part's own spelling, so they are compared in lower case and as sets; every other
 * part must be byte for byte what the original read wrote.
 */
async function written(bytes: Uint8Array): Promise<Record<string, string>> {
  const parts: Record<string, string> = {};
  for (const [name, { data }] of await extractAll(bytes)) {
    const key = name.toLowerCase();
    if (/\.rels$/.test(key) || key === "[content_types].xml") {
      const elements =
        decoder
          .decode(data)
          .toLowerCase()
          .match(/<[^>]+>/g) ?? [];
      parts[key] = elements.sort().join("\n");
    } else {
      parts[key] = Array.from(data, byte => byte.toString(16).padStart(2, "0")).join("");
    }
  }
  return parts;
}

async function readAndWrite(
  read: () => Promise<Workbook.Handle>
): Promise<Record<string, string> | { failed: string }> {
  try {
    return await written(await Workbook.toBuffer(await read(), { unsupported: "ignore" }));
  } catch (error) {
    // The same failure: an error names a part as the package spells it, so its message is compared in lower case.
    return { failed: `${(error as Error).name}: ${(error as Error).message.toLowerCase()}` };
  }
}

const upper: Respell = name => name.toUpperCase();
const lower: Respell = name => name.toLowerCase();
const RESPELLINGS: readonly (readonly [string, Respelling])[] = [
  ["upper case", { entries: upper, references: upper }],
  ["lower case", { entries: lower, references: lower }],
  // The entries as written and every reference to them in another case, which is what dropped a whole sheet.
  ["upper case in references only", { entries: name => name, references: upper }]
];

const FILES = corpus();

describe("part names compare case-insensitively", () => {
  // A package with no document properties is written with the time of the write, which two reads compared here must
  // not differ by.
  beforeAll(() => {
    vi.useFakeTimers({ toFake: ["Date"], now: Date.UTC(2026, 0, 1) });
  });
  afterAll(() => {
    vi.useRealTimers();
  });

  it("covers the corpus", () => {
    expect(FILES.length).toBeGreaterThan(50);
  });

  describe.each(RESPELLINGS)("every part name in %s", (_label, respelling) => {
    it.each(FILES)("Workbook.read reads %s as it was", async file => {
      const bytes = new Uint8Array(readFileSync(file));
      const expected = await readAndWrite(() => Workbook.read(bytes));
      const changed = await respelt(bytes, respelling);
      expect(await readAndWrite(() => Workbook.read(changed))).toEqual(expected);
      if (!file.endsWith(".xlsb")) {
        expect(await readAndWrite(() => Workbook.readStream([changed]))).toEqual(expected);
      }
    });

    it.each(FILES)("Stream.WorkbookReader reads %s as it was", async file => {
      const bytes = new Uint8Array(readFileSync(file));
      expect(await streamed(await respelt(bytes, respelling))).toEqual(await streamed(bytes));
    });
  });
});

async function streamed(
  bytes: Uint8Array,
  open: (bytes: Uint8Array) => AsyncIterable<
    AsyncIterable<unknown> & {
      name?: string;
      state?: string;
    }
  > = input => new Stream.WorkbookReader(input, { styles: "cache" })
): Promise<unknown> {
  try {
    const sheets: unknown[] = [];
    for await (const sheet of open(bytes)) {
      const rows: unknown[] = [];
      for await (const row of sheet) {
        rows.push(rowGetModel(row as Parameters<typeof rowGetModel>[0]));
      }
      sheets.push({ name: sheet.name, state: sheet.state, rows });
    }
    return sheets;
  } catch (error) {
    // The same failure: an error names a part as the package spells it, so its message is compared in lower case.
    return { failed: `${(error as Error).name}: ${(error as Error).message.toLowerCase()}` };
  }
}

const SHEETS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Kept" sheetId="1" state="hidden" r:id="rId1"/></sheets>
</workbook>`;

/** A one-sheet package whose names are given: the sheet's shared string is what tells whether its strings were read. */
function handWritten(names: {
  sheetTarget: string;
  sharedStringsEntry: string;
  sharedStringsTarget: string;
}): Promise<Uint8Array> {
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/${names.sharedStringsEntry}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`,
    "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    "xl/workbook.xml": SHEETS_XML,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${names.sheetTarget}"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="${names.sharedStringsTarget}"/>
</Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>
</worksheet>`,
    [names.sharedStringsEntry]: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>shared</t></si></sst>`
  };
  return createZip(
    Object.entries(parts).map(([name, text]) => ({ name, data: encoder.encode(text) }))
  );
}

describe("a part named in another case", () => {
  it("binds a sheet whose relationship target is spelt in another case", async () => {
    const bytes = await handWritten({
      sheetTarget: "Worksheets/Sheet1.xml",
      sharedStringsEntry: "xl/sharedStrings.xml",
      sharedStringsTarget: "sharedStrings.xml"
    });
    const ws = Workbook.getWorksheet(await Workbook.read(bytes), "Kept");
    expect(ws?.state).toBe("hidden");
    expect(ws && Cell.getValue(ws, "A1")).toBe("shared");
  });

  it.each(["xl/SharedStrings.xml", "xl/sharedstrings.xml"])(
    "reads the shared strings of %s",
    async entry => {
      const bytes = await handWritten({
        sheetTarget: "worksheets/sheet1.xml",
        sharedStringsEntry: entry,
        sharedStringsTarget: entry.slice("xl/".length)
      });
      const ws = Workbook.getWorksheet(await Workbook.read(bytes), "Kept");
      expect(ws && Cell.getValue(ws, "A1")).toBe("shared");
      const readers = [new Stream.WorkbookReader(bytes), new BrowserWorkbookReader(bytes)] as const;
      for (const reader of readers) {
        const values: unknown[] = [];
        for await (const sheet of reader) {
          for await (const row of sheet) {
            values.push(rowGetModel(row as Parameters<typeof rowGetModel>[0])?.cells?.[0]?.value);
          }
          expect([sheet.name, sheet.state]).toEqual(["Kept", "hidden"]);
        }
        expect(values).toEqual(["shared"]);
      }
    }
  );

  it.each([
    ["whose names differ only in case", (name: string) => name.toUpperCase()],
    ["of one name", (name: string) => name]
  ])("refuses a package with two parts %s, on every read", async (_label, second) => {
    // Reading either copy would silently lose the other; the buffered readers used to keep whichever the ZIP listed
    // last, and the streamed ones read both.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
    for (const format of ["xlsx", "xlsb"] as const) {
      const parts = await extractAll(await Workbook.toBuffer(wb, { format }));
      const sheet = `xl/worksheets/sheet1.${format === "xlsx" ? "xml" : "bin"}`;
      const bytes = await createZip(
        [
          ...[...parts].map(([name, { data }]) => ({ name, data })),
          { name: second(sheet), data: parts.get(sheet)!.data }
        ],
        { noSort: true }
      );
      const refusal = { name: "ExcelPackageError", reason: "damaged" };
      await expect(Workbook.read(bytes)).rejects.toMatchObject(refusal);
      if (format === "xlsx") {
        await expect(Workbook.readStream([bytes])).rejects.toMatchObject(refusal);
      }
      for (const open of [
        (input: Uint8Array) => new Stream.WorkbookReader(input),
        (input: Uint8Array) => new BrowserWorkbookReader(input)
      ]) {
        await expect(
          (async () => {
            for await (const ws of open(bytes)) {
              for await (const _row of ws) {
                // drained
              }
            }
          })()
        ).rejects.toMatchObject(refusal);
      }
    }
  });
});

describe("an error naming a part", () => {
  it("names it as the package spells it, in every reader", async () => {
    // Reading `XL/WORKSHEETS/SHEET1.XML` as `xl/worksheets/sheet1.xml` is the reader's business; the caller looking for
    // the part that failed looks for what the file holds.
    const bytes = await respelt(
      new Uint8Array(readFileSync("src/modules/excel/stream/__tests__/data/invalid-xml.xlsx")),
      { entries: upper, references: upper }
    );
    const failure = { name: "XlsxParseError", context: "XL/WORKSHEETS/SHEET1.XML" };
    await expect(Workbook.read(bytes)).rejects.toMatchObject(failure);
    await expect(Workbook.readStream([bytes])).rejects.toMatchObject(failure);
    await expect(
      (async () => {
        for await (const ws of new Stream.WorkbookReader(bytes)) {
          for await (const _row of ws) {
            // drained
          }
        }
      })()
    ).rejects.toMatchObject(failure);
  });
});

describe("canonicalPartName", () => {
  it.each([
    ["XL/WORKSHEETS/SHEET1.XML", "xl/worksheets/sheet1.xml"],
    ["/xl/SharedStrings.xml", "xl/sharedStrings.xml"],
    ["xl/worksheets/_RELS/Sheet01.xml.RELS", "xl/worksheets/_rels/sheet01.xml.rels"],
    ["[CONTENT_TYPES].XML", "[Content_Types].xml"],
    ["_RELS/.RELS", "_rels/.rels"],
    ["xl/drawings/VMLDRAWINGHF2.vml", "xl/drawings/vmlDrawingHF2.vml"],
    ["XL/PIVOTCACHE/PIVOTCACHEDEFINITION1.XML", "xl/pivotCache/pivotCacheDefinition1.xml"]
  ])("spells %s as %s", (path, expected) => {
    expect(canonicalPartName(path)).toBe(expected);
  });

  it("keeps a name that is not one of the package's words as the package spells it", () => {
    expect(canonicalPartName("XL/MEDIA/Image1.PNG")).toBe("xl/media/Image1.PNG");
    expect(canonicalPartName("customXml/Item1.xml")).toBe("customXml/Item1.xml");
  });
});
