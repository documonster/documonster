/**
 * OPC lets a package name its parts anything: a part is a worksheet because the workbook relates to it as one — and
 * declares it one in `[Content_Types].xml` — not because it is called `xl/worksheets/sheet1.xml`.
 *
 * The readers recognised parts by the names Excel gives them. A package naming them otherwise read as a workbook with
 * no sheets, or none of its strings, or was refused as no workbook at all, and nothing reported it. The gate is the
 * committed corpus with every part moved to a name no reader knows, and every reference to it rewritten: each must
 * read to what it read before.
 */
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { extractAll } from "@archive/unzip/extract";
import { createZip } from "@archive/zip/zip-bytes";
import { expectValidXlsx } from "@excel/__tests__/helpers/expect-valid-xlsx";
import { rowGetModel } from "@excel/core/row";
import { Cell, Stream, Workbook, Worksheet } from "@excel/index";
import { WorkbookReader as BrowserWorkbookReader } from "@excel/stream/workbook-reader.browser";
import { relativeRelTarget, resolveRelTarget } from "@excel/utils/ooxml-paths";
import { iterateInterpretableRecords } from "@excel/xlsb/binary";
import { recordSpec } from "@excel/xlsb/spec/records";
import { Readable } from "@stream";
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
        // Encrypted packages are compound files, not ZIP packages: no part names to move.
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

const isRelationships = (name: string): boolean => /(^|\/)_rels\/[^/]*\.rels$/.test(name);
const ownerOf = (rels: string): string => rels.replace(/(^|\/)_rels\/([^/]*)\.rels$/, "$1$2");
const relationshipsOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};
const directoryOf = (part: string): string => part.slice(0, part.lastIndexOf("/") + 1);

/** Every part but `[Content_Types].xml` to a name no reader knows — two directories deep or one, so depths change. */
function anywhere(name: string, index: number): string {
  return `${index % 2 ? "pkg/a" : "pkg/b/c"}/item_${index}${name.slice(name.lastIndexOf("."))}`;
}

/**
 * `bytes` with parts moved to the names `rename` gives them (`undefined` to keep one), each with its relationships part
 * beside it and every internal target and content-type override rewritten to match.
 */
async function moved(
  bytes: Uint8Array,
  rename: (name: string, index: number) => string | undefined = anywhere
): Promise<Uint8Array> {
  const parts = await extractAll(bytes);
  const names = new Map<string, string>();
  [...parts.keys()]
    .filter(name => !isRelationships(name) && name !== "[Content_Types].xml")
    .forEach((name, index) => {
      const to = rename(name, index);
      if (to !== undefined) {
        names.set(name, to);
      }
    });
  const to = (part: string): string => names.get(part) ?? part;
  const out: { name: string; data: Uint8Array }[] = [];
  for (const [name, { data }] of parts) {
    if (isRelationships(name)) {
      const owner = ownerOf(name);
      const text = decoder.decode(data).replace(/<Relationship\b[^>]*>/g, element =>
        /TargetMode="External"/.test(element)
          ? element
          : element.replace(/\bTarget="([^"]*)"/, (match, target: string) => {
              const part = resolveRelTarget(directoryOf(owner), target);
              return /^[a-z][a-z0-9+.-]*:/i.test(target) || !names.has(part)
                ? match
                : `Target="${relativeRelTarget(directoryOf(to(owner)), to(part))}"`;
            })
      );
      out.push({
        name: owner === "" ? name : relationshipsOf(to(owner)),
        data: encoder.encode(text)
      });
    } else if (name === "[Content_Types].xml") {
      const text = decoder
        .decode(data)
        .replace(
          /PartName\s*=\s*"\/([^"]*)"/g,
          (_match, part: string) => `PartName="/${to(part)}"`
        );
      out.push({ name, data: encoder.encode(text) });
    } else {
      out.push({ name: to(name), data });
    }
  }
  return createZip(out, { noSort: true });
}

/** `bytes` with `[Content_Types].xml` as its last entry, which OPC allows and a streamed read learns from last. */
async function contentTypesLast(bytes: Uint8Array): Promise<Uint8Array> {
  const parts = [...(await extractAll(bytes))].map(([name, { data }]) => ({ name, data }));
  return createZip(
    [
      ...parts.filter(part => part.name !== "[Content_Types].xml"),
      ...parts.filter(part => part.name === "[Content_Types].xml")
    ],
    { noSort: true }
  );
}

/** FNV-1a: what a part holds, without the name it is held under. */
function digest(data: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (const byte of data) {
    hash = Math.imul(hash ^ byte, 0x01000193) >>> 0;
  }
  return `${data.length}:${hash.toString(16)}`;
}

/**
 * A read written back, as a comparison sees it: what each part holds, by content. Preserved parts keep the names the
 * package gave them, and the relationships and content types that name them follow, so neither is compared by name.
 */
async function written(read: () => Promise<Workbook.Handle>): Promise<string[] | "failed"> {
  let bytes: Uint8Array;
  try {
    bytes = await Workbook.toBuffer(await read(), { unsupported: "ignore" });
  } catch {
    // A package that cannot be read cannot be either way; the part its error names is the one the package named.
    return "failed";
  }
  const out: string[] = [];
  for (const [name, { data }] of await extractAll(bytes)) {
    if (!isRelationships(name) && name !== "[Content_Types].xml") {
      out.push(digest(data));
    }
  }
  return out.sort();
}

interface StreamedReader extends AsyncIterable<
  AsyncIterable<unknown> & { name?: string; state?: string; sheetNo?: number }
> {
  getHyperlinkReader(sheetNo: number): { hyperlinks?: unknown } | undefined;
}

/** What a streamed read hands out: each sheet's name, state and rows, and the hyperlinks its relationships carry. */
async function streamed(open: () => StreamedReader): Promise<unknown> {
  try {
    const reader = open();
    const sheets: { name?: string; state?: string; sheetNo?: number; rows: unknown[] }[] = [];
    for await (const sheet of reader) {
      const rows: unknown[] = [];
      for await (const row of sheet) {
        rows.push(rowGetModel(row as Parameters<typeof rowGetModel>[0]));
      }
      sheets.push({ name: sheet.name, state: sheet.state, sheetNo: sheet.sheetNo, rows });
    }
    return sheets.map(({ sheetNo, ...sheet }) => ({
      ...sheet,
      hyperlinks: reader.getHyperlinkReader(sheetNo!)?.hyperlinks
    }));
  } catch {
    return "failed";
  }
}

const FILES = corpus();

describe("parts are told by their relationships, not their names", () => {
  // A package with no document properties is written with the time of the write, which two reads compared here must
  // not differ by.
  let directory = "";
  beforeAll(() => {
    vi.useFakeTimers({ toFake: ["Date"], now: Date.UTC(2026, 0, 1) });
    directory = mkdtempSync(join(tmpdir(), "documonster-part-names-"));
  });
  afterAll(() => {
    vi.useRealTimers();
    rmSync(directory, { recursive: true, force: true });
  });

  it("covers the corpus", () => {
    expect(FILES.length).toBeGreaterThan(50);
  });

  it.each(FILES)("Workbook.read reads %s as it was", async file => {
    const bytes = new Uint8Array(readFileSync(file));
    const expected = await written(() => Workbook.read(bytes));
    const changed = await moved(bytes);
    expect(await written(() => Workbook.read(changed))).toEqual(expected);
    if (!file.endsWith(".xlsb")) {
      expect(await written(() => Workbook.readStream([changed]))).toEqual(expected);
    }
  });

  it.each(FILES)("Stream.WorkbookReader reads %s as it was", async file => {
    const bytes = new Uint8Array(readFileSync(file));
    // With the content types last as well. Bytes and a file are read ahead for them; a stream holds the parts it
    // cannot tell until they arrive — spooled to a file in Node, in memory in a browser — and reads them after.
    const changed = await contentTypesLast(await moved(bytes));
    const path = join(directory, "moved.xlsx");
    writeFileSync(path, changed);
    const options = { styles: "cache", hyperlinks: "cache" } as const;
    const expected = await streamed(() => new Stream.WorkbookReader(bytes, options));
    for (const open of [
      () => new Stream.WorkbookReader(changed, options),
      () => new Stream.WorkbookReader(path, options),
      () => new Stream.WorkbookReader(Readable.from([changed]), options),
      () => new BrowserWorkbookReader(changed, options),
      () => new BrowserWorkbookReader(new Blob([changed.slice()]).stream(), options)
    ]) {
      expect(await streamed(open as () => StreamedReader)).toEqual(expected);
    }
  });
});

describe("a part named otherwise", () => {
  it("is not taken for a workbook by the relationship every Office document has", async () => {
    // The main part of a `.docx` is reached by the same `officeDocument` relationship; only its content type says it is
    // not a workbook, and reading it as one would answer the wrong file with nonsense rather than an error.
    const bytes = await createZip(
      Object.entries({
        "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
        "_rels/.rels": `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
        "word/document.xml": `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`
      }).map(([name, text]) => ({ name, data: encoder.encode(text) }))
    );
    const refusal = { name: "ExcelPackageError", reason: "not-a-workbook" };
    await expect(Workbook.read(bytes)).rejects.toMatchObject(refusal);
    await expect(Workbook.readStream([bytes])).rejects.toMatchObject(refusal);
  });

  it.each([
    [
      "a chart's style and colours",
      (name: string) => /^xl\/charts\/(?:style|colors)1\.xml$/.test(name),
      (name: string) => name.replace("1.xml", "9.xml")
    ],
    [
      "a pivot cache's records",
      (name: string) => name === "xl/pivotCache/pivotCacheRecords1.xml",
      () => "xl/pivotCache/pivotCacheRecords9.xml"
    ]
  ])(
    "pairs %s with the part that relates to them, not the one of their number",
    async (_label, isMoved, to) => {
      // Excel numbers these after the part they belong to, and the reader paired them by that number: a package
      // numbering them otherwise lost them, or gave them to another chart or cache.
      const bytes = new Uint8Array(
        readFileSync("src/modules/excel/__tests__/data/chart-pivot-sample.xlsx")
      );
      const renumbered = await moved(bytes, name => (isMoved(name) ? to(name) : undefined));
      expect(await written(() => Workbook.read(renumbered))).toEqual(
        await written(() => Workbook.read(bytes))
      );
      // And written so that what relates to them still reaches them.
      await expectValidXlsx(await Workbook.toBuffer(await Workbook.read(renumbered)));
    }
  );

  it("pairs a sheet with the threaded comments its relationship names, not the ones of its number", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "Plain");
    const ws = Workbook.addWorksheet(wb, "Discussed");
    Cell.setValue(ws, "A1", "x");
    const personId = Workbook.registerPerson(wb, "Alice", {
      userId: "a@example.com",
      providerId: "AD"
    });
    ws.threadedComments.push({
      ref: "A1",
      comment: {
        id: "{11111111-1111-1111-1111-111111111111}",
        personId,
        date: "2024-01-01T10:00:00Z",
        text: "Why?"
      }
    });
    const renumbered = await moved(await Workbook.toBuffer(wb), name =>
      /^xl\/threadedComments\/threadedComment\d+\.xml$/.test(name)
        ? "xl/threadedComments/threadedComment1.xml"
        : undefined
    );
    const [plain, discussed] = Workbook.listWorksheets(await Workbook.read(renumbered));
    expect(plain!.threadedComments).toEqual([]);
    expect(discussed!.threadedComments.map(entry => entry.comment.text)).toEqual(["Why?"]);
  });
});

/** `bytes`, its entries in the order `order` puts them in. */
async function reordered(
  bytes: Uint8Array,
  order: (names: string[]) => string[]
): Promise<Uint8Array> {
  const parts = await extractAll(bytes);
  return createZip(
    order([...parts.keys()]).map(name => ({ name, data: parts.get(name)!.data })),
    { noSort: true }
  );
}

/** A one-sheet workbook whose sheet, `rows` long, comes after everything it needs, and its content types last. */
async function sheetAfterItsPrerequisites(rows: number): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  for (let row = 1; row <= rows; row++) {
    Cell.setValue(ws, `A${row}`, `value ${row}`);
  }
  return reordered(await Workbook.toBuffer(wb), names => {
    const sheets = names.filter(name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name));
    const rest = names.filter(name => !sheets.includes(name) && name !== "[Content_Types].xml");
    return [...rest, ...sheets, "[Content_Types].xml"];
  });
}

async function rowsOf(reader: AsyncIterable<AsyncIterable<unknown>>): Promise<number> {
  let rows = 0;
  for await (const sheet of reader) {
    for await (const _row of sheet) {
      rows++;
    }
  }
  return rows;
}

describe("a stream read whose content types come last", () => {
  it("holds no part Excel names, so nothing is spooled", async () => {
    // A part with one of Excel's names is the kind its name says, and the reader does not read most kinds: holding
    // them until the content types arrived spooled a package's drawings, charts and macros only to drop them.
    const bytes = await sheetAfterItsPrerequisites(50);
    for (const open of [
      () => new Stream.WorkbookReader(Readable.from([bytes]), { maxBufferedWorksheetBytes: 1 }),
      () =>
        new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), {
          maxBufferedWorksheetBytes: 1
        })
    ]) {
      expect(await rowsOf(open())).toBe(50);
    }
  });

  it("refuses a held part past maxBufferedWorksheetBytes, as it refuses a spooled sheet", async () => {
    // A held part that failed to spool reached nothing listening: the process died, or the sheet read from it never
    // ended. It is the read's failure.
    const bytes = await contentTypesLast(await moved(await sheetAfterItsPrerequisites(200)));
    for (const open of [
      () => new Stream.WorkbookReader(Readable.from([bytes]), { maxBufferedWorksheetBytes: 2000 }),
      () =>
        new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), {
          maxBufferedWorksheetBytes: 2000
        })
    ]) {
      await expect(rowsOf(open())).rejects.toThrow(/exceeds limit/);
    }
  });

  it("refuses a part past maxBufferedWorksheetBytes that arrives in pieces, rather than waiting forever", async () => {
    // Past the limit, the spool file was closed and the part left half-read: the walk could not move past it, and
    // the read never ended. A part large enough to be inflated in pieces, held or waiting.
    const waiting = await sheetAfterItsPrerequisites(20_000);
    const reorderedFirst = await reordered(waiting, names => [
      ...names.filter(name => /worksheets\/sheet1\.xml$/.test(name)),
      ...names.filter(name => !/worksheets\/sheet1\.xml$/.test(name))
    ]);
    const held = await contentTypesLast(await moved(waiting));
    for (const bytes of [reorderedFirst, held]) {
      for (const open of [
        () =>
          new Stream.WorkbookReader(Readable.from([bytes]), { maxBufferedWorksheetBytes: 100_000 }),
        () =>
          new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), {
            maxBufferedWorksheetBytes: 100_000
          })
      ]) {
        await expect(rowsOf(open())).rejects.toThrow(/exceeds limit/);
      }
    }
  });
});

describe("a stream read told by the relationships", () => {
  it("holds no part they do not name, whatever it is called", async () => {
    // The workbook's relationships name every part a stream reads; once they are read, a part they do not name is not
    // one, so a package naming its drawings and charts as Excel never would, its content types last, holds nothing.
    const source = new Uint8Array(
      readFileSync("src/modules/excel/__tests__/data/chart-pivot-sample.xlsx")
    );
    const first = (name: string): number =>
      name === "_rels/.rels"
        ? 0
        : name === "xl/workbook.xml"
          ? 1
          : name === "xl/_rels/workbook.xml.rels"
            ? 2
            : /^xl\/(?:sharedStrings|styles|theme\/theme\d+)\.xml$/.test(name)
              ? 3
              : name === "[Content_Types].xml"
                ? 6
                : /^xl\/worksheets\/sheet\d+\.xml$/.test(name)
                  ? 5
                  : 4;
    const ordered = await reordered(source, names =>
      [...names].sort((a, b) => first(a) - first(b))
    );
    const bytes = await moved(ordered, (name, index) =>
      name === "xl/workbook.xml" ? undefined : anywhere(name, index)
    );
    const read = (input: Uint8Array, limit?: number): Promise<unknown> =>
      streamed(
        () =>
          new Stream.WorkbookReader(Readable.from([input]), {
            hyperlinks: "cache",
            ...(limit === undefined ? {} : { maxBufferedWorksheetBytes: limit })
          }) as unknown as StreamedReader
      );
    const expected = await read(source);
    expect(expected).not.toBe("failed");
    expect(await read(bytes, 1)).toEqual(expected);
  });
});

describe("a spooled part a caller leaves part-way", () => {
  it("is released: its read-back stream closed and its directory removed", async () => {
    // Removing the directory while the stream reading the spool back was still open left the descriptor behind, and
    // on Windows the directory with it.
    const { useFs } = await import("@utils/fs");
    const fs = await import("node:fs");
    const directories: string[] = [];
    const readers: { closed: boolean }[] = [];
    useFs({
      ...fs,
      mkdtempSync: ((prefix: string) => {
        const made = fs.mkdtempSync(prefix);
        directories.push(made);
        return made;
      }) as typeof fs.mkdtempSync,
      createReadStream: ((path: string, options?: object) => {
        const stream = fs.createReadStream(path, options as never);
        readers.push(stream);
        return stream;
      }) as typeof fs.createReadStream
    });
    try {
      // A sheet held until its content types arrive, then replayed from its spool — and left after one row.
      const bytes = await contentTypesLast(await moved(await sheetAfterItsPrerequisites(5000)));
      for await (const sheet of new Stream.WorkbookReader(Readable.from([bytes]))) {
        for await (const _row of sheet) {
          break;
        }
        break;
      }
      expect(readers.length).toBeGreaterThan(0);
      expect(readers.every(reader => reader.closed)).toBe(true);
      expect(directories.length).toBeGreaterThan(0);
      expect(directories.filter(directory => fs.existsSync(directory))).toEqual([]);
    } finally {
      useFs();
    }
  });
});

describe("a held sheet a caller passes over", () => {
  it("lets its spool go then, not when the read ends", async () => {
    // Replayed in the walk and passed over unread, its spool was let go only once the whole read was over.
    const { useFs } = await import("@utils/fs");
    const fs = await import("node:fs");
    const directories: string[] = [];
    useFs({
      ...fs,
      mkdtempSync: ((prefix: string) => {
        const made = fs.mkdtempSync(prefix);
        directories.push(made);
        return made;
      }) as typeof fs.mkdtempSync
    });
    try {
      const wb = Workbook.create();
      for (const name of ["S1", "S2", "S3"]) {
        const ws = Workbook.addWorksheet(wb, name);
        for (let row = 1; row <= 2000; row++) {
          Cell.setValue(ws, `A${row}`, `${name} ${row}`);
        }
      }
      // Named as Excel never would and first, held until the workbook's relationships — which come after everything
      // the sheets need — tell what they are; read from their spools then, in the walk.
      const renamed = await moved(await Workbook.toBuffer(wb), name =>
        /worksheets\/sheet\d\.xml$/.test(name)
          ? name.replace("xl/worksheets/sheet", "data/part")
          : undefined
      );
      const rels = "xl/_rels/workbook.xml.rels";
      const bytes = await reordered(renamed, names => [
        ...names.filter(name => name.startsWith("data/")),
        ...names.filter(
          name => !name.startsWith("data/") && name !== rels && name !== "[Content_Types].xml"
        ),
        rels,
        "[Content_Types].xml"
      ]);
      const existing = (): number =>
        directories.filter(directory => fs.existsSync(directory)).length;
      let handedOut = 0;
      for await (const _sheet of new Stream.WorkbookReader(Readable.from([bytes]))) {
        // Each sheet passed over has let its spool go by the time the next is handed out.
        const still = 3 - handedOut;
        await vi.waitFor(() => expect(existing()).toBe(still), { timeout: 2000 });
        handedOut++;
      }
      expect(handedOut).toBe(3);
      expect(directories).toHaveLength(3);
    } finally {
      useFs();
    }
  });
});

describe("a part no relationship binds", () => {
  it("is no sheet of the workbook, in any reader", async () => {
    // The buffered reader drops a worksheet part no `<sheet>` binds, as Excel ignores it; the stream handed it out as a
    // sheet named `SheetN` — and one told by its content type alone, numbered `0`, clashing with every other.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "Bound"), "A1", "x");
    const parts = await extractAll(await Workbook.toBuffer(wb));
    const sheet = parts.get("xl/worksheets/sheet1.xml")!.data;
    const types = decoder
      .decode(parts.get("[Content_Types].xml")!.data)
      .replace(
        "</Types>",
        `<Override PartName="/data/loose.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet7.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`
      );
    const bytes = await createZip(
      [
        ...[...parts]
          .filter(([name]) => name !== "[Content_Types].xml")
          .map(([name, { data }]) => ({ name, data })),
        { name: "[Content_Types].xml", data: encoder.encode(types) },
        { name: "data/loose.xml", data: sheet },
        { name: "xl/worksheets/sheet7.xml", data: sheet }
      ],
      { noSort: true }
    );
    expect(
      Workbook.listWorksheets(await Workbook.read(bytes)).map(ws => Worksheet.getName(ws))
    ).toEqual(["Bound"]);
    for (const open of [
      () => new Stream.WorkbookReader(bytes),
      () => new BrowserWorkbookReader(bytes)
    ]) {
      const names: string[] = [];
      for await (const ws of open()) {
        for await (const _row of ws) {
          // drained
        }
        names.push(ws.name);
      }
      expect(names).toEqual(["Bound"]);
    }
  });
});

describe("an error in a part read under Excel's name", () => {
  it("names the part as the package named it when it holds no worksheet", async () => {
    // Refused with the name it was read under, and without the part's name before the message, as no other is.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
    const entries = await extractAll(
      await moved(await Workbook.toBuffer(wb), name =>
        name === "xl/worksheets/sheet1.xml" ? "xl/data/s.xml" : undefined
      )
    );
    const bytes = await createZip(
      [...entries].map(([name, { data }]) => ({
        name,
        data: name === "xl/data/s.xml" ? encoder.encode("<foo/>") : data
      })),
      { noSort: true }
    );
    await expect(Workbook.read(bytes)).rejects.toMatchObject({
      name: "XlsxParseError",
      context: "xl/data/s.xml",
      message: expect.stringMatching(/^xl\/data\/s\.xml: /)
    });
  });

  it("names the part as the package named it when the parts are reconciled", async () => {
    // A shared-string index past the table is found reconciling the sheet with the strings, after the walk — and was
    // reported under the name the sheet was read as.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "text");
    const entries = await extractAll(
      await moved(await Workbook.toBuffer(wb), name =>
        name === "xl/worksheets/sheet1.xml" ? "xl/data/grid.xml" : undefined
      )
    );
    const bytes = await createZip(
      [...entries].map(([name, { data }]) => ({
        name,
        data:
          name === "xl/data/grid.xml"
            ? encoder.encode(decoder.decode(data).replace("<v>0</v>", "<v>99</v>"))
            : data
      })),
      { noSort: true }
    );
    expect(decoder.decode(entries.get("xl/data/grid.xml")!.data)).toContain("<v>0</v>");
    const error = await Workbook.read(bytes).then(
      () => undefined,
      (failure: unknown) => failure as { name?: string; message?: string }
    );
    expect(error?.name).toBe("XlsxParseError");
    expect(error?.message).toMatch(/^xl\/data\/grid\.xml: /);
  });

  it("names the part as the package named it", async () => {
    // A part read under a name the reader chose would send the caller looking for a part the file does not have.
    const source = new Uint8Array(
      readFileSync("src/modules/excel/xlsb/__tests__/data/single.excel.xlsb")
    );
    const entries = await extractAll(
      await moved(source, name =>
        name === "xl/worksheets/sheet1.bin" ? "pkg/Data.bin" : undefined
      )
    );
    // A row past the sheet's last, which the reader refuses as the part's parse error.
    const sheet = entries.get("pkg/Data.bin")!.data;
    for (const record of iterateInterpretableRecords(sheet, "s")) {
      if (recordSpec(record.id)?.name === "BrtRowHdr") {
        new DataView(record.payload.buffer, record.payload.byteOffset).setUint32(
          0,
          0x44000000,
          true
        );
      }
    }
    const bytes = await createZip(
      [...entries].map(([name, { data }]) => ({ name, data })),
      { noSort: true }
    );
    await expect(Workbook.read(bytes)).rejects.toMatchObject({
      name: "XlsbParseError",
      part: "pkg/Data.bin"
    });
  });
});

describe("a package that is no XLSX workbook", () => {
  it("is refused as one before any of its parts fails to read as a workbook's", async () => {
    // Its declarations say what it is; a `.docx` whose properties part is damaged was reported as that part's
    // `XlsxParseError` rather than as no workbook.
    const bytes = await createZip(
      Object.entries({
        "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
        "_rels/.rels": `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
        "docProps/core.xml": "<cp:coreProperties",
        "word/document.xml": `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`
      }).map(([name, text]) => ({ name, data: encoder.encode(text) })),
      { noSort: true }
    );
    await expect(Workbook.read(bytes)).rejects.toMatchObject({
      name: "ExcelPackageError",
      reason: "not-a-workbook"
    });
  });
});

/** Every sheet a streamed read hands out, by name, in Node and in the browser variant. */
async function streamedSheetNames(
  bytes: Uint8Array,
  options: { maxBufferedWorksheetBytes?: number } = {}
): Promise<string[][]> {
  const names: string[][] = [];
  for (const open of [
    () => new Stream.WorkbookReader(Readable.from([bytes]), options),
    () => new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), options)
  ]) {
    const read: string[] = [];
    for await (const ws of open()) {
      for await (const _row of ws) {
        // drained
      }
      read.push(ws.name);
    }
    names.push(read);
  }
  return names;
}

describe("a sheet a stream reads after the walk", () => {
  it("is read as the container the walk told it was, whatever its extension", async () => {
    // Spooled until the shared strings arrive, a binary sheet named without `.bin` was replayed through the XML reader,
    // which bound it to no `<sheet>` and dropped it — with no error.
    const source = new Uint8Array(
      readFileSync("src/modules/excel/xlsb/__tests__/data/single-cells.excel.xlsb")
    );
    const renamed = await moved(source, name =>
      name === "xl/worksheets/sheet1.bin" ? "xl/worksheets/data" : undefined
    );
    const bytes = await reordered(renamed, names => [
      ...names.filter(name => !/(?:sharedStrings|styles)\.bin$/.test(name)),
      ...names.filter(name => /(?:sharedStrings|styles)\.bin$/.test(name))
    ]);
    const expected = Workbook.listWorksheets(await Workbook.read(bytes)).map(ws =>
      Worksheet.getName(ws)
    );
    expect(expected.length).toBe(1);
    expect(await streamedSheetNames(bytes)).toEqual([expected, expected]);
  });

  it("is counted once against maxBufferedWorksheetBytes, held and then waiting", async () => {
    // A held sheet that still waited when it was told was spooled a second time, and charged twice. One of numbers has
    // no shared strings to read, so it waits until the walk is over.
    const wb = Workbook.create();
    const sheet = Workbook.addWorksheet(wb, "S");
    for (let row = 1; row <= 400; row++) {
      Cell.setValue(sheet, `A${row}`, row);
    }
    const written = await Workbook.toBuffer(wb);
    const parts = await extractAll(written);
    expect([...parts.keys()].some(name => /sharedStrings/.test(name))).toBe(false);
    const sheetBytes = parts.get("xl/worksheets/sheet1.xml")!.data.length;
    const bytes = await contentTypesLast(
      await moved(written, name => (/sheet1\.xml$/.test(name) ? "data/part.xml" : undefined))
    );
    expect(await streamedSheetNames(bytes, { maxBufferedWorksheetBytes: sheetBytes + 64 })).toEqual(
      [["S"], ["S"]]
    );
  });
});

describe("a sheet whose relationship spells its name in another case", () => {
  it("is bound in every reader, though its name is not one Excel gives", async () => {
    // The workbook's relationships are read before the parts they name, so a name only the entry spells cannot be
    // respelt to it then: the stream looked the sheet up by its own spelling, found nothing, and dropped it.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
    const bytes = await moved(await Workbook.toBuffer(wb), name =>
      /sheet1\.xml$/.test(name) ? "xl/worksheets/data.xml" : undefined
    );
    const parts = await extractAll(bytes);
    const rels = "xl/_rels/workbook.xml.rels";
    const respelt = await createZip(
      [...parts].map(([name, { data }]) => ({
        name,
        data:
          name === rels
            ? encoder.encode(
                decoder.decode(data).replace("worksheets/data.xml", "worksheets/DATA.xml")
              )
            : data
      })),
      { noSort: true }
    );
    expect(
      Workbook.listWorksheets(await Workbook.read(respelt)).map(ws => Worksheet.getName(ws))
    ).toEqual(["S"]);
    expect(await streamedSheetNames(respelt)).toEqual([["S"], ["S"]]);
  });
});

describe("the relationships of a sheet nothing binds", () => {
  it("give their hyperlinks to no sheet", async () => {
    // A stale `sheet1.xml` and its relationships beside a bound sheet named otherwise, which the stream numbers 1:
    // matched by name, the stale links became the bound sheet's.
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "Bound");
    Cell.setValue(ws, "A1", { text: "link", hyperlink: "https://example.com/bound" });
    const parts = await extractAll(
      await moved(await Workbook.toBuffer(wb), name =>
        /worksheets\/sheet1\.xml$/.test(name) ? "data/bound.xml" : undefined
      )
    );
    const stale = encoder.encode(
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/stale" TargetMode="External"/></Relationships>`
    );
    const bytes = await createZip(
      [
        ...[...parts].map(([name, { data }]) => ({ name, data })),
        { name: "xl/worksheets/sheet1.xml", data: parts.get("data/bound.xml")!.data },
        { name: "xl/worksheets/_rels/sheet1.xml.rels", data: stale }
      ],
      { noSort: true }
    );
    const reader = new Stream.WorkbookReader(bytes, { hyperlinks: "cache" });
    const links: unknown[] = [];
    for await (const sheet of reader) {
      for await (const _row of sheet) {
        // drained
      }
      links.push(
        Object.values(reader.getHyperlinkReader(sheet.sheetNo)?.hyperlinks ?? {}).map(
          link => link.target
        )
      );
    }
    expect(links).toEqual([["https://example.com/bound"]]);
  });
});

describe("a stream read of damaged package declarations", () => {
  it("is refused, as the buffered read refuses it", async () => {
    // A stream used to drain `[Content_Types].xml` and `_rels/.rels` unread; it reads both now, to tell what each part
    // is, and refuses them damaged as `Workbook.read` does.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
    const parts = await extractAll(await Workbook.toBuffer(wb));
    const bytes = await createZip(
      [...parts].map(([name, { data }]) => ({
        name,
        data: name === "[Content_Types].xml" ? data.subarray(0, data.length - 20) : data
      }))
    );
    await expect(Workbook.read(bytes)).rejects.toMatchObject({ name: "XlsxParseError" });
    for (const open of [
      () => new Stream.WorkbookReader(Readable.from([bytes])),
      () => new BrowserWorkbookReader(new Blob([bytes.slice()]).stream())
    ]) {
      await expect(
        (async () => {
          for await (const sheet of open()) {
            for await (const _row of sheet) {
              // drained
            }
          }
        })()
      ).rejects.toMatchObject({ name: "XlsxParseError" });
    }
  });
});

describe.skipIf(process.platform === "win32")("a FIFO given by path", () => {
  it("is read once, by the walk", async () => {
    // Opened ahead for its content types and closed again, it left its writer with nobody to write to, and the walk
    // waiting for a writer that had gone.
    const { execFileSync, spawn } = await import("node:child_process");
    const wb = Workbook.create();
    const sheet = Workbook.addWorksheet(wb, "S");
    for (let row = 1; row <= 200; row++) {
      Cell.setValue(sheet, `A${row}`, row);
    }
    const here = mkdtempSync(join(tmpdir(), "documonster-fifo-"));
    try {
      const file = join(here, "book.xlsx");
      writeFileSync(file, await Workbook.toBuffer(wb));
      const fifo = join(here, "fifo");
      execFileSync("mkfifo", [fifo]);
      const writer = spawn("sh", ["-c", `cat "${file}" > "${fifo}"`]);
      const exited = new Promise(resolve => writer.once("exit", resolve));
      expect(await rowsOf(new Stream.WorkbookReader(fifo))).toBe(200);
      expect(await exited).toBe(0);
    } finally {
      rmSync(here, { recursive: true, force: true });
    }
  });
});

describe("a binary part the stream does not know by name", () => {
  it("is not the workbook because the content types' default gives every `.bin` the main type", async () => {
    // Excel declares `application/vnd.ms-excel.sheet.binary.macroEnabled.main` as the default for `.bin`: by type
    // alone each binary part read as the workbook. The main part is the one the package's relationships name.
    const source = new Uint8Array(
      readFileSync("src/modules/excel/xlsb/__tests__/data/single-cells.excel.xlsb")
    );
    const parts = [...(await extractAll(source))].map(([name, { data }]) => ({ name, data }));
    const blob = { name: "xl/custom/blob.bin", data: new Uint8Array(64).fill(0xff) };
    for (const at of [0, 2, parts.length]) {
      const bytes = await createZip([...parts.slice(0, at), blob, ...parts.slice(at)], {
        noSort: true
      });
      const expected = Workbook.listWorksheets(await Workbook.read(bytes)).map(ws =>
        Worksheet.getName(ws)
      );
      expect(expected).toEqual(["S"]);
      expect(await streamedSheetNames(bytes)).toEqual([expected, expected]);
    }
  });

  it("names itself as the package spells it when it is damaged", async () => {
    const source = new Uint8Array(
      readFileSync("src/modules/excel/xlsb/__tests__/data/single-cells.excel.xlsb")
    );
    const parts = await extractAll(
      await moved(source, name => (name === "xl/styles.bin" ? "xl/Styles.bin" : undefined))
    );
    const bytes = await createZip(
      [...parts].map(([name, { data }]) => ({
        name,
        data: name === "xl/Styles.bin" ? new Uint8Array([0xff, 0xff, 0xff, 0xff, 0xff]) : data
      })),
      { noSort: true }
    );
    for (const open of [
      () => new Stream.WorkbookReader(Readable.from([bytes])),
      () => new BrowserWorkbookReader(new Blob([bytes.slice()]).stream())
    ]) {
      await expect(rowsOf(open())).rejects.toThrow(/xl\/Styles\.bin/);
    }
  });
});

describe("a sheet's relationships ahead of the workbook's", () => {
  /** A one-sheet workbook of `links` hyperlinks, its sheet's relationships first after the content types. */
  async function linksFirst(links: number): Promise<Uint8Array> {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    for (let row = 1; row <= links; row++) {
      Cell.setValue(ws, `A${row}`, {
        text: `link ${row}`,
        hyperlink: `https://example.com/${row}`
      });
    }
    return reordered(await Workbook.toBuffer(wb), names => {
      const rels = "xl/worksheets/_rels/sheet1.xml.rels";
      return [
        "[Content_Types].xml",
        rels,
        ...names.filter(name => name !== rels && name !== "[Content_Types].xml")
      ];
    });
  }

  it("are not held when hyperlinks are not read", async () => {
    // Held until the workbook's relationships told whose they were, they were spooled, and charged to the limit, for
    // a read that was never going to read them.
    const bytes = await linksFirst(200);
    for (const open of [
      () =>
        new Stream.WorkbookReader(Readable.from([bytes]), {
          sharedStrings: "ignore",
          maxBufferedWorksheetBytes: 2000
        }),
      () =>
        new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), {
          sharedStrings: "ignore",
          maxBufferedWorksheetBytes: 2000
        })
    ]) {
      expect(await rowsOf(open())).toBe(200);
    }
  });

  it("are read before the sheet they belong to", async () => {
    // Held parts were read only once the walk was over, after the sheet had been handed out without its links. With
    // no shared strings to wait for, the sheet is read as it arrives.
    const bytes = await linksFirst(20);
    for (const open of [
      () =>
        new Stream.WorkbookReader(Readable.from([bytes]), {
          hyperlinks: "cache",
          sharedStrings: "ignore"
        }),
      () =>
        new BrowserWorkbookReader(new Blob([bytes.slice()]).stream(), {
          hyperlinks: "cache",
          sharedStrings: "ignore"
        })
    ]) {
      const reader = open();
      const seen: (string | undefined)[] = [];
      for await (const sheet of reader) {
        for await (const _row of sheet) {
          seen.push(reader.getHyperlinkTarget(sheet.sheetNo, "rId1"));
          break;
        }
      }
      expect(seen).toEqual(["https://example.com/1"]);
    }
  });
});

describe("a second parse() of another package", () => {
  it("is told by that package, not by the one read before", async () => {
    const first = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(first, "First"), "A1", "x");
    const second = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(second, "S"), "A1", "y");
    // Its sheet first, named as Excel never would, its content types last: told only by its own relationships.
    const renamed = await reordered(
      await contentTypesLast(
        await moved(await Workbook.toBuffer(second), name =>
          /sheet1\.xml$/.test(name) ? "data/part.xml" : undefined
        )
      ),
      names => ["data/part.xml", ...names.filter(name => name !== "data/part.xml")]
    );
    const reader = new Stream.WorkbookReader(await Workbook.toBuffer(first));
    const names = async (input?: Uint8Array): Promise<string[]> => {
      const read: string[] = [];
      for await (const event of reader.parse(
        input === undefined ? undefined : Readable.from([input])
      )) {
        if (event.eventType === "worksheet") {
          for await (const _row of event.value) {
            // drained
          }
          read.push(event.value.name!);
        }
      }
      return read;
    };
    expect(await names()).toEqual(["First"]);
    expect(await names(renamed)).toEqual(["S"]);
  });
});

describe("a spool past maxBufferedWorksheetBytes read from a file", () => {
  it("names the file", async () => {
    const here = mkdtempSync(join(tmpdir(), "documonster-limit-"));
    try {
      const file = join(here, "book.xlsx");
      writeFileSync(file, await sheetAfterItsPrerequisites(400));
      const bytes = readFileSync(file);
      const ordered = await reordered(new Uint8Array(bytes), names => [
        ...names.filter(name => /worksheets\/sheet/.test(name)),
        ...names.filter(name => !/worksheets\/sheet/.test(name))
      ]);
      writeFileSync(file, ordered);
      await expect(
        rowsOf(new Stream.WorkbookReader(file, { maxBufferedWorksheetBytes: 100 }))
      ).rejects.toMatchObject({
        name: "ExcelFileError",
        message: expect.stringContaining(file)
      });
    } finally {
      rmSync(here, { recursive: true, force: true });
    }
  });
});

describe("a worksheet part the workbook relates to as something else", () => {
  it("is no worksheet in any reader, whatever its content type", async () => {
    // Bound by relationship id alone, a part related as a chartsheet but declared a worksheet streamed as a sheet
    // numbered NaN, where `Workbook.read` reads none.
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
    const parts = await extractAll(
      await moved(await Workbook.toBuffer(wb), name =>
        /sheet1\.xml$/.test(name) ? "data/part.xml" : undefined
      )
    );
    const rels = "xl/_rels/workbook.xml.rels";
    const bytes = await createZip(
      [...parts].map(([name, { data }]) => ({
        name,
        data:
          name === rels
            ? encoder.encode(
                decoder
                  .decode(data)
                  .replace(
                    /(<Relationship\b[^>]*Type=")[^"]*\/worksheet("[^>]*Target="\.\.\/data\/part\.xml")/,
                    "$1http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet$2"
                  )
              )
            : data
      })),
      { noSort: true }
    );
    expect(decoder.decode((await extractAll(bytes)).get(rels)!.data)).toContain("/chartsheet");
    expect(Workbook.listWorksheets(await Workbook.read(bytes))).toEqual([]);
    expect(await streamedSheetNames(bytes)).toEqual([[], []]);
  });
});

describe("sheets a stream holds or spools", () => {
  it("are handed out in the order the package holds them", async () => {
    // A held sheet joined the waiting ones when the walk told what it was — after the sheets that came after it.
    const wb = Workbook.create();
    for (const name of ["S1", "S2", "S3"]) {
      Cell.setValue(Workbook.addWorksheet(wb, name), "A1", name);
    }
    const renamed = await moved(await Workbook.toBuffer(wb), name =>
      name === "xl/worksheets/sheet2.xml" ? "data/part.xml" : undefined
    );
    const sheet = (name: string): boolean =>
      name === "data/part.xml" || /worksheets\/sheet\d\.xml$/.test(name);
    const bytes = await reordered(renamed, names => [
      ...names
        .filter(sheet)
        .sort((a, b) => (a === "data/part.xml" ? -1 : b === "data/part.xml" ? 1 : a < b ? -1 : 1)),
      ...names.filter(name => !sheet(name) && name !== "[Content_Types].xml"),
      "[Content_Types].xml"
    ]);
    expect(await streamedSheetNames(bytes)).toEqual([
      ["S2", "S1", "S3"],
      ["S2", "S1", "S3"]
    ]);
  });
});
