/**
 * OPC compares part names case-insensitively (ECMA-376 Part 2 §6.2.2.3) and lets a package name its parts anything —
 * a part is what the relationships that reach it say it is. Word opens a package whatever case its entries,
 * relationship targets and content-type overrides spell a name in, and whatever it calls its parts.
 *
 * The reader looked parts up by the exact spelling of a fixed name or a resolved target: a package spelling
 * `_rels/.rels` otherwise was refused as no document, and one naming its document properties, comments or styles
 * otherwise lost them. The gate is the committed corpus, respelt and renamed: each must read as it did.
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";

import { extractAll } from "@archive/unzip/extract";
import { createZip } from "@archive/zip/zip-bytes";
import { resolvePartPath } from "@word/core/opc-paths";
import { Build, Convert, Document, Glossary, Ole, Package, Stream } from "@word/index";
import type { DocxSecurityPolicy } from "@word/index";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";

const encoder = new TextEncoder();
const decoder = new TextDecoder();

/** Every committed Word package — but the stress fixtures and the encrypted ones, which hold no part names to change. */
function corpus(): string[] {
  const found: string[] = [];
  const walk = (dir: string): void => {
    for (const name of readdirSync(dir)) {
      const path = join(dir, name);
      if (statSync(path).isDirectory()) {
        if (name !== "office-encrypted" && name !== "node_modules") {
          walk(path);
        }
      } else if (
        /\.(docx|docm|dotx|dotm)$/.test(name) &&
        path.includes("__tests__") &&
        !/encrypted/.test(name) &&
        statSync(path).size < 1024 * 1024
      ) {
        found.push(path);
      }
    }
  };
  walk("src");
  return found.sort();
}

const isRelationships = (name: string): boolean => /(^|\/)_rels\/[^/]*\.rels$/i.test(name);
const ownerOf = (rels: string): string => rels.replace(/(^|\/)_rels\/([^/]*)\.rels$/i, "$1$2");
const relationshipsOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

/** The relative target from the part `from` to the part `to`. */
function targetBetween(from: string, to: string): string {
  const base = from.split("/").slice(0, -1);
  const path = to.split("/");
  let shared = 0;
  while (shared < base.length && shared < path.length - 1 && base[shared] === path[shared]) {
    shared++;
  }
  return [...base.slice(shared).map(() => ".."), ...path.slice(shared)].join("/");
}

interface Change {
  /** An entry's new name. */
  readonly entry: (name: string, index: number) => string;
  /** The name a reference to `part` spells it with: its entry's new name, or another spelling of it. */
  readonly reference: (part: string) => string;
}

/** `bytes` with its entries renamed and its references — targets, overrides — rewritten as `change` says. */
async function changed(
  bytes: Uint8Array,
  change: (names: string[]) => Change
): Promise<Uint8Array> {
  const parts = await extractAll(bytes);
  const names = [...parts.keys()].filter(
    name => !isRelationships(name) && name !== "[Content_Types].xml"
  );
  const { entry, reference } = change(names);
  const renamed = new Map(names.map((name, index) => [name, entry(name, index)]));
  const to = (part: string): string => renamed.get(part) ?? part;
  const out: { name: string; data: Uint8Array }[] = [];
  for (const [name, { data }] of parts) {
    if (isRelationships(name)) {
      const owner = ownerOf(name);
      const text = decoder.decode(data).replace(/<Relationship\b[^>]*>/g, element =>
        /TargetMode="External"/.test(element)
          ? element
          : element.replace(/\bTarget="([^"]*)"/, (match, target: string) => {
              const part = resolvePartPath(owner, target);
              return /^[a-z][a-z0-9+.-]*:/i.test(target) || !renamed.has(part)
                ? match
                : `Target="${reference(targetBetween(to(owner), to(part)))}"`;
            })
      );
      const relsName = owner === "" ? name : relationshipsOf(to(owner));
      out.push({ name: entry(relsName, -1), data: encoder.encode(text) });
    } else if (name === "[Content_Types].xml") {
      const text = decoder
        .decode(data)
        .replace(
          /PartName\s*=\s*"\/([^"]*)"/g,
          (_match, part: string) => `PartName="/${reference(to(part))}"`
        );
      out.push({ name: entry(name, -1), data: encoder.encode(text) });
    } else {
      out.push({ name: to(name), data });
    }
  }
  return createZip(out, { noSort: true });
}

const upper = (name: string): string => name.toUpperCase();
/** The first bytes of an OLE2 compound file: enough for an embedding's type to be told. */
const OLE = Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const keep = (name: string): string => name;

const CHANGES: readonly (readonly [string, (names: string[]) => Change])[] = [
  ["every part name in upper case", () => ({ entry: upper, reference: upper })],
  // The entries as written, every reference to them in another case.
  ["every reference in upper case", () => ({ entry: keep, reference: upper })],
  [
    "every part moved to a name Word does not give it",
    () => ({
      entry: (name, index) =>
        index < 0
          ? name
          : `${index % 2 ? "pkg/a" : "pkg/b/c"}/item_${index}${name.slice(name.lastIndexOf("."))}`,
      reference: keep
    })
  ]
];

/** FNV-1a: what a part holds, without the name it is held under. */
function digest(data: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (const byte of data) {
    hash = Math.imul(hash ^ byte, 0x01000193) >>> 0;
  }
  return `${data.length}:${hash.toString(16)}`;
}

/** A read written back, by what each part holds: a preserved part keeps its own name, and the parts naming it follow. */
async function written(bytes: Uint8Array): Promise<string[] | "failed"> {
  let out: Uint8Array;
  try {
    out = await Document.toBuffer(await Document.read(bytes));
  } catch {
    return "failed";
  }
  const parts: string[] = [];
  for (const [name, { data }] of await extractAll(out)) {
    if (!isRelationships(name) && name !== "[Content_Types].xml") {
      parts.push(digest(data));
    }
  }
  return parts.sort();
}

async function streamed(bytes: Uint8Array): Promise<string> {
  try {
    const reader = new Stream.DocumentReader(bytes);
    const body: unknown[] = [];
    for await (const item of reader) {
      body.push(item);
    }
    return JSON.stringify({ body, metadata: reader.metadata });
  } catch {
    return "failed";
  }
}

const FILES = corpus();

describe("Word parts are found by any spelling and any name", () => {
  // A document written without properties of its own is stamped with the time of the write.
  beforeAll(() => {
    vi.useFakeTimers({ toFake: ["Date"], now: Date.UTC(2026, 0, 1) });
  });
  afterAll(() => {
    vi.useRealTimers();
  });

  it("covers the corpus", () => {
    expect(FILES.length).toBeGreaterThan(100);
  });

  describe.each(CHANGES)("with %s", (_label, change) => {
    it.each(FILES)("Document.read and Stream.DocumentReader read %s as they did", async file => {
      const bytes = new Uint8Array(readFileSync(file));
      const other = await changed(bytes, change);
      expect(await written(other)).toEqual(await written(bytes));
      expect(await streamed(other)).toEqual(await streamed(bytes));
    });
  });
});

describe("Word part names compare case-insensitively", () => {
  async function sample(): Promise<Uint8Array> {
    const doc = Document.create();
    Document.addParagraph(doc, "hello");
    return Document.toBuffer(doc);
  }

  it("refuses a package with two parts of one name, in any case, on every read", async () => {
    const bytes = await sample();
    const parts = await extractAll(bytes);
    for (const second of [upper, keep]) {
      const twice = await createZip(
        [
          ...[...parts].map(([name, { data }]) => ({ name, data })),
          { name: second("word/document.xml"), data: parts.get("word/document.xml")!.data }
        ],
        { noSort: true }
      );
      const refusal = { name: "DocxPackageError", reason: "damaged" };
      await expect(Document.read(twice)).rejects.toMatchObject(refusal);
      await expect(
        (async () => {
          for await (const _item of new Stream.DocumentReader(twice)) {
            // drained
          }
        })()
      ).rejects.toMatchObject(refusal);
      await expect(Package.edit(twice, [])).rejects.toMatchObject(refusal);
      // Neither is answered with whichever of the two came first.
      await expect(Package.readPart(twice, "word/document.xml")).rejects.toMatchObject(refusal);
      await expect(Package.listParts(twice)).rejects.toMatchObject(refusal);
    }
  });

  it("reads one medium two relationships spell differently as one image", async () => {
    // Found by any spelling, the medium was also keyed by the spelling it was found by: the body's and the header's
    // spellings of one part became two images, and two media parts on writing.
    const parts = await extractAll(
      new Uint8Array(
        readFileSync("src/modules/word/__tests__/data/word-probes/R3i-header-tables-images.docx")
      )
    );
    const respelt = await createZip(
      [...parts].map(([name, { data }]) => ({
        name,
        data:
          name === "word/_rels/header1.xml.rels"
            ? new TextEncoder().encode(
                new TextDecoder().decode(data).replace("media/image1.png", "MEDIA/IMAGE1.PNG")
              )
            : data
      })),
      { noSort: true }
    );
    const doc = await Document.read(respelt);
    expect(doc.images?.length).toBe(1);
    const written = await extractAll(await Document.toBuffer(doc));
    expect([...written.keys()].filter(name => name.startsWith("word/media/"))).toHaveLength(1);
  });

  it("refuses a Flat OPC package with two parts of one name, in any case, on every read", async () => {
    // Flat OPC kept the last of two parts of one name, where a ZIP package with them is refused.
    const flat = await Document.toFlatOpc(await Document.read(await sample()));
    const part = /<pkg:part pkg:name="\/word\/document\.xml"[\s\S]*?<\/pkg:part>/.exec(flat)![0];
    for (const second of [keep, upper]) {
      const twice = new TextEncoder().encode(
        flat.replace(part, part + part.replace("/word/document.xml", second("/word/document.xml")))
      );
      const refusal = { name: "DocxPackageError", reason: "damaged" };
      await expect(Document.read(twice)).rejects.toMatchObject(refusal);
      await expect(Package.readPart(twice, "word/document.xml")).rejects.toMatchObject(refusal);
      expect(() => Convert.flatOpcToParts(twice)).toThrow(expect.objectContaining(refusal));
    }
  });

  /** `bytes` with each part's bytes as `edit` gives them (`undefined` to keep), and each named by `rename`. */
  async function rewritten(
    bytes: Uint8Array,
    edit: (name: string, text: string) => string | undefined,
    rename: (name: string) => string = keep
  ): Promise<Uint8Array> {
    const parts = await extractAll(bytes);
    return createZip(
      [...parts].map(([name, { data }]) => {
        const text = /\.(?:xml|rels)$/i.test(name)
          ? edit(name, new TextDecoder().decode(data))
          : undefined;
        return {
          name: rename(name),
          data: text === undefined ? data : new TextEncoder().encode(text)
        };
      }),
      { noSort: true }
    );
  }

  it("writes a kept part spelt as a part it writes as that part, not beside it", async () => {
    // Unrelated, `word/Footer1.xml` was kept; the footer the document does relate to was written as `word/footer1.xml`
    // beside it — a package of two parts of one name, which every read refused.
    const source = new Uint8Array(
      readFileSync("src/modules/word/__tests__/data/word-probes/R3i-header-tables-images.docx")
    );
    const footer = (await extractAll(source)).get("word/footer1.xml")!.data;
    const moved = await rewritten(
      source,
      (name, text) =>
        name === "word/_rels/document.xml.rels"
          ? text.replace('"footer1.xml"', '"f.xml"')
          : name === "[Content_Types].xml"
            ? text.replace("/word/footer1.xml", "/word/f.xml")
            : undefined,
      name => (name === "word/footer1.xml" ? "word/f.xml" : name)
    );
    const parts = await extractAll(moved);
    const withStale = await createZip(
      [
        ...[...parts].map(([name, { data }]) => ({ name, data })),
        { name: "word/Footer1.xml", data: footer }
      ],
      { noSort: true }
    );
    // Refused as a kept part of the very name of one it writes is refused, rather than written beside it.
    const read = await Document.read(withStale);
    await expect(Document.toBuffer(read)).rejects.toMatchObject({ name: "DocxWriteError" });
  });

  it("writes an OLE part two relationships spell differently once, and where it was", async () => {
    // Kept as each relationship spelt it, the part was written once per spelling — two parts of one name, which every
    // read refused; under `Word/document.xml` its target was written as `Word/embeddings/…` from `word/document.xml`,
    // which names no part.
    const doc = Ole.add(Document.create(), Ole.createEmbedding(OLE, "Excel.Sheet.12"));
    const written = await Document.toBuffer(doc);
    const ole = [...(await extractAll(written)).keys()].find(name =>
      name.startsWith("word/embeddings/")
    )!;
    const target = ole.slice("word/".length);
    const twice = await rewritten(written, (name, text) =>
      name === "word/_rels/document.xml.rels"
        ? text.replace(
            "</Relationships>",
            `<Relationship Id="rIdOther" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="${target.toUpperCase()}"/></Relationships>`
          )
        : undefined
    );
    const both = await Document.read(twice);
    expect(both.oleObjects?.map(object => object.path)).toEqual([ole, ole]);
    const rewrittenTwice = await Document.toBuffer(both);
    expect(
      [...(await extractAll(rewrittenTwice)).keys()].filter(name => /embeddings\//i.test(name))
    ).toEqual([ole]);
    expect((await Document.read(rewrittenTwice)).oleObjects).toHaveLength(2);
    const upperMain = await rewritten(
      written,
      (name, text) =>
        name === "_rels/.rels"
          ? text.replace("word/document.xml", "Word/document.xml")
          : name === "[Content_Types].xml"
            ? text.replace(/\/word\//g, "/Word/")
            : undefined,
      name => name.replace(/^word\//, "Word/")
    );
    const read = await Document.read(upperMain);
    expect(read.oleObjects).toHaveLength(1);
    const again = await Document.read(await Document.toBuffer(read));
    expect(again.oleObjects).toHaveLength(1);
    expect(Ole.getData(again, again.oleObjects![0]!.rId)).toEqual(OLE);
  });

  it("writes a glossary spelt in another case as the glossary it is", async () => {
    // Collected in any case, its main part was told by an exact spelling when written: typed as a plain part, and
    // written as read whatever the blocks said.
    const doc = {
      ...Document.create(),
      glossary: Glossary.createDocument([
        Glossary.createBlock("Greeting", "autoText", [Build.textParagraph("Dear Sir")])
      ])
    };
    const respelt = await rewritten(
      await Document.toBuffer(doc),
      (name, text) =>
        name === "word/_rels/document.xml.rels"
          ? text.replace('"glossary/document.xml"', '"Glossary/Document.xml"')
          : name === "[Content_Types].xml"
            ? text.replace("/word/glossary/document.xml", "/word/Glossary/Document.xml")
            : undefined,
      name => (name === "word/glossary/document.xml" ? "word/Glossary/Document.xml" : name)
    );
    const read = await Document.read(respelt);
    const edited = {
      ...read,
      glossary: {
        ...read.glossary!,
        blocks: [
          ...read.glossary!.blocks,
          Glossary.createBlock("Added", "autoText", [Build.textParagraph("New")])
        ]
      }
    };
    const written = await Document.toBuffer(edited);
    const types = new TextDecoder().decode(
      (await Package.readPart(written, "[Content_Types].xml"))!
    );
    expect(types).toMatch(
      /PartName="\/word\/Glossary\/Document\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document\.glossary\+xml"/
    );
    const again = await Document.read(written);
    expect(again.glossary!.blocks.map(block => block.name)).toEqual(["Greeting", "Added"]);
  });

  /** Every part a document written with `opaqueParts`, by each writer, holds — or the write's refusal. */
  async function writtenWith(
    opaqueParts: { path: string; data: Uint8Array }[],
    securityPolicy: DocxSecurityPolicy = {}
  ): Promise<(string[] | { name: string })[]> {
    const bufferedWrite = (): Promise<Uint8Array> =>
      Document.toBuffer({ ...Document.create(), opaqueParts }, { securityPolicy });
    const streamedWrite = async (): Promise<Uint8Array> => {
      const writer = new Stream.DocumentWriter({ opaqueParts, securityPolicy });
      return writer.toBuffer();
    };
    return Promise.all(
      [bufferedWrite, streamedWrite].map(write =>
        write().then(
          async bytes => [...(await extractAll(bytes)).keys()],
          (error: { name: string }) => ({ name: error.name })
        )
      )
    );
  }

  it("refuses to write two kept parts of one name, in any case, in either writer", async () => {
    // Each was written as given, and the package they made was one every read refused as damaged.
    const data = new Uint8Array([1]);
    for (const second of ["customXml/ITEM.xml", "customXml/item.xml"]) {
      expect(
        await writtenWith([
          { path: "customXml/item.xml", data },
          { path: second, data }
        ])
      ).toEqual([{ name: "DocxWriteError" }, { name: "DocxWriteError" }]);
    }
  });

  it("leaves out OLE and signature parts by the policy whatever case they are spelt in, in either writer", async () => {
    // Told by an exact spelling, `WORD/EMBEDDINGS/…` and `_XMLSIGNATURES/…` were written by a policy that drops them.
    const data = new Uint8Array([1]);
    for (const written of await writtenWith(
      [
        { path: "WORD/EMBEDDINGS/object.BIN", data },
        { path: "_XMLSIGNATURES/sig1.xml", data }
      ],
      { preserveOleObjects: false, dropSignaturesOnModify: true }
    )) {
      expect(Array.isArray(written)).toBe(true);
      expect((written as string[]).filter(name => /embeddings|xmlsignatures/i.test(name))).toEqual(
        []
      );
    }
  });

  it("keeps two OLE objects whose parts are named alike, in any case, as two", async () => {
    // Taken for one part by its name, the second object's bytes were dropped: both read back as the first's.
    const one = Uint8Array.from([...OLE, 1]);
    const two = Uint8Array.from([...OLE, 2]);
    const viaApi = Ole.add(
      Ole.add(Document.create(), Ole.createEmbedding(one, "Package", { fileName: "x.bin" })),
      Ole.createEmbedding(two, "Package", { fileName: "X.BIN" })
    );
    // The same model by hand, past `Ole.add`'s naming, with a preview each under one name too.
    const [first, second] = viaApi.oleObjects!;
    const png = (n: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, n]);
    const byHand = {
      ...viaApi,
      oleObjects: [
        { ...first!, previewPath: "word/media/p.png", previewData: png(1), previewRId: "rIdP1" },
        {
          ...second!,
          path: first!.path.toUpperCase(),
          previewPath: "word/media/P.PNG",
          previewData: png(2),
          previewRId: "rIdP2"
        }
      ]
    };
    for (const doc of [viaApi, byHand]) {
      const read = await Document.read(await Document.toBuffer(doc));
      expect(read.oleObjects!.map(object => [...object.data])).toEqual([[...one], [...two]]);
      expect(new Set(read.oleObjects!.map(object => object.path.toLowerCase())).size).toBe(2);
    }
    const parts = await extractAll(await Document.toBuffer(byHand));
    const previews = [...parts].filter(([name]) => /^word\/media\/p/i.test(name));
    expect(previews.map(([, { data }]) => data[4])).toEqual([1, 2]);
  });

  it("writes one OLE part for two objects only when both declare it the same type", async () => {
    // Shared by name and bytes, the second object's declared type was dropped without a word.
    const data = Uint8Array.from([...OLE, 1]);
    const doc = Ole.add(Document.create(), Ole.createEmbedding(data, "Package"));
    const [object] = doc.oleObjects!;
    const twoTypes = {
      ...doc,
      oleObjects: [
        { ...object!, contentType: "application/x-first" },
        { ...object!, rId: "rIdOther", contentType: "application/x-second" }
      ]
    };
    const types = new TextDecoder().decode(
      (await extractAll(await Document.toBuffer(twoTypes))).get("[Content_Types].xml")!.data
    );
    expect(types).toContain('ContentType="application/x-first"');
    expect(types).toContain('ContentType="application/x-second"');
    const sameType = { ...doc, oleObjects: [object!, { ...object!, rId: "rIdOther" }] };
    const parts = await extractAll(await Document.toBuffer(sameType));
    expect([...parts.keys()].filter(name => name.includes("embeddings/"))).toEqual([object!.path]);
  });

  it("keeps the content type an OLE part declares through a read and a write", async () => {
    // Read as the OLE object type whatever the package declared, a second write lost the declaration.
    const data = Uint8Array.from([...OLE, 1]);
    const doc = Ole.add(Document.create(), Ole.createEmbedding(data, "Package"));
    const declared = {
      ...doc,
      oleObjects: doc.oleObjects!.map(ole => ({ ...ole, contentType: "application/x-declared" }))
    };
    const read = await Document.read(await Document.toBuffer(declared));
    expect(read.oleObjects!.map(ole => ole.contentType)).toEqual(["application/x-declared"]);
    const again = await Document.read(await Document.toBuffer(read));
    expect(again.oleObjects!.map(ole => ole.contentType)).toEqual(["application/x-declared"]);
  });

  it("names an SVG's fallback apart from the document's images, in any case", async () => {
    // Named by appending to the SVG's name, a fallback could take an image's name, and the document was refused when
    // written.
    const png = (n: number): Uint8Array =>
      Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, n]);
    const svg = new TextEncoder().encode(
      '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>'
    );
    const doc = Document.create();
    Document.addImage(doc, svg, { type: "svg", width: 9525, height: 9525, fallbackData: png(1) });
    Document.addImage(doc, png(2), { type: "png", width: 9525, height: 9525 });
    const [vector, raster] = doc.images!;
    const named = {
      ...doc,
      images: [
        vector!,
        { ...raster!, fileName: vector!.fileName.replace(/\.svg$/, "_FALLBACK.PNG") }
      ]
    };
    const parts = await extractAll(await Document.toBuffer(named));
    const rasters = [...parts].filter(([name]) => /^word\/media\/.*\.png$/i.test(name));
    expect(rasters.map(([, { data }]) => data[8]).sort((a, b) => a! - b!)).toEqual([1, 2]);
    const read = await Document.read(await Document.toBuffer(named));
    expect(read.images).toHaveLength(3);
  });

  it("names an OLE preview apart from the document's images, in any case", async () => {
    // Named only apart from other OLE parts, a preview called as an image was refused when the document was written.
    const png = (n: number): Uint8Array =>
      Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, n]);
    const doc = Document.create();
    Document.addImage(doc, png(1), "png", 9525, 9525);
    const image = doc.images![0]!.fileName;
    const viaApi = Ole.add(
      doc,
      Ole.createEmbedding(OLE, "Package", {
        previewImage: png(2),
        previewContentType: "image/png",
        previewFileName: image.toUpperCase()
      })
    );
    const byHand = {
      ...viaApi,
      oleObjects: viaApi.oleObjects!.map(ole => ({
        ...ole,
        previewPath: `word/media/${image.toUpperCase()}`
      }))
    };
    for (const written of [viaApi, byHand]) {
      const parts = await extractAll(await Document.toBuffer(written));
      const media = [...parts].filter(([name]) => name.toLowerCase().startsWith("word/media/"));
      expect(media.map(([, { data }]) => data[8]).sort((a, b) => a! - b!)).toEqual([1, 2]);
    }
  });

  it("finds a part by any spelling of its name in Package.readPart and Package.edit", async () => {
    const respelt = await changed(await sample(), () => ({ entry: upper, reference: upper }));
    expect(await Package.readPart(respelt, "word/document.xml")).toBeDefined();
    const edited = await Package.edit(respelt, [
      { type: "replacePartText", path: "word/document.xml", text: "<x/>" }
    ]);
    const names = [...(await extractAll(edited)).keys()];
    // Replaced under the name the package gave it, not added beside it.
    expect(names.filter(name => name.toLowerCase() === "word/document.xml")).toEqual([
      "WORD/DOCUMENT.XML"
    ]);
  });
});
