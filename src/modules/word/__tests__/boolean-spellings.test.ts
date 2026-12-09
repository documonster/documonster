/**
 * Booleans read the way their schemas define them, in the places the attribute sweep (`optional-attributes.node.test.ts`)
 * cannot reach because no fixture spells them there: each case writes a document, respells one attribute in its XML,
 * and reads it back.
 *
 * WordprocessingML's own flags are `ST_OnOff` — `xsd:boolean` with `on` and `off` beside it — and a property element
 * with no `val` is on. DrawingML's are `xsd:boolean`, and a chart's `CT_Boolean` defaults to true. Each reader used to
 * compare against `"1"` alone, so `"true"`, `"on"` and an absent `val` read as false.
 */
import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { Build, Document } from "@word/index";
import type { DocxDocument } from "@word/index";
import { describe, expect, it } from "vitest";

/** `doc` written, with `edit` applied to the text of the part at `path`, read back. */
async function respelt(
  doc: DocxDocument,
  path: string,
  edit: (xml: string) => string
): Promise<DocxDocument> {
  const entries = new Map<string, Uint8Array | string>();
  for (const [name, entry] of unpackZipSync(await Document.toBuffer(doc))) {
    entries.set(name, entry.data);
  }
  const xml = new TextDecoder().decode(entries.get(path) as Uint8Array);
  const edited = edit(xml);
  expect(edited, `${path} was not edited`).not.toBe(xml);
  entries.set(path, edited);
  return Document.read(packZipSync(entries));
}

const json = (value: unknown) => JSON.stringify(value);

const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

/** A document whose body is `bodyXml`, written in place of the placeholder paragraph. */
async function documentWithBody(bodyXml: string): Promise<DocxDocument> {
  const doc = Document.create();
  Document.addParagraph(doc, Build.textParagraph("placeholder"));
  return respelt(doc, "word/document.xml", xml =>
    xml.replace(/<w:p\b(?:(?!<w:p\b)[\s\S])*?placeholder[\s\S]*?<\/w:p>/, bodyXml)
  );
}

describe("a chart's CT_Boolean", () => {
  const chart = () => {
    const doc = Document.create();
    Document.addContent(
      doc,
      Build.chart({
        type: "line",
        series: [{ name: "s", categories: ["a", "b"], values: [1, 2], showDataLabels: true }],
        valueAxis: { hidden: true }
      })
    );
    return doc;
  };

  it("is true with no val: <c:delete/> hides its axis", async () => {
    const back = await respelt(chart(), "word/charts/chart1.xml", xml =>
      xml.replace(/<c:delete val="1"\/>/g, "<c:delete/>")
    );
    expect(json(back)).toContain('"hidden":true');
  });

  it('reads val="true" as true', async () => {
    const back = await respelt(chart(), "word/charts/chart1.xml", xml =>
      xml.replace(/<c:showVal val="1"\/>/g, '<c:showVal val="true"/>')
    );
    expect(json(back.body)).toContain('"showDataLabels":true');
  });
});

describe("WordprocessingML's ST_OnOff", () => {
  it('reads a section\'s equalWidth="true"', async () => {
    const doc = Document.create();
    Document.addParagraph(doc, Build.textParagraph("x"));
    const back = await respelt(doc, "word/document.xml", xml =>
      xml.replace(/<w:cols\b[^>]*\/>/, '<w:cols w:num="2" w:equalWidth="true"/>')
    );
    expect(json(back.sectionProperties)).toContain('"equalWidth":true');
  });

  it('reads a style\'s w:default="true"', async () => {
    const back = await respelt(Document.create(), "word/styles.xml", xml =>
      xml.replace(
        "</w:styles>",
        '<w:style w:type="paragraph" w:default="true" w:customStyle="on" w:styleId="X"><w:name w:val="X"/></w:style></w:styles>'
      )
    );
    const style = back.styles?.find(s => s.styleId === "X");
    expect(style?.isDefault).toBe(true);
    expect(style?.customStyle).toBe(true);
  });

  it('reads a form field\'s w:val="off" and "false" as off, and no val as on', async () => {
    const field = (instruction: string, ffData: string) =>
      `<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData>${ffData}</w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    const off = await documentWithBody(
      field(
        "FORMCHECKBOX",
        '<w:name w:val="c"/><w:checkBox><w:checked w:val="false"/></w:checkBox>'
      ) + field("FORMTEXT", '<w:name w:val="t"/><w:enabled w:val="off"/><w:textInput/>')
    );
    expect(json(off.body)).toContain('"checked":false');
    expect(json(off.body)).toContain('"enabled":false');
    const on = await documentWithBody(
      field("FORMCHECKBOX", '<w:name w:val="c"/><w:checkBox><w:checked/></w:checkBox>') +
        field("FORMTEXT", '<w:name w:val="t"/><w:enabled/><w:textInput/>')
    );
    expect(json(on.body)).toContain('"checked":true');
    expect(json(on.body)).toContain('"enabled":true');
  });

  it("reads a math property with no val as on: <m:degHide/> hides the degree", async () => {
    const back = await documentWithBody(
      `<m:oMathPara xmlns:m="${M}"><m:oMath><m:rad><m:radPr><m:degHide/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:oMath></m:oMathPara>`
    );
    expect(json(back.body)).toContain('"hideDegree":true');
  });
});

describe("a custom property's vt:bool", () => {
  it("reads 1 as true", async () => {
    const doc = Document.create();
    Document.addCustomProperty(doc, "Flag", { type: "boolean", value: true });
    const back = await respelt(doc, "docProps/custom.xml", xml =>
      xml.replace("<vt:bool>true</vt:bool>", "<vt:bool>1</vt:bool>")
    );
    expect(json(back.customProperties)).toContain('"value":true');
  });
});

describe("a note the file numbers -1 or 0 with no w:type", () => {
  it("is a normal note: read, renumbered with its reference, and saved", async () => {
    const doc = Document.create();
    const id = Document.addFootnote(doc, "the note");
    Document.addParagraph(doc, {
      type: "paragraph",
      children: [{ content: [{ type: "footnoteRef", id }] }]
    });
    // The writer's separator at -1 loses its type: the schema then makes it a normal note, which no reference names.
    const back = await respelt(doc, "word/footnotes.xml", xml =>
      xml.replace(/<w:footnote w:type="separator" w:id="-1">/, '<w:footnote w:id="-1">')
    );
    const ids = back.footnotes!.map(note => note.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every(n => n > 0)).toBe(true);
    // The note the body names is still the one it named.
    const named = (back.body as unknown as { children?: { content?: { id?: number }[] }[] }[])
      .flatMap(p => p.children ?? [])
      .flatMap(r => r.content ?? [])
      .find(c => (c as { type?: string }).type === "footnoteRef")!.id;
    expect(JSON.stringify(back.footnotes!.find(note => note.id === named)!.content)).toContain(
      "the note"
    );
    await expect(Document.toBuffer(back)).resolves.toBeInstanceOf(Uint8Array);
  });
});
