/**
 * Regenerate `src/test/fixtures/ooxml-attributes.ts` from the ECMA-376 schemas and Microsoft's extension schemas.
 *
 * Run: `node --import @oxc-node/core/register scripts/extract-ooxml-attributes.ts <dir>`
 *
 * `<dir>` holds the schemas of ECMA-376 5th edition (December 2016) in `Transitional/`, from Part 4
 * (`OfficeOpenXML-XMLSchema-Transitional.zip`, downloadable from
 * https://ecma-international.org/publications-and-standards/standards/ecma-376/), and Microsoft's extension schemas
 * in `Extensions/` — the same directory `scripts/extract-ooxml-sequences.ts` reads, whose header says where each
 * extension schema comes from.
 *
 * A reader is tested against the files people have, and those spell an attribute in only a few of the ways the schema
 * allows: Excel and Word write `"1"` for a boolean and leave out an attribute that holds its default, while POI,
 * LibreOffice and others write `"true"` and spell every default out. A reader that only ever saw one of them reads the
 * other wrong, and no round trip of its own output can find that (issue #276: `<brk id="3" man="1"/>`, with `max` left
 * to its default, made every save throw). The fixture is the mechanical source of what each attribute may be — its
 * kind of value, its default, whether it may be left out — for every type a part's root, or an extension element
 * inside an `extLst`, reaches. The attribute sweeps rewrite real files with it (`attribute-variants.ts`).
 *
 * Types and elements are keyed by the conventional prefix of their namespace (`x:CT_Break`, `w:CT_OnOff`), as
 * `extract-ooxml-sequences.ts` keys them, because one local name is several types: `CT_Marker` is one type in the
 * spreadsheet drawing schema and another in the chart schema. An attribute is keyed as it is written: unprefixed, or
 * with its namespace's prefix where its schema qualifies attributes (`w:val`). A reference to a schema not listed here
 * (the extension schemas import several Microsoft publishes separately) reads as text with no children: the sweep
 * then leaves it alone, which is the safe way to be incomplete.
 */
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import process from "node:process";

import { parseXml } from "../src/modules/xml/dom.ts";
import type { XmlElement } from "../src/modules/xml/types.ts";

/** Schema file → its folder and the prefix its namespace is conventionally written with. */
const SCHEMAS: readonly { file: string; folder: "Transitional" | "Extensions"; prefix: string }[] =
  [
    { file: "sml", folder: "Transitional", prefix: "x" },
    { file: "dml-spreadsheetDrawing", folder: "Transitional", prefix: "xdr" },
    { file: "dml-main", folder: "Transitional", prefix: "a" },
    { file: "dml-chart", folder: "Transitional", prefix: "c" },
    { file: "dml-picture", folder: "Transitional", prefix: "pic" },
    { file: "dml-wordprocessingDrawing", folder: "Transitional", prefix: "wp" },
    { file: "wml", folder: "Transitional", prefix: "w" },
    { file: "shared-math", folder: "Transitional", prefix: "m" },
    { file: "shared-commonSimpleTypes", folder: "Transitional", prefix: "s" },
    { file: "shared-relationshipReference", folder: "Transitional", prefix: "r" },
    { file: "x14", folder: "Extensions", prefix: "x14" },
    { file: "xm", folder: "Extensions", prefix: "xm" },
    { file: "w14", folder: "Extensions", prefix: "w14" },
    { file: "w15", folder: "Extensions", prefix: "w15" },
    { file: "wps", folder: "Extensions", prefix: "wps" }
  ];

/** The parts' roots the sweep starts from; extension elements are found by their global declarations. */
const ROOT_SCHEMAS = new Set(["x", "xdr", "c", "w", "x14", "w14", "w15", "wps"]);

const XSD = "http://www.w3.org/2001/XMLSchema";

type Kind = "boolean" | "onOff" | "integer" | "double" | "enum" | "string";

interface Attribute {
  kind: Kind;
  required?: true;
  default?: string;
  values?: string[];
}

interface ComplexType {
  attributes: Record<string, Attribute>;
  children: Record<string, string>;
}

interface Doc {
  prefix: string;
  namespace: string;
  qualifiedAttributes: boolean;
  namespaces: Record<string, string>;
  complex: Map<string, XmlElement>;
  simple: Map<string, XmlElement>;
  groups: Map<string, XmlElement>;
  attributeGroups: Map<string, XmlElement>;
  elements: Map<string, XmlElement>;
  attributes: Map<string, XmlElement>;
}

const INTEGERS = new Set([
  "int",
  "unsignedInt",
  "short",
  "unsignedShort",
  "byte",
  "unsignedByte",
  "long",
  "unsignedLong",
  "integer",
  "nonNegativeInteger",
  "positiveInteger"
]);
const DOUBLES = new Set(["double", "float", "decimal"]);

function children(element: XmlElement): XmlElement[] {
  return element.children.filter((c): c is XmlElement => c.type === "element");
}

function isXsd(element: XmlElement, local: string): boolean {
  return element.name === `xsd:${local}`;
}

async function load(dir: string, schema: (typeof SCHEMAS)[number]): Promise<Doc> {
  const root = parseXml(
    await readFile(join(dir, schema.folder, `${schema.file}.xsd`), "utf8")
  ).root;
  if (root.attributes["xmlns:xsd"] !== XSD) {
    throw new Error(`${schema.file}.xsd: expected the xsd prefix to name ${XSD}`);
  }
  const namespaces: Record<string, string> = {};
  for (const [name, value] of Object.entries(root.attributes)) {
    if (name === "xmlns") {
      namespaces[""] = value;
    } else if (name.startsWith("xmlns:")) {
      namespaces[name.slice(6)] = value;
    }
  }
  const doc: Doc = {
    prefix: schema.prefix,
    namespace: root.attributes.targetNamespace!,
    qualifiedAttributes: root.attributes.attributeFormDefault === "qualified",
    namespaces,
    complex: new Map(),
    simple: new Map(),
    groups: new Map(),
    attributeGroups: new Map(),
    elements: new Map(),
    attributes: new Map()
  };
  for (const node of children(root)) {
    const name = node.attributes.name;
    if (!name) {
      continue;
    }
    const table = isXsd(node, "complexType")
      ? doc.complex
      : isXsd(node, "simpleType")
        ? doc.simple
        : isXsd(node, "group")
          ? doc.groups
          : isXsd(node, "attributeGroup")
            ? doc.attributeGroups
            : isXsd(node, "element")
              ? doc.elements
              : isXsd(node, "attribute")
                ? doc.attributes
                : undefined;
    table?.set(name, node);
  }
  return doc;
}

class Schemas {
  constructor(private readonly docs: ReadonlyMap<string, Doc>) {}

  split(qname: string, from: Doc): { doc: Doc | undefined; local: string } {
    const colon = qname.indexOf(":");
    const ns = from.namespaces[colon < 0 ? "" : qname.slice(0, colon)];
    return { doc: ns === undefined ? undefined : this.docs.get(ns), local: qname.slice(colon + 1) };
  }

  find(
    table: "complex" | "simple" | "groups" | "attributeGroups" | "elements" | "attributes",
    qname: string,
    from: Doc
  ): { node: XmlElement; doc: Doc } | undefined {
    const { doc, local } = this.split(qname, from);
    const node = doc?.[table].get(local);
    return doc && node ? { node, doc } : undefined;
  }

  /** What a simple type's values are, followed down its restrictions to a built-in type. */
  simpleKind(qname: string, from: Doc, depth = 0): Pick<Attribute, "kind" | "values"> {
    const colon = qname.indexOf(":");
    if (from.namespaces[colon < 0 ? "" : qname.slice(0, colon)] === XSD) {
      const local = qname.slice(colon + 1);
      return {
        kind:
          local === "boolean"
            ? "boolean"
            : INTEGERS.has(local)
              ? "integer"
              : DOUBLES.has(local)
                ? "double"
                : "string"
      };
    }
    const found = this.find("simple", qname, from);
    if (!found || depth > 20) {
      return { kind: "string" };
    }
    // `ST_OnOff` is `xsd:boolean` with `on` and `off` beside it — a union in Transitional, which the sweep respells as
    // a boolean and reads its default as one.
    if (found.node.attributes.name === "ST_OnOff") {
      return { kind: "onOff" };
    }
    return this.inlineKind(found.node, found.doc, depth + 1);
  }

  inlineKind(simpleType: XmlElement, doc: Doc, depth = 0): Pick<Attribute, "kind" | "values"> {
    const restriction = children(simpleType).find(c => isXsd(c, "restriction"));
    if (!restriction) {
      // A union or a list: text the sweep does not respell.
      return { kind: "string" };
    }
    const values = children(restriction)
      .filter(c => isXsd(c, "enumeration"))
      .map(c => c.attributes.value!);
    if (values.length > 0) {
      return { kind: "enum", values };
    }
    const base = restriction.attributes.base;
    return base === undefined ? { kind: "string" } : this.simpleKind(base, doc, depth + 1);
  }

  private attribute(
    declaration: XmlElement,
    doc: Doc,
    qualified: boolean
  ): [string, Attribute] | undefined {
    const { name, type, use } = declaration.attributes;
    if (name === undefined) {
      return undefined;
    }
    const inline = children(declaration).find(c => isXsd(c, "simpleType"));
    const kind = inline
      ? this.inlineKind(inline, doc)
      : type
        ? this.simpleKind(type, doc)
        : { kind: "string" as const };
    const attribute: Attribute = { ...kind };
    if (use === "required") {
      attribute.required = true;
    }
    if (declaration.attributes.default !== undefined) {
      attribute.default = declaration.attributes.default;
    }
    return [qualified ? `${doc.prefix}:${name}` : name, attribute];
  }

  attributesOf(node: XmlElement, doc: Doc, out: Record<string, Attribute>, depth = 0): void {
    if (depth > 30) {
      return;
    }
    for (const child of children(node)) {
      if (isXsd(child, "attribute")) {
        if (child.attributes.ref !== undefined) {
          // A global attribute of a schema here (`w14:paraId`); one of a schema that is not, or `r:id`, which names
          // a relationship rather than holding a value, is left out.
          const global = this.find("attributes", child.attributes.ref, doc);
          if (global && global.doc.prefix !== "r") {
            const entry = this.attribute(global.node, global.doc, true);
            if (entry) {
              out[entry[0]] = {
                ...entry[1],
                ...(child.attributes.use === "required" ? { required: true } : {})
              };
            }
          }
          continue;
        }
        const entry = this.attribute(
          child,
          doc,
          child.attributes.form === "qualified" ||
            (child.attributes.form !== "unqualified" && doc.qualifiedAttributes)
        );
        if (entry) {
          out[entry[0]] = entry[1];
        }
      } else if (isXsd(child, "attributeGroup")) {
        const group = this.find("attributeGroups", child.attributes.ref!, doc);
        if (group) {
          this.attributesOf(group.node, group.doc, out, depth + 1);
        }
      } else if (
        isXsd(child, "complexContent") ||
        isXsd(child, "simpleContent") ||
        isXsd(child, "extension") ||
        isXsd(child, "restriction")
      ) {
        const base = child.attributes.base;
        if (base !== undefined && (isXsd(child, "extension") || isXsd(child, "restriction"))) {
          const found = this.find("complex", base, doc);
          if (found) {
            this.attributesOf(found.node, found.doc, out, depth + 1);
          }
        }
        this.attributesOf(child, doc, out, depth + 1);
      }
    }
  }

  typeKey(node: XmlElement, doc: Doc): string {
    return `${doc.prefix}:${node.attributes.name}`;
  }

  /** Each child element, `prefix:local` → its type's key. */
  childrenOf(node: XmlElement, doc: Doc, out: Map<string, string>, depth = 0): void {
    if (depth > 30) {
      return;
    }
    for (const child of children(node)) {
      if (isXsd(child, "element")) {
        let name = child.attributes.name;
        let type = child.attributes.type;
        let declaring = doc;
        if (child.attributes.ref !== undefined) {
          const global = this.find("elements", child.attributes.ref, doc);
          if (!global) {
            continue;
          }
          name = global.node.attributes.name;
          type = global.node.attributes.type;
          declaring = global.doc;
        }
        if (name === undefined || type === undefined) {
          continue;
        }
        const resolved = this.find("complex", type, declaring);
        if (resolved) {
          out.set(`${declaring.prefix}:${name}`, this.typeKey(resolved.node, resolved.doc));
        }
      } else if (isXsd(child, "group")) {
        const group = this.find("groups", child.attributes.ref!, doc);
        if (group) {
          this.childrenOf(group.node, group.doc, out, depth + 1);
        }
      } else if (isXsd(child, "extension")) {
        const base = this.find("complex", child.attributes.base!, doc);
        if (base) {
          this.childrenOf(base.node, base.doc, out, depth + 1);
        }
        this.childrenOf(child, doc, out, depth + 1);
      } else if (
        isXsd(child, "sequence") ||
        isXsd(child, "choice") ||
        isXsd(child, "all") ||
        isXsd(child, "complexContent")
      ) {
        this.childrenOf(child, doc, out, depth + 1);
      }
    }
  }
}

async function main(): Promise<void> {
  const dir = process.argv[2];
  if (!dir) {
    throw new Error(
      "usage: node scripts/extract-ooxml-attributes.ts <dir with Transitional/ and Extensions/>"
    );
  }
  const docs = new Map<string, Doc>();
  for (const schema of SCHEMAS) {
    const doc = await load(dir, schema);
    docs.set(doc.namespace, doc);
  }
  const schemas = new Schemas(docs);

  const namespaces: Record<string, string> = {};
  const elements: Record<string, string> = {};
  const pending: { node: XmlElement; doc: Doc }[] = [];
  for (const doc of docs.values()) {
    namespaces[doc.namespace] = doc.prefix;
    for (const [name, node] of doc.elements) {
      const type = node.attributes.type;
      const resolved = type === undefined ? undefined : schemas.find("complex", type, doc);
      if (resolved) {
        elements[`${doc.prefix}:${name}`] = schemas.typeKey(resolved.node, resolved.doc);
        if (ROOT_SCHEMAS.has(doc.prefix)) {
          pending.push(resolved);
        }
      }
    }
  }

  // Only what a root or a global element reaches: the rest of the schemas is never in a file the sweep reads.
  const types: Record<string, ComplexType> = {};
  while (pending.length > 0) {
    const { node, doc } = pending.pop()!;
    const key = schemas.typeKey(node, doc);
    if (types[key]) {
      continue;
    }
    const attributes: Record<string, Attribute> = {};
    schemas.attributesOf(node, doc, attributes);
    const childMap = new Map<string, string>();
    schemas.childrenOf(node, doc, childMap);
    types[key] = { attributes, children: Object.fromEntries(childMap) };
    for (const childType of childMap.values()) {
      if (!types[childType]) {
        const colon = childType.indexOf(":");
        const owner = [...docs.values()].find(d => d.prefix === childType.slice(0, colon))!;
        pending.push({ node: owner.complex.get(childType.slice(colon + 1))!, doc: owner });
      }
    }
  }

  // One line per type, in a compact form `decodeOoxmlType` in the fixture reads: the attributes as
  // `name/kind[!][=default]` (`!` for required, the default URI-encoded), then `|`, then the children as `name>type`.
  const KIND: Record<Kind, string> = {
    boolean: "b",
    onOff: "o",
    integer: "i",
    double: "d",
    enum: "e",
    string: "s"
  };
  const lines = Object.entries(types)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([key, type]) => {
      const attributes = Object.entries(type.attributes).map(
        ([name, a]) =>
          `${name}/${KIND[a.kind]}${a.required ? "!" : ""}${a.default === undefined ? "" : `=${encodeURIComponent(a.default)}`}`
      );
      const kids = Object.entries(type.children).map(([name, t]) => `${name}>${t}`);
      return `  ${JSON.stringify(key)}: ${JSON.stringify(`${attributes.join(" ")}|${kids.join(" ")}`)},`;
    });
  const out = `/**
 * The attributes of every OOXML type a part's root or an extension element reaches, from ECMA-376 5th edition
 * (December 2016) Transitional and Microsoft's extension schemas: each attribute's kind of value, its default, and
 * whether it is required; and each child element's type. Keys carry the conventional prefix of their namespace.
 *
 * Generated by \`scripts/extract-ooxml-attributes.ts\` — do not edit by hand; rerun it instead.
 */
export interface OoxmlAttribute {
  /** \`onOff\` is \`ST_OnOff\`: \`xsd:boolean\`, with \`on\` and \`off\` beside it. */
  readonly kind: "boolean" | "onOff" | "integer" | "double" | "enum" | "string";
  readonly required?: true;
  readonly default?: string;
}

export interface OoxmlComplexType {
  readonly attributes: Readonly<Record<string, OoxmlAttribute>>;
  readonly children: Readonly<Record<string, string>>;
}

/** Namespace URI → the prefix keys are written with. */
export const OOXML_NAMESPACES: Readonly<Record<string, string>> = ${JSON.stringify(namespaces, null, 2)};

/** Global element (\`x:worksheet\`) → its type. */
export const OOXML_ELEMENTS: Readonly<Record<string, string>> = ${JSON.stringify(elements, null, 2)};

const KINDS: Readonly<Record<string, OoxmlAttribute["kind"]>> = {
  b: "boolean",
  o: "onOff",
  i: "integer",
  d: "double",
  e: "enum",
  s: "string"
};

/** One type, written compactly — see the generator. */
const TYPES: Readonly<Record<string, string>> = {
${lines.join("\n")}
};

const decoded = new Map<string, OoxmlComplexType>();

/** The type \`key\` names (\`x:CT_Break\`), or \`undefined\` for one no root reaches. */
export function ooxmlType(key: string): OoxmlComplexType | undefined {
  let type = decoded.get(key);
  if (type === undefined && TYPES[key] !== undefined) {
    const [attributes = "", kids = ""] = TYPES[key].split("|");
    type = {
      attributes: Object.fromEntries(
        attributes
          .split(" ")
          .filter(Boolean)
          .map(entry => {
            const slash = entry.indexOf("/");
            const spec = /^(\\w)(!)?(?:=(.*))?$/.exec(entry.slice(slash + 1))!;
            const attribute: OoxmlAttribute = {
              kind: KINDS[spec[1]!]!,
              ...(spec[2] ? { required: true as const } : {}),
              ...(spec[3] === undefined ? {} : { default: decodeURIComponent(spec[3]) })
            };
            return [entry.slice(0, slash), attribute];
          })
      ),
      children: Object.fromEntries(
        kids
          .split(" ")
          .filter(Boolean)
          .map(entry => entry.split(">") as [string, string])
      )
    };
    decoded.set(key, type);
  }
  return type;
}
`;
  const target = join(import.meta.dirname, "../src/test/fixtures/ooxml-attributes.ts");
  await writeFile(target, out);
  process.stdout.write(`wrote ${target} (${lines.length} types)\n`);
}

await main();
