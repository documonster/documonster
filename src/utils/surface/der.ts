/**
 * `Der` — ASN.1 DER (ITU-T X.690): decode an element, and encode the types certificates and CMS
 * are built from.
 *
 * `import { Der } from "documonster/utils"` → `Der.parse(bytes)`, `Der.sequence([...])`,
 * `Der.setOf([...])`, `Der.oid("2.5.4.3")`, `Der.integer(1n)`, `Der.time(date)`, …
 *
 * Every encoder returns one complete element (tag, length, content) as a plain `Uint8Array`, so
 * elements compose by nesting calls. The output is DER rather than merely BER: lengths are minimal,
 * an INTEGER has no redundant leading octet, BOOLEAN TRUE is `0xFF`, and a `SET OF` is sorted by
 * encoding (X.690 §11.6). It is the codec `Pkcs7` and `X509` are written with.
 *
 * Only the low-tag-number form is written (tag numbers 0–30); that is every tag X.509, CMS and
 * PKCS #8 use.
 */

import {
  TAG_GENERALIZED_TIME,
  TAG_INTEGER,
  TAG_OID,
  TAG_UTC_TIME,
  asn1BitString,
  asn1Boolean,
  asn1ContextExplicit,
  asn1Encode,
  asn1IntegerValue,
  asn1Null,
  asn1OctetString,
  asn1Oid,
  asn1Parse,
  asn1ParseExact,
  asn1PrintableString,
  asn1Sequence,
  asn1SetOf,
  asn1Time,
  asn1Utf8String,
  decodeInteger,
  decodeOid,
  decodeTime,
  isPrintableString
} from "../der";
import { check, fail, s } from "../schema";
import type { SchemaMatches } from "../schema";
import { at, bytesSchema, derDateSchema, refuse, refuseDer } from "./arguments";
import type { UtilsArgumentError } from "./errors";
import type { UtilsDerBitStringOptions, UtilsDerNode } from "./types";

const elementsSchema = s.readonlyArray(bytesSchema);
const anyBytesSchema = s.bytes<Uint8Array | ArrayBuffer | ArrayBufferView>();
const tagNumberSchema = s.number({ integer: true, min: 0, max: 30 });
const textSchema = s.string();

/**
 * An identifier octet in the low-tag-number form: any class, either form, tag number 0–30 — but
 * not universal tag 0, which X.690 reserves for the end-of-contents octets.
 */
const tagSchema = s
  .number({ integer: true, min: 0, max: 255 })
  .refine(
    t => (t & 0x1f) !== 0x1f && (t & 0xdf) !== 0,
    "an identifier octet with a tag number of 0 to 30, not universal 0"
  );

const nodeSchema = s.custom<UtilsDerNode>(
  v =>
    typeof v === "object" &&
    v !== null &&
    typeof (v as UtilsDerNode).tag === "number" &&
    bytesSchema.is((v as UtilsDerNode).bytes),
  "a node Der.parse returned"
);

const bitStringOptionsShape = s.object(
  { unusedBits: s.number({ integer: true, min: 0, max: 7 }).optional() },
  { readonly: true }
);
const _bitStringMatch: SchemaMatches<typeof bitStringOptionsShape, UtilsDerBitStringOptions> = true;

/**
 * A refusal of `node` worded as the schema words one, for a node that is the right shape but
 * the wrong content — `describeValue` could only call it "an object".
 */
function refuseNode(where: string, expected: string, got: string): UtilsArgumentError {
  return refuse(where, "node", `must be ${expected}, got ${got}`);
}

/** Refuse a node whose tag is not one of `tags`. */
function refuseTag(where: string, node: UtilsDerNode, tags: readonly number[], expected: string) {
  if (!tags.includes(node.tag)) {
    throw refuseNode(where, expected, `a node of tag 0x${node.tag.toString(16).padStart(2, "0")}`);
  }
}

// =============================================================================
// Decode
// =============================================================================

/**
 * The DER element at the start of `data`, decoded into a tree: each constructed element's
 * children are decoded too, primitive ones are left as their content octets. Bytes after the
 * element are ignored.
 *
 * `data` is a `Uint8Array`, another `ArrayBufferView` or an `ArrayBuffer`. It is copied first,
 * and every node's `bytes` is a view of that copy — so the tree stays as it was if the caller
 * later changes `data`.
 *
 * @throws {UtilsArgumentError} `data` is not bytes, or not DER: truncated, an indefinite or
 *   non-minimal length, a length longer than any buffer, or a tag number from 31.
 */
export function parse(data: Uint8Array | ArrayBuffer | ArrayBufferView): UtilsDerNode {
  check(anyBytesSchema, data, at("Der.parse", "data"));
  const copy = ArrayBuffer.isView(data)
    ? new Uint8Array(data.buffer, data.byteOffset, data.byteLength).slice()
    : new Uint8Array(data.slice(0));
  try {
    return asn1Parse(copy);
  } catch (err) {
    return refuseDer("Der.parse", "data", err);
  }
}

/**
 * The dotted text of an OBJECT IDENTIFIER node: `"1.2.840.113549.1.1.11"`.
 *
 * @throws {UtilsArgumentError} `node` is not an OBJECT IDENTIFIER, or its content octets are not
 *   one: empty, ending inside a subidentifier, padded with a leading `0x80`, or an arc past
 *   `Number.MAX_SAFE_INTEGER`.
 */
export function getOid(node: UtilsDerNode): string {
  check(nodeSchema, node, at("Der.getOid", "node"));
  refuseTag("Der.getOid", node, [TAG_OID], "an OBJECT IDENTIFIER node");
  const text = decodeOid(node.bytes);
  if (text === undefined) {
    throw refuseNode("Der.getOid", "an OBJECT IDENTIFIER node", "content octets that are not one");
  }
  return text;
}

/**
 * The value of an INTEGER node — a `bigint`, since a serial number runs to 20 octets.
 *
 * @throws {UtilsArgumentError} `node` is not an INTEGER, or has no content octets.
 */
export function getInteger(node: UtilsDerNode): bigint {
  check(nodeSchema, node, at("Der.getInteger", "node"));
  refuseTag("Der.getInteger", node, [TAG_INTEGER], "an INTEGER node");
  if (node.bytes.length === 0) {
    throw refuseNode("Der.getInteger", "an INTEGER node", "an INTEGER with no content octets");
  }
  return decodeInteger(node.bytes);
}

/**
 * The time of a UTCTime or GeneralizedTime node in UTC (`Z`) form. A two-digit UTCTime year is
 * 19xx from 50 and 20xx below it (RFC 5280 §4.1.2.5.1). Seconds may be omitted, as BER allows.
 *
 * @throws {UtilsArgumentError} `node` is not a UTCTime or GeneralizedTime, not a UTC time, or has
 *   a field out of its range (month 13, the 30th of February).
 */
export function getTime(node: UtilsDerNode): Date {
  check(nodeSchema, node, at("Der.getTime", "node"));
  refuseTag("Der.getTime", node, [TAG_UTC_TIME, TAG_GENERALIZED_TIME], "a time node");
  const time = decodeTime(node);
  if (!time) {
    const text = JSON.stringify(new TextDecoder("latin1").decode(node.bytes));
    throw refuseNode(
      "Der.getTime",
      "a time node in UTC form with every field in range",
      `the time ${text}`
    );
  }
  return time;
}

// =============================================================================
// Encode
// =============================================================================

/**
 * One element: `tag`, the DER length of `content`, `content`. The building block for a type
 * without its own function — `Der.encode(0x80, keyId)` is a `[0] IMPLICIT` primitive.
 *
 * @throws {UtilsArgumentError} `tag` is not an identifier octet with a tag number of 0–30 (or is
 *   universal 0), or
 *   `content` is not a `Uint8Array`.
 */
export function encode(tag: number, content: Uint8Array): Uint8Array<ArrayBuffer> {
  check(tagSchema, tag, at("Der.encode", "tag"));
  check(bytesSchema, content, at("Der.encode", "content"));
  return asn1Encode(tag, content);
}

/**
 * A SEQUENCE of `elements`, in the order given.
 *
 * @throws {UtilsArgumentError} `elements` is not an array of `Uint8Array`.
 */
export function sequence(elements: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  check(elementsSchema, elements, at("Der.sequence", "elements"));
  return asn1Sequence(...elements);
}

/**
 * A SET OF `elements`, sorted by encoding as DER requires (X.690 §11.6) — the order given does
 * not matter. Not for a `SET` of distinct components, which X.690 §10.3 orders by tag number
 * rather than by encoding — build that with {@link encode} in its order.
 *
 * @throws {UtilsArgumentError} `elements` is not an array of `Uint8Array`.
 */
export function setOf(elements: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  check(elementsSchema, elements, at("Der.setOf", "elements"));
  return asn1SetOf(...elements);
}

/**
 * `[tagNumber] EXPLICIT` around one complete element, context-specific and constructed.
 *
 * @throws {UtilsArgumentError} `tagNumber` is not 0–30, or `element` is not a `Uint8Array`.
 */
export function explicit(tagNumber: number, element: Uint8Array): Uint8Array<ArrayBuffer> {
  check(tagNumberSchema, tagNumber, at("Der.explicit", "tagNumber"));
  check(bytesSchema, element, at("Der.explicit", "element"));
  return asn1ContextExplicit(tagNumber, element);
}

/**
 * `element` re-tagged `[tagNumber] IMPLICIT`: its identifier octet replaced by a
 * context-specific one of the same form (primitive or constructed), its content kept.
 *
 * @throws {UtilsArgumentError} `tagNumber` is not 0–30, or `element` is not one DER element.
 */
export function implicit(tagNumber: number, element: Uint8Array): Uint8Array<ArrayBuffer> {
  check(tagNumberSchema, tagNumber, at("Der.implicit", "tagNumber"));
  check(bytesSchema, element, at("Der.implicit", "element"));
  let node: UtilsDerNode;
  try {
    node = asn1ParseExact(element);
  } catch (err) {
    return refuseDer("Der.implicit", "element", err);
  }
  return asn1Encode(0x80 | (node.tag & 0x20) | tagNumber, node.bytes);
}

/**
 * An OBJECT IDENTIFIER from dotted text: `"2.5.4.3"`.
 *
 * @throws {UtilsArgumentError} `text` is not dotted decimal (no leading zeros, which would not
 *   read back the same) of at least two arcs, a first arc of
 *   0–2, a second arc below 40 under 0 or 1, and arcs no larger than `Number.MAX_SAFE_INTEGER`.
 */
export function oid(text: string): Uint8Array<ArrayBuffer> {
  const where = "Der.oid";
  check(textSchema, text, at(where, "text"));
  const arcs = /^(0|[1-9]\d*)(\.(0|[1-9]\d*))+$/.test(text) ? text.split(".").map(Number) : [];
  const valid =
    arcs.length >= 2 &&
    arcs.every(Number.isSafeInteger) &&
    arcs[0] <= 2 &&
    (arcs[0] === 2 ? Number.isSafeInteger(80 + arcs[1]) : arcs[1] < 40);
  if (!valid) {
    throw fail(at(where, "text"), "", 'a dotted OBJECT IDENTIFIER such as "2.5.4.3"', text);
  }
  return asn1Oid(text);
}

/**
 * An INTEGER, in the fewest two's-complement octets.
 *
 * @throws {UtilsArgumentError} `value` is neither a `bigint` nor a safe integer `number`.
 */
export function integer(value: bigint | number): Uint8Array<ArrayBuffer> {
  if (typeof value !== "bigint" && !Number.isSafeInteger(value)) {
    throw fail(at("Der.integer", "value"), "", "a bigint or a safe integer", value);
  }
  return asn1IntegerValue(BigInt(value));
}

/**
 * A BOOLEAN; TRUE is `0xFF`, as DER requires.
 *
 * @throws {UtilsArgumentError} `value` is not a boolean.
 */
export function boolean(value: boolean): Uint8Array<ArrayBuffer> {
  check(s.boolean(), value, at("Der.boolean", "value"));
  return asn1Boolean(value);
}

/** NULL — `Der.null()`. */
function nullElement(): Uint8Array<ArrayBuffer> {
  return asn1Null();
}
// `null` is a reserved word, so it can name an export but not a function declaration.
export { nullElement as null };

/**
 * An OCTET STRING.
 *
 * @throws {UtilsArgumentError} `bytes` is not a `Uint8Array`.
 */
export function octetString(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
  check(bytesSchema, bytes, at("Der.octetString", "bytes"));
  return asn1OctetString(bytes);
}

/**
 * A BIT STRING of `bytes`, the last `options.unusedBits` bits of which are padding.
 *
 * @throws {UtilsArgumentError} `bytes` is not a `Uint8Array`; `options.unusedBits` is not 0–7,
 *   is not 0 with no bytes, or covers a bit that is set (DER requires padding bits of zero,
 *   X.690 §11.2.1).
 */
export function bitString(
  bytes: Uint8Array,
  options?: UtilsDerBitStringOptions
): Uint8Array<ArrayBuffer> {
  const where = "Der.bitString";
  check(bytesSchema, bytes, at(where, "bytes"));
  check(bitStringOptionsShape.optional(), options, at(where, "options"));
  const unusedBits = options?.unusedBits ?? 0;
  if (bytes.length === 0 && unusedBits !== 0) {
    throw fail(at(where, "options"), ".unusedBits", "0 for an empty BIT STRING", unusedBits);
  }
  if (bytes.length > 0 && (bytes[bytes.length - 1] & ((1 << unusedBits) - 1)) !== 0) {
    throw fail(
      at(where, "options"),
      ".unusedBits",
      "a count of padding bits that are all zero",
      unusedBits
    );
  }
  return asn1BitString(bytes, unusedBits);
}

/**
 * A UTF8String.
 *
 * @throws {UtilsArgumentError} `text` is not a string.
 */
export function utf8String(text: string): Uint8Array<ArrayBuffer> {
  check(textSchema, text, at("Der.utf8String", "text"));
  return asn1Utf8String(text);
}

/**
 * A PrintableString: letters, digits, space and `'()+,-./:=?`.
 *
 * @throws {UtilsArgumentError} `text` is not a string, or has a character outside that set.
 */
export function printableString(text: string): Uint8Array<ArrayBuffer> {
  check(textSchema, text, at("Der.printableString", "text"));
  if (!isPrintableString(text)) {
    throw fail(at("Der.printableString", "text"), "", "PrintableString text", text);
  }
  return asn1PrintableString(text);
}

/**
 * A time, as X.509 validity and CMS signingTime both require it (RFC 5280 §4.1.2.5, RFC 5652
 * §11.3): UTCTime for 1950–2049, GeneralizedTime otherwise; UTC, to the second.
 *
 * @throws {UtilsArgumentError} `time` is not a valid `Date` in the years 0000–9999.
 */
export function time(time: Date): Uint8Array<ArrayBuffer> {
  check(derDateSchema, time, at("Der.time", "time"));
  return asn1Time(time);
}
