/**
 * ASN.1 DER — the decoder and the encoder the signing code reads and writes CMS with.
 *
 * Internal. Shared by the CMS signer behind `Pkcs7` (`documonster/utils`) and by PDF's signature
 * reader and writer, which is why it sits at Layer 0 rather than in either.
 *
 * The encoder emits DER, not merely BER: a `SET OF` is sorted ({@link derSetOfContent}), because
 * X.690 §11.6 requires it and a verifier that re-encodes what it reads (the signed attributes
 * above all) computes over the sorted form.
 *
 * @see ITU-T X.690 — ASN.1 BER/DER encoding rules
 */

import { concatUint8Arrays } from "./binary";
import { DerParseError } from "./errors";

/** The constructed bit of an identifier octet. */
const ASN1_CONSTRUCTED = 0x20;

export const TAG_BOOLEAN = 0x01;
export const TAG_INTEGER = 0x02;
export const TAG_BIT_STRING = 0x03;
export const TAG_OCTET_STRING = 0x04;
const TAG_NULL = 0x05;
export const TAG_OID = 0x06;
const TAG_UTF8_STRING = 0x0c;
const TAG_PRINTABLE_STRING = 0x13;
export const TAG_UTC_TIME = 0x17;
export const TAG_GENERALIZED_TIME = 0x18;
export const TAG_SEQUENCE = 0x30;
export const TAG_SET = 0x31;

/** How deep {@link asn1Decode} follows constructed elements before refusing the input. */
export const MAX_DEPTH = 256;

/** A decoded DER element. */
export interface Asn1Node {
  tag: number;
  /** Raw bytes of the value (for primitive types). */
  bytes: Uint8Array;
  /** Child nodes (for constructed types). */
  children: Asn1Node[];
}

// =============================================================================
// Decode
// =============================================================================

/**
 * Decode a single DER element from `data` starting at `offset`, which must end by `limit`.
 * Returns the parsed node and the offset after the element.
 *
 * Every length must be in DER's minimal form, so an element written back from its node
 * ({@link asn1Reencode}) is the octets it was read from.
 *
 * @throws {DerParseError} The element is truncated, uses the high-tag-number form, its length is
 *   not DER, or it nests deeper than {@link MAX_DEPTH}.
 */
function asn1Decode(
  data: Uint8Array,
  offset: number,
  limit = data.length,
  depth = 0
): { node: Asn1Node; end: number } {
  // Each level costs two octets, so a megabyte could nest half a million deep and exhaust the
  // stack with a `RangeError`; nothing DER is used for nests past a few dozen.
  if (depth > MAX_DEPTH) {
    throw new DerParseError(`ASN.1: elements nested deeper than ${MAX_DEPTH}`);
  }
  if (offset + 2 > limit) {
    throw new DerParseError("ASN.1: unexpected end of data");
  }

  const tag = data[offset++];
  // Tag number 31 announces further identifier octets, which nothing this decodes uses; reading
  // the next octet as a length would misread the whole element.
  if ((tag & 0x1f) === 0x1f) {
    throw new DerParseError(
      "ASN.1: the high-tag-number form (tag numbers from 31) is not supported"
    );
  }
  let length = data[offset++];

  // Long-form length. DER has no indefinite form (`0x80`), and four length bytes already
  // exceed any buffer this can hold; reading either as a length used to produce a node
  // whose bytes were silently truncated.
  if (length & 0x80) {
    const numBytes = length & 0x7f;
    if (numBytes === 0 || numBytes > 4) {
      throw new DerParseError(
        numBytes === 0
          ? "ASN.1: indefinite length is not DER"
          : `ASN.1: a ${numBytes}-byte length is longer than any buffer`
      );
    }
    if (offset + numBytes > limit) {
      throw new DerParseError("ASN.1: unexpected end of data in a length");
    }
    length = 0;
    for (let i = 0; i < numBytes; i++) {
      length = length * 256 + data[offset++];
    }
    // X.690 §10.1: the fewest length octets — the short form below 128, no leading zero octet.
    if (length < 0x80 || data[offset - numBytes] === 0) {
      throw new DerParseError(
        `ASN.1: a length of ${length} written in ${numBytes} octet${numBytes === 1 ? "" : "s"} is not DER`
      );
    }
  }

  const valueStart = offset;
  const valueEnd = offset + length;
  if (valueEnd > limit) {
    throw new DerParseError(`ASN.1: an element of ${length} bytes runs past the end of the data`);
  }
  const bytes = data.subarray(valueStart, valueEnd);

  const children: Asn1Node[] = [];
  if ((tag & ASN1_CONSTRUCTED) !== 0) {
    let childOffset = valueStart;
    while (childOffset < valueEnd) {
      const result = asn1Decode(data, childOffset, valueEnd, depth + 1);
      children.push(result.node);
      childOffset = result.end;
    }
  }

  return { node: { tag, bytes, children }, end: valueEnd };
}

/**
 * Decode the DER element at the start of `data`; bytes after it are ignored, as the zero padding
 * after a PDF signature's CMS is.
 *
 * @throws {DerParseError} The bytes are not DER.
 */
export function asn1Parse(data: Uint8Array): Asn1Node {
  return asn1Decode(data, 0).node;
}

/**
 * Decode `data` as exactly one DER element — what a caller hands over as "a certificate" or "a
 * key" must not carry bytes after it, which would be written on into whatever embeds it.
 *
 * @throws {DerParseError} The bytes are not DER, or not one element.
 */
export function asn1ParseExact(data: Uint8Array): Asn1Node {
  const { node, end } = asn1Decode(data, 0);
  if (end !== data.length) {
    const extra = data.length - end;
    throw new DerParseError(`ASN.1: ${extra} byte${extra === 1 ? "" : "s"} after the element`);
  }
  return node;
}

/**
 * Decode every DER element in `data`, back to back — the content of a SEQUENCE or SET.
 *
 * @throws {DerParseError} The bytes are not DER.
 */
export function asn1ParseAll(data: Uint8Array): Asn1Node[] {
  const nodes: Asn1Node[] = [];
  let offset = 0;
  while (offset < data.length) {
    const result = asn1Decode(data, offset);
    nodes.push(result.node);
    offset = result.end;
  }
  return nodes;
}

/**
 * An OBJECT IDENTIFIER's content octets as dotted text, or `undefined` when they are not one
 * (X.690 §8.19): empty, ending inside a subidentifier, a subidentifier with a leading `0x80`,
 * or an arc past `Number.MAX_SAFE_INTEGER`, which could not be told from its neighbours.
 */
export function decodeOid(bytes: Uint8Array): string | undefined {
  const arcs: number[] = [];
  let value = 0;
  let start = true;
  for (const byte of bytes) {
    if (start && byte === 0x80) {
      return undefined;
    }
    value = value * 128 + (byte & 0x7f);
    if (!Number.isSafeInteger(value)) {
      return undefined;
    }
    start = (byte & 0x80) === 0;
    if (start) {
      arcs.push(value);
      value = 0;
    }
  }
  if (arcs.length === 0 || !start) {
    return undefined;
  }
  // X.690 §8.19.4: the first subidentifier is 40 * first + second, and the first arc is 0, 1 or 2.
  const first = arcs[0] < 80 ? Math.floor(arcs[0] / 40) : 2;
  return [first, arcs[0] - 40 * first, ...arcs.slice(1)].join(".");
}

/** The value of an INTEGER's content octets (two's complement, big-endian). */
export function decodeInteger(bytes: Uint8Array): bigint {
  let value = 0n;
  for (const byte of bytes) {
    value = (value << 8n) | BigInt(byte);
  }
  return bytes.length > 0 && bytes[0] & 0x80 ? value - (1n << BigInt(bytes.length * 8)) : value;
}

/**
 * A `UTCTime` or `GeneralizedTime` (UTC forms, `Z`), or `undefined` for another tag, a form
 * that is not one of those, or a field out of its range (month 13, the 30th of February). A
 * two-digit UTCTime year is 19xx from 50 and 20xx below it (RFC 5280 §4.1.2.5.1). The seconds
 * may be omitted, as BER allows, though DER and RFC 5280 always write them.
 */
export function decodeTime(node: Pick<Asn1Node, "tag" | "bytes">): Date | undefined {
  const text = new TextDecoder("latin1").decode(node.bytes);
  const match =
    node.tag === TAG_UTC_TIME
      ? /^(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})?Z$/.exec(text)
      : node.tag === TAG_GENERALIZED_TIME
        ? /^(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})?(?:\.(\d+))?Z$/.exec(text)
        : null;
  if (!match) {
    return undefined;
  }
  let year = Number(match[1]);
  if (node.tag === TAG_UTC_TIME) {
    year += year >= 50 ? 1900 : 2000;
  }
  const [month, day, hours, minutes, seconds] = match.slice(2, 7).map(field => Number(field ?? 0));
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  date.setUTCHours(
    hours,
    minutes,
    seconds,
    match[7] === undefined ? 0 : Math.floor(Number(`0.${match[7]}`) * 1000)
  );
  // `Date` carries an overflowing field into the next one, so a field out of range shows as a
  // date that no longer reads back as the fields it was set from.
  const inRange =
    date.getUTCMonth() === month - 1 &&
    date.getUTCDate() === day &&
    date.getUTCHours() === hours &&
    date.getUTCMinutes() === minutes &&
    date.getUTCSeconds() === seconds;
  return inRange ? date : undefined;
}

// =============================================================================
// Encode
// =============================================================================

function encodeLength(length: number): Uint8Array<ArrayBuffer> {
  if (length < 0x80) {
    return new Uint8Array([length]);
  }
  const bytes: number[] = [];
  for (let l = length; l > 0; l = Math.floor(l / 256)) {
    bytes.unshift(l % 256);
  }
  return new Uint8Array([0x80 | bytes.length, ...bytes]);
}

/** One TLV: `tag`, the DER length of `value`, `value`. */
export function asn1Encode(tag: number, value: Uint8Array): Uint8Array<ArrayBuffer> {
  const length = encodeLength(value.length);
  const result = new Uint8Array(1 + length.length + value.length);
  result[0] = tag;
  result.set(length, 1);
  result.set(value, 1 + length.length);
  return result;
}

/** A decoded node written back as the element it was read from. */
export function asn1Reencode(node: Asn1Node): Uint8Array<ArrayBuffer> {
  return asn1Encode(node.tag, node.bytes);
}

/** A SEQUENCE of `children`, in the order given — a SEQUENCE's order is its meaning. */
export function asn1Sequence(...children: Uint8Array[]): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_SEQUENCE, concatUint8Arrays(children));
}

/**
 * X.690 §11.6: the order of a DER `SET OF` — the encodings compared as octet strings, the
 * shorter padded at its end with zero octets.
 */
export function compareDer(a: Uint8Array, b: Uint8Array): number {
  const shared = Math.min(a.length, b.length);
  for (let i = 0; i < shared; i++) {
    if (a[i] !== b[i]) {
      return a[i] - b[i];
    }
  }
  // Past the shared prefix the shorter reads as zeros, so the longer sorts after it only
  // where it carries a non-zero octet.
  const longer = a.length > b.length ? a : b;
  for (let i = shared; i < longer.length; i++) {
    if (longer[i] !== 0) {
      return longer === a ? 1 : -1;
    }
  }
  return 0;
}

/**
 * The content octets of a DER `SET OF` holding `elements` — each a complete encoding, sorted
 * by {@link compareDer}. Without its tag, so the same content can be written as a `SET`
 * (`0x31`) or under an IMPLICIT context tag (`[0]`, `0xA0`) and the two agree byte for byte.
 */
export function derSetOfContent(elements: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  return concatUint8Arrays([...elements].sort(compareDer));
}

/** A DER `SET OF` holding `elements`, sorted as X.690 §11.6 requires. */
export function asn1SetOf(...elements: Uint8Array[]): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_SET, derSetOfContent(elements));
}

/** `[tagNumber] EXPLICIT` around one complete encoding. */
export function asn1ContextExplicit(tagNumber: number, value: Uint8Array): Uint8Array<ArrayBuffer> {
  return asn1Encode(0xa0 | tagNumber, value);
}

/**
 * An OBJECT IDENTIFIER from dotted text. The first two arcs share one subidentifier
 * (`40 * first + second`, X.690 §8.19.4), and every subidentifier is base 128 — arithmetic, not
 * bitwise, so an arc past 2^31 is encoded rather than truncated.
 */
export function asn1Oid(oid: string): Uint8Array<ArrayBuffer> {
  const parts = oid.split(".").map(Number);
  const bytes: number[] = [];
  for (const arc of [40 * parts[0] + parts[1], ...parts.slice(2)]) {
    const enc: number[] = [arc % 128];
    for (let v = Math.floor(arc / 128); v > 0; v = Math.floor(v / 128)) {
      enc.push(0x80 | (v % 128));
    }
    bytes.push(...enc.reverse());
  }
  return asn1Encode(TAG_OID, new Uint8Array(bytes));
}

/** An OCTET STRING. */
export function asn1OctetString(value: Uint8Array): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_OCTET_STRING, value);
}

/** NULL — the parameters of an RSA or SHA-2 AlgorithmIdentifier. */
export function asn1Null(): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_NULL, new Uint8Array());
}

/** BOOLEAN; DER writes TRUE as `0xFF`. */
export function asn1Boolean(value: boolean): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_BOOLEAN, new Uint8Array([value ? 0xff : 0x00]));
}

/** An INTEGER from its value, in the fewest two's-complement octets (X.690 §8.3.2). */
export function asn1IntegerValue(value: bigint): Uint8Array<ArrayBuffer> {
  const bytes: number[] = [];
  let v = value;
  for (;;) {
    const byte = Number(v & 0xffn);
    bytes.unshift(byte);
    v >>= 8n;
    // Done once the remaining value is all sign bits and the top octet carries the same sign.
    if ((v === 0n && (byte & 0x80) === 0) || (v === -1n && (byte & 0x80) !== 0)) {
      break;
    }
  }
  return asn1Encode(TAG_INTEGER, new Uint8Array(bytes));
}

/** A BIT STRING of `bytes`, the last `unusedBits` bits of which are padding. */
export function asn1BitString(bytes: Uint8Array, unusedBits = 0): Uint8Array<ArrayBuffer> {
  const value = new Uint8Array(bytes.length + 1);
  value[0] = unusedBits;
  value.set(bytes, 1);
  return asn1Encode(TAG_BIT_STRING, value);
}

/** A UTF8String. */
export function asn1Utf8String(text: string): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_UTF8_STRING, new TextEncoder().encode(text));
}

/** A PrintableString; the caller has checked `text` is in its repertoire. */
export function asn1PrintableString(text: string): Uint8Array<ArrayBuffer> {
  return asn1Encode(TAG_PRINTABLE_STRING, new TextEncoder().encode(text));
}

/** Whether `text` is in PrintableString's repertoire (X.680 §41.4). */
export function isPrintableString(text: string): boolean {
  return /^[A-Za-z0-9 '()+,\-./:=?]*$/.test(text);
}

/**
 * A time as RFC 5280 §4.1.2.5 and RFC 5652 §11.3 both require it: UTCTime for 1950 through 2049,
 * GeneralizedTime otherwise — in UTC, to the second, with no fraction (X.509 forbids one, and
 * X.690 §11.7 would omit a zero one).
 */
export function asn1Time(time: Date): Uint8Array<ArrayBuffer> {
  const pad = (n: number, width = 2) => String(n).padStart(width, "0");
  const year = time.getUTCFullYear();
  const rest = `${pad(time.getUTCMonth() + 1)}${pad(time.getUTCDate())}${pad(time.getUTCHours())}${pad(time.getUTCMinutes())}${pad(time.getUTCSeconds())}Z`;
  const utc = year >= 1950 && year <= 2049;
  return asn1Encode(
    utc ? TAG_UTC_TIME : TAG_GENERALIZED_TIME,
    new TextEncoder().encode(utc ? `${pad(year % 100)}${rest}` : `${pad(year, 4)}${rest}`)
  );
}
