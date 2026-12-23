/**
 * X.509 certificates and PKCS #8 keys — the fields the CMS signer and PDF's signature
 * reader read from them, and the structural checks of signing material.
 *
 * Internal, and free of any cryptography: `Pdf.Builder#sign` checks its material through this
 * file when it is called, without loading the CMS and RSA code it needs only once a document is
 * actually signed.
 *
 * @see RFC 5280 — X.509 certificate profile
 * @see RFC 5208 — PKCS #8 PrivateKeyInfo
 */

import { uint8ArrayEquals } from "./binary";
import {
  TAG_BIT_STRING,
  TAG_BOOLEAN,
  TAG_INTEGER,
  TAG_OCTET_STRING,
  TAG_OID,
  TAG_SEQUENCE,
  asn1Null,
  asn1Oid,
  asn1Parse,
  asn1ParseExact,
  asn1Reencode,
  asn1Sequence,
  decodeInteger,
  decodeOid,
  decodeTime
} from "./der";
import type { Asn1Node } from "./der";

/** rsaEncryption, 1.2.840.113549.1.1.1 (RFC 8017 §A.1). */
const OID_RSA_ENCRYPTION = "1.2.840.113549.1.1.1";
/** sha256WithRSAEncryption, 1.2.840.113549.1.1.11 (RFC 8017 §A.2.4). */
const OID_SHA256_WITH_RSA = "1.2.840.113549.1.1.11";

/**
 * The AlgorithmIdentifier of `sha256WithRSAEncryption`, with the NULL parameters RFC 4055 §5
 * requires — what a certificate's signature and a SignerInfo's are both named by.
 */
export function sha256WithRsaAlgorithm(): Uint8Array<ArrayBuffer> {
  return asn1Sequence(asn1Oid(OID_SHA256_WITH_RSA), asn1Null());
}

/** The TBSCertificate fields read here, by name. */
interface TbsFields {
  serial: Asn1Node;
  issuer: Asn1Node;
  validity: Asn1Node;
  subject: Asn1Node;
  spki: Asn1Node | undefined;
  extensions: Asn1Node | undefined;
}

/** Split a certificate's TBSCertificate into the fields read here. */
function tbsFields(certDer: Uint8Array): TbsFields | undefined {
  const tbs = asn1Parse(certDer).children[0];
  if (!tbs) {
    return undefined;
  }
  // [0] version?, serial, signature, issuer, validity, subject, spki, …, [3] extensions?
  const at = tbs.children.length > 0 && (tbs.children[0].tag & 0xe0) === 0xa0 ? 1 : 0;
  const [serial, , issuer, validity, subject, spki] = tbs.children.slice(at);
  if (!serial || !issuer || !validity || !subject) {
    return undefined;
  }
  const extensions = tbs.children.find(child => child.tag === 0xa3);
  return { serial, issuer, validity, subject, spki, extensions };
}

function sameNode(a: Asn1Node, b: Asn1Node): boolean {
  return a.tag === b.tag && uint8ArrayEquals(a.bytes, b.bytes);
}

// =============================================================================
// Structural checks
// =============================================================================

/**
 * Why `certificate` is not a DER X.509 certificate this code can name a signer by, or
 * `undefined` when it is one. Only the structure is read; nothing is verified.
 */
export function certificateProblem(certificate: Uint8Array): string | undefined {
  let cert: Asn1Node;
  try {
    cert = asn1ParseExact(certificate);
  } catch (err) {
    return err instanceof Error ? err.message : String(err);
  }
  const tbs = cert.children[0];
  if (cert.tag !== TAG_SEQUENCE || cert.children.length < 3 || tbs?.tag !== TAG_SEQUENCE) {
    return "it is not a Certificate SEQUENCE { tbsCertificate, signatureAlgorithm, signature }";
  }
  // tbsCertificate: [0] version (optional), serialNumber, signature, issuer, …
  const first = (tbs.children[0]?.tag ?? 0) & 0xe0;
  const serialAt = first === 0xa0 ? 1 : 0;
  if (
    tbs.children[serialAt]?.tag !== TAG_INTEGER ||
    tbs.children[serialAt + 2]?.tag !== TAG_SEQUENCE
  ) {
    return "its tbsCertificate has no serial number and issuer";
  }
  return undefined;
}

/** Whether an AlgorithmIdentifier SEQUENCE names rsaEncryption. */
function isRsaAlgorithm(algorithm: Asn1Node | undefined): boolean {
  const oid = algorithm?.tag === TAG_SEQUENCE ? algorithm.children[0] : undefined;
  return oid?.tag === TAG_OID && decodeOid(oid.bytes) === OID_RSA_ENCRYPTION;
}

/**
 * Why `privateKey` is not a DER PKCS #8 RSA private key, or `undefined` when it is one. Only
 * the structure is read; whether the platform accepts the key is what importing it finds out.
 */
export function rsaPrivateKeyProblem(privateKey: Uint8Array): string | undefined {
  let key: Asn1Node;
  try {
    key = asn1ParseExact(privateKey);
  } catch (err) {
    return err instanceof Error ? err.message : String(err);
  }
  const [version, algorithm, body] = key.children;
  if (
    key.tag !== TAG_SEQUENCE ||
    version?.tag !== TAG_INTEGER ||
    algorithm?.tag !== TAG_SEQUENCE ||
    body?.tag !== TAG_OCTET_STRING
  ) {
    return "it is not a PKCS#8 PrivateKeyInfo SEQUENCE { version, algorithm, privateKey }";
  }
  if (!isRsaAlgorithm(algorithm)) {
    return "it is not an RSA key, and signing uses RSA PKCS#1 v1.5";
  }
  return undefined;
}

/**
 * Why `spki` is not a DER SubjectPublicKeyInfo, or `undefined` when it is one:
 * `SEQUENCE { algorithm AlgorithmIdentifier, subjectPublicKey BIT STRING }` (RFC 5280 §4.1).
 */
export function spkiProblem(spki: Uint8Array): string | undefined {
  let node: Asn1Node;
  try {
    node = asn1ParseExact(spki);
  } catch (err) {
    return err instanceof Error ? err.message : String(err);
  }
  const [algorithm, key] = node.children;
  if (
    node.tag !== TAG_SEQUENCE ||
    node.children.length !== 2 ||
    algorithm.tag !== TAG_SEQUENCE ||
    algorithm.children[0]?.tag !== TAG_OID ||
    key.tag !== TAG_BIT_STRING ||
    key.bytes.length < 2
  ) {
    return "it is not a SubjectPublicKeyInfo SEQUENCE { algorithm, subjectPublicKey }";
  }
  return undefined;
}

/** Whether a SubjectPublicKeyInfo node is for an RSA key. */
function isRsaSpkiNode(spki: Asn1Node | undefined): boolean {
  return spki?.tag === TAG_SEQUENCE && isRsaAlgorithm(spki.children[0]);
}

/** Whether a DER SubjectPublicKeyInfo is for an RSA key. */
export function isRsaSpki(spki: Uint8Array): boolean {
  try {
    return isRsaSpkiNode(asn1Parse(spki));
  } catch {
    return false;
  }
}

/**
 * The `subjectPublicKey` bits of a DER SubjectPublicKeyInfo, without the unused-bits octet —
 * what RFC 5280 §4.2.1.2 hashes for a key identifier.
 */
export function spkiKeyBits(spki: Uint8Array): Uint8Array {
  return asn1Parse(spki).children[1].bytes.subarray(1);
}

// =============================================================================
// Fields
// =============================================================================

/**
 * The SubjectPublicKeyInfo of an X.509 certificate, DER-encoded — what the platform's RSA
 * verify imports.
 *
 * @throws {Error} The certificate has no SubjectPublicKeyInfo.
 */
export function certificateSpki(certDer: Uint8Array): Uint8Array {
  const spki = tbsFields(certDer)?.spki;
  if (!spki || spki.tag !== TAG_SEQUENCE) {
    throw new Error("Invalid X.509 certificate: missing SubjectPublicKeyInfo");
  }
  return asn1Reencode(spki);
}

/** Whether an X.509 certificate's public key is an RSA key. */
export function hasRsaPublicKey(certDer: Uint8Array): boolean {
  try {
    return isRsaSpkiNode(tbsFields(certDer)?.spki);
  } catch {
    return false;
  }
}

/**
 * A certificate's issuer and serial number, each a complete DER encoding — the
 * IssuerAndSerialNumber a SignerInfo names its signer by (RFC 5652 §10.2.4).
 *
 * @throws {Error} The certificate has no issuer or serial number; check it with
 *   {@link certificateProblem} first.
 */
export function certificateIssuerAndSerial(certDer: Uint8Array): {
  issuer: Uint8Array;
  serial: Uint8Array;
} {
  const fields = tbsFields(certDer);
  if (!fields) {
    throw new Error("Invalid X.509 certificate: missing issuer or serial number");
  }
  return { issuer: asn1Reencode(fields.issuer), serial: asn1Reencode(fields.serial) };
}

/** A certificate's subject `Name`, DER — the issuer name of a certificate it signs. */
export function certificateSubjectName(certDer: Uint8Array): Uint8Array {
  const fields = tbsFields(certDer);
  if (!fields) {
    throw new Error("Invalid X.509 certificate: missing subject");
  }
  return asn1Reencode(fields.subject);
}

/**
 * The `subjectKeyIdentifier` a certificate carries, or `undefined` when it has none or cannot be
 * read.
 */
export function certificateSubjectKeyIdentifier(certDer: Uint8Array): Uint8Array | undefined {
  try {
    const fields = tbsFields(certDer);
    return fields && subjectKeyIdentifier(fields);
  } catch {
    return undefined;
  }
}

/**
 * A certificate's serial number, or `undefined` when the certificate cannot be read. A bigint:
 * RFC 5280 §4.1.2.2 allows twenty octets, past `Number`'s exact range, and XMLDSig and XAdES
 * name a certificate by the decimal form of this integer.
 */
export function certificateSerialNumber(certDer: Uint8Array): bigint | undefined {
  try {
    const serial = tbsFields(certDer)?.serial;
    if (serial?.tag !== TAG_INTEGER || serial.bytes.length === 0) {
      return undefined;
    }
    return decodeInteger(serial.bytes);
  } catch {
    return undefined;
  }
}

/**
 * Decode an X.520 `DirectoryString` (or one of the legacy string types a certificate may
 * use instead) to text.
 */
function decodeDirectoryString(node: Asn1Node): string {
  const bytes = node.bytes;
  switch (node.tag) {
    case 0x1e: {
      // BMPString — UTF-16BE
      let out = "";
      for (let i = 0; i + 1 < bytes.length; i += 2) {
        out += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
      }
      return out;
    }
    case 0x1c: {
      // UniversalString — UTF-32BE
      let out = "";
      for (let i = 0; i + 3 < bytes.length; i += 4) {
        const cp =
          ((bytes[i] << 24) | (bytes[i + 1] << 16) | (bytes[i + 2] << 8) | bytes[i + 3]) >>> 0;
        out += cp <= 0x10ffff ? String.fromCodePoint(cp) : "\ufffd";
      }
      return out;
    }
    case 0x14: // TeletexString (T61) — in practice Latin-1
      return new TextDecoder("latin1").decode(bytes);
    default:
      // UTF8String, PrintableString, IA5String, VisibleString
      return new TextDecoder().decode(bytes);
  }
}

/**
 * The subject common name (`CN`, OID 2.5.4.3) of an X.509 certificate, or `undefined`
 * when the certificate has none or cannot be read.
 */
export function certificateCommonName(certDer: Uint8Array): string | undefined {
  try {
    const subject = tbsFields(certDer)?.subject;
    if (!subject || subject.tag !== TAG_SEQUENCE) {
      return undefined;
    }
    for (const rdn of subject.children) {
      for (const attribute of rdn.children) {
        const [oid, value] = attribute.children;
        if (oid && value && oid.tag === TAG_OID && decodeOid(oid.bytes) === "2.5.4.3") {
          return decodeDirectoryString(value);
        }
      }
    }
  } catch {
    // An unreadable certificate has no name to report.
  }
  return undefined;
}

/**
 * The validity period (`notBefore`, `notAfter`) of an X.509 certificate, or `undefined`
 * when it cannot be read.
 */
export function certificateValidity(
  certDer: Uint8Array
): { notBefore: Date; notAfter: Date } | undefined {
  try {
    const validity = tbsFields(certDer)?.validity;
    const [from, to] = validity?.children ?? [];
    const notBefore = from && decodeTime(from);
    const notAfter = to && decodeTime(to);
    return notBefore && notAfter ? { notBefore, notAfter } : undefined;
  } catch {
    return undefined;
  }
}

/** The decoded value of a certificate's extension `oid`, or `undefined` when it has none. */
function extensionValue(fields: TbsFields, oid: string): Asn1Node | undefined {
  for (const extension of fields.extensions?.children[0]?.children ?? []) {
    const [id] = extension.children;
    const value = extension.children[extension.children.length - 1];
    if (id?.tag === TAG_OID && decodeOid(id.bytes) === oid && value) {
      return asn1Parse(value.bytes);
    }
  }
  return undefined;
}

/** The `subjectKeyIdentifier` extension (OID 2.5.29.14) of a certificate. */
function subjectKeyIdentifier(fields: TbsFields): Uint8Array | undefined {
  const inner = extensionValue(fields, "2.5.29.14");
  return inner?.tag === TAG_OCTET_STRING ? inner.bytes : undefined;
}

/**
 * Why a certificate cannot issue others, or `undefined` when it can — RFC 5280 §4.2.1.9: its
 * `basicConstraints` must assert `cA`, and §4.2.1.3: a `keyUsage` it carries must include
 * `keyCertSign`. A certificate with neither extension (an X.509 v1 root) is accepted, as
 * verifiers accept it as a trust anchor. Assumes {@link certificateProblem} has passed.
 */
export function certificateIssuerProblem(certDer: Uint8Array): string | undefined {
  const fields = tbsFields(certDer);
  if (!fields) {
    return undefined;
  }
  let constraints: Asn1Node | undefined;
  let usage: Asn1Node | undefined;
  try {
    constraints = extensionValue(fields, "2.5.29.19");
    usage = extensionValue(fields, "2.5.29.15");
  } catch {
    return "its basicConstraints or keyUsage is not DER";
  }
  if (constraints) {
    const [ca] = constraints.children;
    if (ca?.tag !== TAG_BOOLEAN || ca.bytes.length !== 1 || ca.bytes[0] === 0) {
      return "its basicConstraints do not mark it a CA";
    }
  }
  // KeyUsage ::= BIT STRING — the first octet counts unused bits; keyCertSign is bit 5.
  if (usage && (usage.tag !== TAG_BIT_STRING || ((usage.bytes[1] ?? 0) & 0x04) === 0)) {
    return "its keyUsage does not include keyCertSign";
  }
  return undefined;
}

/**
 * The certificate a SignerInfo's `sid` names: by issuer and serial number, or by
 * subject key identifier (RFC 5652 §5.3). `undefined` when no certificate matches —
 * the signature then names a key the message does not carry.
 */
export function findSignerCertificate(
  certificates: readonly Uint8Array[],
  sid: Asn1Node
): Uint8Array | undefined {
  for (const certificate of certificates) {
    let fields: TbsFields | undefined;
    try {
      fields = tbsFields(certificate);
    } catch {
      continue;
    }
    if (!fields) {
      continue;
    }
    if (sid.tag === TAG_SEQUENCE) {
      const [issuer, serial] = sid.children;
      if (issuer && serial && sameNode(issuer, fields.issuer) && sameNode(serial, fields.serial)) {
        return certificate;
      }
    } else if (sid.tag === 0x80) {
      let ski: Uint8Array | undefined;
      try {
        ski = subjectKeyIdentifier(fields);
      } catch {
        ski = undefined;
      }
      if (ski && uint8ArrayEquals(ski, sid.bytes)) {
        return certificate;
      }
    }
  }
  return undefined;
}
