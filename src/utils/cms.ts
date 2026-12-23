/**
 * CMS SignedData (RFC 5652; PKCS #7 v1.5, RFC 2315, is its predecessor) — the one
 * implementation the library reads and writes it with.
 *
 * Internal. `Pkcs7.signDetached` (`documonster/utils`) checks its arguments and calls
 * {@link buildDetachedSignedData}; PDF signing calls the same function, and PDF's signature
 * reader parses with {@link parseCmsSignedData}.
 *
 * @see RFC 5652 — Cryptographic Message Syntax
 * @see RFC 5754 — SHA-2 in CMS
 * @see RFC 8017 — RSA PKCS #1 v1.5
 */

import { uint8ArrayEquals } from "./binary";
import { rsaSign, sha256 } from "./crypto";
import {
  TAG_OCTET_STRING,
  TAG_OID,
  TAG_SEQUENCE,
  TAG_SET,
  asn1ContextExplicit,
  asn1Encode,
  asn1IntegerValue,
  asn1Null,
  asn1OctetString,
  asn1Oid,
  asn1Parse,
  asn1ParseAll,
  asn1Reencode,
  asn1Sequence,
  asn1SetOf,
  asn1Time,
  decodeOid,
  derSetOfContent
} from "./der";
import type { Asn1Node } from "./der";
import { certificateIssuerAndSerial, findSignerCertificate, sha256WithRsaAlgorithm } from "./x509";

const OID_SIGNED_DATA = "1.2.840.113549.1.7.2";
const OID_DATA = "1.2.840.113549.1.7.1";
const OID_SHA256 = "2.16.840.1.101.3.4.2.1";
const OID_CONTENT_TYPE = "1.2.840.113549.1.9.3";
const OID_MESSAGE_DIGEST = "1.2.840.113549.1.9.4";
const OID_SIGNING_TIME = "1.2.840.113549.1.9.5";

// =============================================================================
// Parse
// =============================================================================

/** The first signer of a CMS SignedData, as verification needs it. */
export interface CmsSignedData {
  /**
   * The signer's certificate (DER): the embedded certificate the first SignerInfo names
   * by issuer and serial number or by subject key identifier — not merely the first
   * certificate in the set, which may belong to an issuer.
   */
  certificate: Uint8Array;
  /** The signature value. */
  signature: Uint8Array;
  /** The digest algorithm OID. */
  digestAlgorithmOid: string;
  /** The signed attributes (DER-encoded SET for hash computation). */
  signedAttrsRaw: Uint8Array;
  /** The message digest from signed attributes. */
  messageDigest: Uint8Array;
}

/**
 * Parse a PKCS#7 / CMS SignedData structure from DER bytes.
 * Extracts the first signer's info for verification.
 *
 * @throws when the bytes are not a SignedData, or no embedded certificate matches the
 *   signer's identifier.
 */
export function parseCmsSignedData(derBytes: Uint8Array): CmsSignedData {
  const root = asn1Parse(derBytes);

  // ContentInfo: SEQUENCE { contentType OID, content [0] EXPLICIT }
  if (root.tag !== TAG_SEQUENCE || root.children.length < 2) {
    throw new Error("Invalid PKCS#7: not a ContentInfo SEQUENCE");
  }

  const [contentType, content] = root.children;
  const oid = contentType.tag === TAG_OID ? decodeOid(contentType.bytes) : undefined;
  if (oid !== OID_SIGNED_DATA) {
    throw new Error(
      `Invalid PKCS#7: expected the SignedData OID, got ${oid ?? "no OBJECT IDENTIFIER"}`
    );
  }

  // content [0] EXPLICIT → SignedData SEQUENCE
  const signedData = content.tag === 0xa0 ? content.children[0] : undefined;
  if (!signedData || signedData.tag !== TAG_SEQUENCE) {
    throw new Error("Invalid PKCS#7: missing SignedData SEQUENCE");
  }

  // SignedData: version, digestAlgorithms, encapContentInfo, [0] certificates, [1] crls, signerInfos
  const children = signedData.children;

  // certificates [0] IMPLICIT
  const certificates: Uint8Array[] = [];
  for (const child of children) {
    if (child.tag === 0xa0) {
      for (const certNode of child.children) {
        if (certNode.tag === TAG_SEQUENCE) {
          certificates.push(asn1Reencode(certNode));
        }
      }
      break;
    }
  }
  if (certificates.length === 0) {
    throw new Error("PKCS#7: no certificate found");
  }

  // signerInfos SET (last SET in SignedData)
  let signerInfosSet: Asn1Node | undefined;
  for (let i = children.length - 1; i >= 0; i--) {
    if (children[i].tag === TAG_SET) {
      signerInfosSet = children[i];
      break;
    }
  }
  if (!signerInfosSet || signerInfosSet.children.length === 0) {
    throw new Error("PKCS#7: no signerInfos found");
  }

  // SignerInfo: version, sid, digestAlgorithm, [0] signedAttrs, signatureAlgorithm, signature
  const siChildren = signerInfosSet.children[0].children;

  const sid = siChildren[1];
  const certificate = sid ? findSignerCertificate(certificates, sid) : undefined;
  if (!certificate) {
    throw new Error("PKCS#7: no embedded certificate matches the signer identifier");
  }

  const digestAlgSeq = siChildren[2];
  const digestAlgOid =
    (digestAlgSeq && decodeOid(digestAlgSeq.children[0]?.bytes ?? new Uint8Array())) ?? "";

  // signedAttrs [0] IMPLICIT
  let signedAttrsRaw: Uint8Array = new Uint8Array();
  let messageDigest: Uint8Array = new Uint8Array();
  for (const child of siChildren) {
    if (child.tag === 0xa0) {
      // The signature is over the explicit SET OF form (RFC 5652 §5.4).
      signedAttrsRaw = asn1Encode(TAG_SET, child.bytes);
      for (const attr of asn1ParseAll(child.bytes)) {
        if (attr.tag !== TAG_SEQUENCE || attr.children.length < 2) {
          continue;
        }
        if (decodeOid(attr.children[0].bytes) === OID_MESSAGE_DIGEST) {
          const attrValueSet = attr.children[1];
          if (attrValueSet.children.length > 0) {
            messageDigest = new Uint8Array(attrValueSet.children[0].bytes);
          }
        }
      }
      break;
    }
  }

  // signature — last OCTET STRING in the SignerInfo
  let signature: Uint8Array = new Uint8Array();
  for (let i = siChildren.length - 1; i >= 0; i--) {
    if (siChildren[i].tag === TAG_OCTET_STRING) {
      signature = new Uint8Array(siChildren[i].bytes);
      break;
    }
  }

  return {
    certificate,
    signature,
    digestAlgorithmOid: digestAlgOid,
    signedAttrsRaw,
    messageDigest
  };
}

// =============================================================================
// Build
// =============================================================================

/** What {@link buildDetachedSignedData} signs with; checked by its caller. */
export interface DetachedSignedDataInput {
  /** The signer's DER X.509 certificate. */
  certificate: Uint8Array;
  /** The signer's DER PKCS #8 RSA private key. */
  privateKey: Uint8Array;
  /** Further DER certificates to embed, such as intermediates. */
  additionalCertificates?: readonly Uint8Array[];
  /** The signingTime attribute. */
  signingTime: Date;
}

/**
 * A DER ContentInfo holding a detached SignedData over `data`: SHA-256, RSA PKCS #1 v1.5, the
 * contentType, signingTime and messageDigest signed attributes, the signer named by
 * IssuerAndSerialNumber, and the signer's certificate with `additionalCertificates` embedded.
 *
 * The inputs are not checked here; `Pkcs7.signDetached` and PDF's `sign` do that first. `data`
 * is hashed before the first `await`, which is what lets `Pkcs7.signDetached` pass it uncopied.
 */
export async function buildDetachedSignedData(
  data: Uint8Array,
  input: DetachedSignedDataInput
): Promise<Uint8Array<ArrayBuffer>> {
  const { certificate, privateKey, additionalCertificates = [], signingTime } = input;
  const sha256Algorithm = asn1Sequence(asn1Oid(OID_SHA256), asn1Null());

  // signedAttrs: SET OF Attribute. The SignerInfo carries the content under [0] IMPLICIT, and
  // the signature is over the same content as a SET (RFC 5652 §5.4), so both are written from
  // one sorted encoding and cannot disagree.
  const signedAttrsContent = derSetOfContent([
    asn1Sequence(asn1Oid(OID_CONTENT_TYPE), asn1SetOf(asn1Oid(OID_DATA))),
    asn1Sequence(asn1Oid(OID_SIGNING_TIME), asn1SetOf(asn1Time(signingTime))),
    asn1Sequence(asn1Oid(OID_MESSAGE_DIGEST), asn1SetOf(asn1OctetString(sha256(data))))
  ]);
  const signature = await rsaSign(privateKey, asn1Encode(TAG_SET, signedAttrsContent));

  const { issuer, serial } = certificateIssuerAndSerial(certificate);
  const signerInfo = asn1Sequence(
    asn1IntegerValue(1n), // version 1: the sid is an IssuerAndSerialNumber
    asn1Sequence(issuer, serial),
    sha256Algorithm,
    asn1Encode(0xa0, signedAttrsContent), // signedAttrs [0] IMPLICIT
    sha256WithRsaAlgorithm(),
    asn1OctetString(signature)
  );

  // A certificate given twice is embedded once: a CertificateSet is a set of certificates,
  // and a repeat only lengthens the message.
  const certificates: Uint8Array[] = [];
  for (const cert of [certificate, ...additionalCertificates]) {
    if (!certificates.some(existing => uint8ArrayEquals(existing, cert))) {
      certificates.push(cert);
    }
  }

  const signedData = asn1Sequence(
    asn1IntegerValue(1n), // version 1: data content, v1 SignerInfo, X.509 certificates only
    asn1SetOf(sha256Algorithm), // digestAlgorithms
    asn1Sequence(asn1Oid(OID_DATA)), // encapContentInfo, detached: no eContent
    asn1Encode(0xa0, derSetOfContent(certificates)), // certificates [0] IMPLICIT SET OF
    asn1SetOf(signerInfo) // signerInfos
  );

  return asn1Sequence(asn1Oid(OID_SIGNED_DATA), asn1ContextExplicit(0, signedData));
}
