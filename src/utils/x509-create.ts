/**
 * Issuing an X.509 v3 certificate — what `X509.create` (`documonster/utils`) does once it has
 * checked its arguments.
 *
 * Internal, and kept apart from `x509.ts` because it signs: `x509.ts` is the crypto-free reader
 * the PDF builder checks material with.
 *
 * @see RFC 5280 — Internet X.509 Public Key Infrastructure Certificate and CRL Profile
 */

import { hash, rsaSign } from "./crypto";
import {
  asn1BitString,
  asn1Boolean,
  asn1ContextExplicit,
  asn1Encode,
  asn1IntegerValue,
  asn1OctetString,
  asn1Oid,
  asn1PrintableString,
  asn1Sequence,
  asn1SetOf,
  asn1Time,
  asn1Utf8String
} from "./der";
import {
  certificateSpki,
  certificateSubjectKeyIdentifier,
  certificateSubjectName,
  sha256WithRsaAlgorithm,
  spkiKeyBits
} from "./x509";

/** The subject attributes a certificate is issued for. */
export interface CertificateName {
  commonName: string;
  organization?: string;
  organizationalUnit?: string;
  country?: string;
}

/** What {@link createCertificate} issues; checked by its caller. */
export interface CertificateInput {
  subject: CertificateName;
  /** The subject's DER SubjectPublicKeyInfo. */
  publicKey: Uint8Array;
  /** The issuer's DER PKCS #8 RSA private key — the subject's own when self-signed. */
  signingKey: Uint8Array;
  /** The issuer's certificate; omitted for a self-signed certificate. */
  issuerCertificate?: Uint8Array;
  serialNumber: bigint;
  notBefore: Date;
  notAfter: Date;
  ca: boolean;
}

/**
 * A `Name` of one attribute per RDN, most significant first (C, O, OU, CN) as RFC 4514 reads
 * them reversed. `countryName` is a PrintableString (RFC 5280 Appendix A); the rest UTF8String,
 * which RFC 5280 §4.1.2.6 requires of new certificates.
 */
function encodeName(name: CertificateName): Uint8Array<ArrayBuffer> {
  const attributes: [string, Uint8Array][] = [];
  if (name.country !== undefined) {
    attributes.push(["2.5.4.6", asn1PrintableString(name.country)]);
  }
  if (name.organization !== undefined) {
    attributes.push(["2.5.4.10", asn1Utf8String(name.organization)]);
  }
  if (name.organizationalUnit !== undefined) {
    attributes.push(["2.5.4.11", asn1Utf8String(name.organizationalUnit)]);
  }
  attributes.push(["2.5.4.3", asn1Utf8String(name.commonName)]);
  return asn1Sequence(
    ...attributes.map(([oid, value]) => asn1SetOf(asn1Sequence(asn1Oid(oid), value)))
  );
}

/** RFC 5280 §4.2.1.2 method (1): SHA-1 of the subjectPublicKey bits. */
function keyIdentifier(spki: Uint8Array): Uint8Array {
  return hash("SHA-1", spkiKeyBits(spki));
}

function extension(oid: string, critical: boolean, value: Uint8Array): Uint8Array {
  return critical
    ? asn1Sequence(asn1Oid(oid), asn1Boolean(true), asn1OctetString(value))
    : asn1Sequence(asn1Oid(oid), asn1OctetString(value));
}

/**
 * A DER X.509 v3 certificate for `input.publicKey`, signed with `input.signingKey` by
 * sha256WithRSAEncryption, with the extensions RFC 5280 asks of a conforming CA:
 *
 * - `basicConstraints` (critical): `cA` for a CA, absent (DEFAULT FALSE) otherwise;
 * - `keyUsage` (critical): `keyCertSign` and `cRLSign` for a CA, `digitalSignature` otherwise;
 * - `subjectKeyIdentifier`, and `authorityKeyIdentifier` naming the issuer's — the issuer
 *   certificate's own identifier when it carries one, so a chain links by the same value.
 */
export async function createCertificate(input: CertificateInput): Promise<Uint8Array<ArrayBuffer>> {
  const subjectName = encodeName(input.subject);
  const issuerName = input.issuerCertificate
    ? certificateSubjectName(input.issuerCertificate)
    : subjectName;
  const subjectKeyId = keyIdentifier(input.publicKey);
  // An issuer without a subjectKeyIdentifier is named by the identifier its key would have.
  const authorityKeyId = input.issuerCertificate
    ? (certificateSubjectKeyIdentifier(input.issuerCertificate) ??
      keyIdentifier(certificateSpki(input.issuerCertificate)))
    : subjectKeyId;

  const keyUsage = input.ca
    ? asn1BitString(new Uint8Array([0x06]), 1) // keyCertSign (5), cRLSign (6)
    : asn1BitString(new Uint8Array([0x80]), 7); // digitalSignature (0)
  const extensions = asn1Sequence(
    extension("2.5.29.19", true, input.ca ? asn1Sequence(asn1Boolean(true)) : asn1Sequence()),
    extension("2.5.29.15", true, keyUsage),
    extension("2.5.29.14", false, asn1OctetString(subjectKeyId)),
    // AuthorityKeyIdentifier ::= SEQUENCE { keyIdentifier [0] IMPLICIT KeyIdentifier, … }
    extension("2.5.29.35", false, asn1Sequence(asn1Encode(0x80, authorityKeyId)))
  );

  const algorithm = sha256WithRsaAlgorithm();
  const tbs = asn1Sequence(
    asn1ContextExplicit(0, asn1IntegerValue(2n)), // v3
    asn1IntegerValue(input.serialNumber),
    algorithm,
    issuerName,
    asn1Sequence(asn1Time(input.notBefore), asn1Time(input.notAfter)),
    subjectName,
    input.publicKey,
    asn1ContextExplicit(3, extensions)
  );
  const signature = await rsaSign(input.signingKey, tbs);
  return asn1Sequence(tbs, algorithm, asn1BitString(signature));
}
