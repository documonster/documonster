/**
 * `X509` — issuing X.509 v3 certificates: a self-signed root, or a certificate an issuer signs.
 *
 * `import { X509 } from "documonster/utils"` → `X509.create(options)`.
 *
 * For test and development material — a chain to sign PDFs or Apple Wallet passes with in CI, a
 * local root to trust — not a certificate authority: it writes what RFC 5280 asks of a conforming
 * CA's certificate and keeps no state, no revocation and no policy. Keys come from the platform:
 * Web Crypto's `crypto.subtle.generateKey` with `exportKey("spki" | "pkcs8")`, or `node:crypto`'s
 * `generateKeyPair` with `export({ format: "der" })`.
 */

import { rsaVerify } from "../crypto";
import { asn1Parse, asn1Reencode } from "../der";
import { randomBytes } from "../random-bytes";
import { check, fail, s } from "../schema";
import type { SchemaMatches } from "../schema";
import {
  certificateIssuerProblem,
  certificateProblem,
  certificateSpki,
  hasRsaPublicKey,
  isRsaSpki,
  rsaPrivateKeyProblem,
  spkiProblem
} from "../x509";
import { createCertificate } from "../x509-create";
import { at as argumentAt, bytesSchema, derDateSchema, own, refuse as refuseAt } from "./arguments";
import type { UtilsX509CreateOptions, UtilsX509Name } from "./types";

const WHERE = "X509.create";

function at(field: string) {
  return argumentAt(WHERE, field);
}

function refuse(field: string, message: string, cause?: unknown) {
  return refuseAt(WHERE, field, message, cause);
}

/** RFC 5280 Appendix A: `ub-common-name`, `ub-organization-name` and `ub-organizational-unit-name` are 64. */
const nameAttributeSchema = s
  .string({ nonEmpty: true })
  .refine(text => [...text].length <= 64, "a non-empty string of at most 64 characters");

const nameShape = s.object(
  {
    commonName: nameAttributeSchema,
    organization: nameAttributeSchema.optional(),
    organizationalUnit: nameAttributeSchema.optional(),
    country: s
      .string()
      .refine(c => /^[A-Z]{2}$/.test(c), "a two-letter country code")
      .optional()
  },
  { readonly: true }
);
const _nameMatch: SchemaMatches<typeof nameShape, UtilsX509Name> = true;

/** RFC 5280 §4.1.2.2: positive, and at most 20 octets. */
const serialSchema = s.custom<bigint>(
  v => typeof v === "bigint" && v > 0n && v < 1n << 159n,
  "a positive bigint of at most 20 octets"
);

const createShape = s.object(
  {
    subject: nameShape,
    publicKey: bytesSchema,
    signingKey: bytesSchema,
    issuerCertificate: bytesSchema.optional(),
    serialNumber: serialSchema.optional(),
    notBefore: derDateSchema.optional(),
    notAfter: derDateSchema.optional(),
    ca: s.boolean().optional()
  },
  { readonly: true, expected: "an options object" }
);
const _createMatch: SchemaMatches<typeof createShape, UtilsX509CreateOptions> = true;

/**
 * Sixteen random octets with the top bit cleared, so positive with no padding octet, and the
 * lowest bit of the first set, so never short: 126 random bits.
 */
function randomSerial(): bigint {
  const bytes = randomBytes(16);
  bytes[0] = (bytes[0] & 0x7f) | 0x01;
  let value = 0n;
  for (const byte of bytes) {
    value = (value << 8n) | BigInt(byte);
  }
  return value;
}

/** A time truncated to the second, which is all a certificate holds. */
function toSecond(time: Date): Date {
  return new Date(Math.floor(time.getTime() / 1000) * 1000);
}

/**
 * A DER X.509 v3 certificate for `options.publicKey`, signed with `options.signingKey` by
 * `sha256WithRSAEncryption` — self-signed without `options.issuerCertificate`, issued by it with
 * one.
 *
 * It carries the extensions RFC 5280 asks of a conforming CA, so `openssl verify -x509_strict`
 * accepts the chain it builds — not a TLS server's chain, though: it writes no
 * `subjectAltName` and no `extendedKeyUsage`.
 *
 * - `basicConstraints` (critical): `cA` when `options.ca`;
 * - `keyUsage` (critical): `keyCertSign` and `cRLSign` for a CA, `digitalSignature` otherwise;
 * - `subjectKeyIdentifier` (SHA-1 of the key, RFC 5280 §4.2.1.2), and `authorityKeyIdentifier`
 *   naming the issuer's — its own identifier when its certificate carries one.
 *
 * The subject is written one attribute per RDN, `C`, `O`, `OU`, `CN`: `countryName` as a
 * PrintableString, the others as UTF8String. Validity is to the second, as UTCTime through 2049
 * and GeneralizedTime after.
 *
 * Before it is returned the certificate is verified with the issuer's public key — or, self-signed,
 * with `options.publicKey` — so a signing key that is not the issuer's is refused here rather than
 * by whoever builds the chain.
 *
 * @example
 * ```ts
 * import { X509 } from "documonster/utils";
 *
 * const rsa = { name: "RSASSA-PKCS1-v1_5", modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: "SHA-256" };
 * const der = async (format: "spki" | "pkcs8", key: CryptoKey) =>
 *   new Uint8Array(await crypto.subtle.exportKey(format, key));
 *
 * const rootKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
 * const rootKey = await der("pkcs8", rootKeys.privateKey);
 * const root = await X509.create({
 *   subject: { commonName: "Test Root" },
 *   publicKey: await der("spki", rootKeys.publicKey),
 *   signingKey: rootKey,
 *   ca: true
 * });
 *
 * const leafKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
 * const leaf = await X509.create({
 *   subject: { commonName: "Test Signer", organization: "Example" },
 *   publicKey: await der("spki", leafKeys.publicKey),
 *   signingKey: rootKey,
 *   issuerCertificate: root
 * });
 * ```
 *
 * @param options - The subject and its key, the signer, the serial number and the validity.
 * @returns The DER-encoded certificate.
 * @throws {UtilsArgumentError} An option is missing or not of its type; a name attribute is
 *   longer than RFC 5280's 64 characters; `options.notAfter` is not after `options.notBefore`, or
 *   is omitted with `options.notBefore` less than a year before the year 10000;
 *   `options.publicKey` is not a DER SubjectPublicKeyInfo, or is one the platform cannot import;
 *   `options.signingKey` is not a DER PKCS #8 RSA key, is refused by the platform, or is not the
 *   issuer's; `options.issuerCertificate` is not a DER X.509 certificate for an RSA key the
 *   platform can import, or is one that cannot issue (its `basicConstraints` lack `cA`, or its `keyUsage` lacks
 *   `keyCertSign`); or a
 *   self-signed certificate's `options.publicKey` is not RSA.
 * @see RFC 5280 — Internet X.509 Public Key Infrastructure Certificate and CRL Profile
 */
export async function create(options: UtilsX509CreateOptions): Promise<Uint8Array<ArrayBuffer>> {
  check(createShape, options, at("options"));

  const notBefore = toSecond(options.notBefore ?? new Date());
  let notAfter: Date;
  if (options.notAfter === undefined) {
    notAfter = new Date(notBefore.getTime() + 365 * 24 * 60 * 60 * 1000);
    // The default is a year on, so it is `notBefore` that leaves no room for it in GeneralizedTime.
    if (!derDateSchema.is(notAfter)) {
      throw fail(
        at("options"),
        ".notBefore",
        "a time a year before the year 10000 when options.notAfter is omitted",
        notBefore.toISOString()
      );
    }
  } else {
    notAfter = toSecond(options.notAfter);
    if (notAfter.getTime() <= notBefore.getTime()) {
      throw fail(
        at("options"),
        ".notAfter",
        `a time after options.notBefore, ${notBefore.toISOString()} (to the second)`,
        options.notAfter.toISOString()
      );
    }
  }

  const publicKey = own(options.publicKey);
  const signingKey = own(options.signingKey);
  const issuerCertificate =
    options.issuerCertificate === undefined ? undefined : own(options.issuerCertificate);

  const keyProblem = spkiProblem(publicKey);
  if (keyProblem !== undefined) {
    throw refuse("options.publicKey", `is not a DER SubjectPublicKeyInfo — ${keyProblem}`);
  }
  const signingProblem = rsaPrivateKeyProblem(signingKey);
  if (signingProblem !== undefined) {
    throw refuse("options.signingKey", `is not a DER PKCS#8 RSA private key — ${signingProblem}`);
  }
  let verifyingKey: Uint8Array;
  if (issuerCertificate) {
    const problem = certificateProblem(issuerCertificate);
    if (problem !== undefined) {
      throw refuse("options.issuerCertificate", `is not a DER X.509 certificate — ${problem}`);
    }
    if (!hasRsaPublicKey(issuerCertificate)) {
      throw refuse(
        "options.issuerCertificate",
        "is not a certificate for an RSA key, and certificates are signed with RSA"
      );
    }
    verifyingKey = certificateSpki(issuerCertificate);
    // Its key is read to name it (the authorityKeyIdentifier) as well as to verify with.
    const issuerKeyProblem = spkiProblem(verifyingKey);
    if (issuerKeyProblem !== undefined) {
      throw refuse(
        "options.issuerCertificate",
        `holds no DER SubjectPublicKeyInfo — ${issuerKeyProblem}`
      );
    }
    const issuing = certificateIssuerProblem(issuerCertificate);
    if (issuing !== undefined) {
      throw refuse("options.issuerCertificate", `cannot issue certificates — ${issuing}`);
    }
  } else {
    if (!isRsaSpki(publicKey)) {
      throw refuse(
        "options.publicKey",
        "is not an RSA key, and a self-signed certificate is signed by its own key with RSA"
      );
    }
    verifyingKey = publicKey;
  }

  let certificate: Uint8Array<ArrayBuffer>;
  try {
    certificate = await createCertificate({
      subject: options.subject,
      publicKey,
      signingKey,
      issuerCertificate,
      serialNumber: options.serialNumber ?? randomSerial(),
      notBefore,
      notAfter,
      ca: options.ca ?? false
    });
  } catch (err) {
    // Every structure has been checked, so what is left to refuse is the key itself.
    throw refuse(
      "options.signingKey",
      `is not an RSA private key the platform can import — ${err instanceof Error ? err.message : String(err)}`,
      err
    );
  }

  // Certificate ::= SEQUENCE { tbsCertificate, signatureAlgorithm, signatureValue BIT STRING }
  const [tbs, , signature] = asn1Parse(certificate).children;
  let verified: boolean;
  try {
    verified = await rsaVerify(verifyingKey, signature.bytes.subarray(1), asn1Reencode(tbs));
  } catch (err) {
    // Only the structure of the verifying key has been checked; importing it is the first look
    // the platform takes at its modulus and exponent.
    throw refuse(
      issuerCertificate ? "options.issuerCertificate" : "options.publicKey",
      `${issuerCertificate ? "holds" : "is"} an RSA public key the platform cannot import — ${err instanceof Error ? err.message : String(err)}`,
      err
    );
  }
  if (!verified) {
    throw refuse(
      "options.signingKey",
      issuerCertificate
        ? "is not the private key of options.issuerCertificate"
        : "is not the private key of options.publicKey"
    );
  }
  return certificate;
}
