/**
 * `Pkcs7` — CMS (PKCS #7) SignedData: detached signatures over bytes.
 *
 * `import { Pkcs7 } from "documonster/utils"` → `Pkcs7.signDetached(data, options)`.
 *
 * CMS, the Cryptographic Message Syntax of RFC 5652, is what PKCS #7 v1.5 (RFC 2315) became when
 * the IETF took it over; most tools and specifications still call a detached CMS signature a
 * "PKCS #7 signature", which is the name used here. The same signer writes the signature of a PDF
 * (`Pdf.Builder#sign`, `Pdf.Editor#sign`), so there is one CMS implementation in the library.
 */

import { buildDetachedSignedData, parseCmsSignedData } from "../cms";
import { rsaVerify } from "../crypto";
import { check, s } from "../schema";
import type { SchemaMatches } from "../schema";
import {
  certificateProblem,
  certificateSpki,
  hasRsaPublicKey,
  rsaPrivateKeyProblem
} from "../x509";
import { at as argumentAt, bytesSchema, derDateSchema, own, refuse as refuseAt } from "./arguments";
import type { UtilsPkcs7SignOptions } from "./types";

const WHERE = "Pkcs7.signDetached";

function at(field: string) {
  return argumentAt(WHERE, field);
}

function refuse(field: string, message: string, cause?: unknown) {
  return refuseAt(WHERE, field, message, cause);
}

const signOptionsSchema = s.object(
  {
    certificate: bytesSchema,
    privateKey: bytesSchema,
    additionalCertificates: s.readonlyArray(bytesSchema).optional(),
    signingTime: derDateSchema.optional()
  },
  { readonly: true, expected: "an options object" }
);
const _signOptionsMatch: SchemaMatches<typeof signOptionsSchema, UtilsPkcs7SignOptions> = true;

/**
 * A detached CMS SignedData over `data`, DER-encoded — the bytes of a `.p7s` file, of an Apple
 * Wallet pass's `signature`, or of a PDF's `/Contents`.
 *
 * What it builds (RFC 5652 §5, with the SHA-2 identifiers of RFC 5754):
 *
 * - a `ContentInfo` of type `signedData`, version 1, whose `encapContentInfo` is `id-data` with no
 *   `eContent`: the signature is **detached**, and a verifier is given `data` separately;
 * - one `SignerInfo`, version 1, naming the signer by `IssuerAndSerialNumber` from
 *   `options.certificate`; digest SHA-256, signature `sha256WithRSAEncryption` (RSA PKCS #1 v1.5,
 *   RFC 8017);
 * - the signed attributes `contentType` (`id-data`), `signingTime` and `messageDigest`
 *   (SHA-256 of `data`). The signature is over their DER `SET OF` encoding, and the SignerInfo
 *   carries the very same octets under `[0] IMPLICIT`;
 * - `certificates`, a `[0] IMPLICIT SET OF Certificate` holding `options.certificate` and every
 *   `options.additionalCertificates` entry, once each.
 *
 * The output is DER, not merely BER: every `SET OF` — the signed attributes, the certificates,
 * the digest algorithms — is sorted by encoding (X.690 §11.6), so verifiers that re-encode what
 * they read agree with what was signed. With a fixed `options.signingTime` the output is
 * deterministic: RSA PKCS #1 v1.5 has no randomness.
 *
 * Before anything is signed, `certificate` and every additional certificate must be a DER X.509
 * certificate (only the structure is read: nothing here checks a chain or a validity period),
 * `certificate`'s key must be RSA and `privateKey` a DER PKCS #8 RSA key. Before the result is
 * returned, the signature is verified with `certificate`'s public key, so a key that is not the
 * certificate's is refused here rather than by whoever verifies the signature.
 *
 * Asynchronous because signing goes through the platform: `node:crypto` on Node, Web Crypto in a
 * browser.
 *
 * @example
 * ```ts
 * import { Pkcs7 } from "documonster/utils";
 *
 * // An Apple Wallet pass: `signature` signs `manifest.json` and carries Apple's WWDR intermediate.
 * const signature = await Pkcs7.signDetached(manifestJson, {
 *   certificate: passCertificateDer,
 *   privateKey: passKeyPkcs8Der,
 *   additionalCertificates: [wwdrIntermediateDer]
 * });
 * ```
 *
 * The result verifies with `openssl cms -verify -binary -inform DER -in signature -content
 * manifest.json -CAfile root.pem`.
 *
 * @param data - The bytes to sign. They are not embedded.
 * @param options - The signer's certificate and key, the certificates to embed beside it, and the
 *   signing time.
 * @returns The DER-encoded `ContentInfo`.
 * @throws {UtilsArgumentError} `data` is not a `Uint8Array`; `options` or one of its fields is
 *   not of its type; a certificate is not a DER X.509 certificate; `options.privateKey` is not a
 *   DER PKCS #8 RSA private key, is refused by the platform, or is not the key of
 *   `options.certificate`; or `options.certificate`'s key is not RSA, or is refused by the
 *   platform.
 * @see RFC 5652 — Cryptographic Message Syntax (CMS)
 * @see RFC 5754 — Using SHA-2 Algorithms with CMS
 */
export async function signDetached(
  data: Uint8Array,
  options: UtilsPkcs7SignOptions
): Promise<Uint8Array<ArrayBuffer>> {
  check(bytesSchema, data, at("data"));
  check(signOptionsSchema, options, at("options"));

  const certificate = own(options.certificate);
  const privateKey = own(options.privateKey);
  const additionalCertificates = (options.additionalCertificates ?? []).map(own);
  const signingTime = options.signingTime ?? new Date();

  const certificates: [string, Uint8Array][] = [
    ["options.certificate", certificate],
    ...additionalCertificates.map((cert, i): [string, Uint8Array] => [
      `options.additionalCertificates[${i}]`,
      cert
    ])
  ];
  for (const [field, cert] of certificates) {
    const problem = certificateProblem(cert);
    if (problem !== undefined) {
      throw refuse(field, `is not a DER X.509 certificate — ${problem}`);
    }
  }
  if (!hasRsaPublicKey(certificate)) {
    throw refuse(
      "options.certificate",
      "is not a certificate for an RSA key, and signing uses RSA PKCS#1 v1.5"
    );
  }
  const keyProblem = rsaPrivateKeyProblem(privateKey);
  if (keyProblem !== undefined) {
    throw refuse("options.privateKey", `is not a DER PKCS#8 RSA private key — ${keyProblem}`);
  }

  let signedData: Uint8Array<ArrayBuffer>;
  try {
    // `data` is not copied: it is hashed before the signer first awaits, so a later edit by the
    // caller cannot reach what is signed, and a large document is not held twice.
    signedData = await buildDetachedSignedData(data, {
      certificate,
      privateKey,
      additionalCertificates,
      signingTime
    });
  } catch (err) {
    // Every structure has been checked, so what is left to refuse is the key itself: the
    // platform could not import it (`node:crypto` and Web Crypto each with an error of its own).
    throw refuse(
      "options.privateKey",
      `is not an RSA private key the platform can import — ${err instanceof Error ? err.message : String(err)}`,
      err
    );
  }

  // A signature by a key that is not the certificate's is well-formed and verifies nowhere;
  // a verifier rejects it without saying why (Apple Wallet does so silently), so check it once
  // here, at the cost of one RSA verification.
  const signed = parseCmsSignedData(signedData);
  let verified: boolean;
  try {
    verified = await rsaVerify(
      certificateSpki(certificate),
      signed.signature,
      signed.signedAttrsRaw
    );
  } catch (err) {
    // Only the structure of the certificate's key has been checked; importing it is the first
    // look the platform takes at its modulus and exponent.
    throw refuse(
      "options.certificate",
      `holds an RSA public key the platform cannot import — ${err instanceof Error ? err.message : String(err)}`,
      err
    );
  }
  if (!verified) {
    throw refuse("options.privateKey", "is not the private key of options.certificate");
  }
  return signedData;
}
