/**
 * Generate a self-signed RSA certificate for the signed-PDF fixtures, with Web Crypto
 * and the published `X509.create` — the same as
 * `src/modules/pdf/examples/utils/self-signed-certificate.ts`, through this package's
 * only way into the core, its public exports.
 */
import { X509 } from "documonster/utils";

/** A self-signed certificate and its private key, both DER-encoded. */
export interface SelfSignedCertificate {
  /** DER-encoded X.509 certificate. */
  certificate: Uint8Array;
  /** DER-encoded PKCS#8 private key. */
  privateKey: Uint8Array;
}

/**
 * Generate a self-signed RSA certificate for development and testing.
 *
 * **Not for production use.** A fresh random RSA-2048 key pair from Web Crypto and an X.509 v3
 * certificate from `X509.create`, valid 2025-01-01 to 2035-01-01. Nothing trusts it, so a
 * signature made with it verifies cryptographically but establishes no identity.
 *
 * @param commonName - Certificate CN field. Default: "Test"
 * @returns DER-encoded certificate and private key
 */
export async function generateSelfSignedCertificate(
  commonName?: string
): Promise<SelfSignedCertificate> {
  const { subtle } = globalThis.crypto;
  const pair = await subtle.generateKey(
    {
      name: "RSASSA-PKCS1-v1_5",
      modulusLength: 2048,
      publicExponent: new Uint8Array([1, 0, 1]),
      hash: "SHA-256"
    },
    true,
    ["sign", "verify"]
  );
  const privateKey = new Uint8Array(await subtle.exportKey("pkcs8", pair.privateKey));
  const certificate = await X509.create({
    subject: { commonName: commonName ?? "Test" },
    publicKey: new Uint8Array(await subtle.exportKey("spki", pair.publicKey)),
    signingKey: privateKey,
    serialNumber: 1n,
    notBefore: new Date("2025-01-01T00:00:00Z"),
    notAfter: new Date("2035-01-01T00:00:00Z")
  });
  return { certificate, privateKey };
}
