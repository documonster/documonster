/**
 * Generate a self-signed RSA certificate — an *input* to the signing examples,
 * not part of the library.
 *
 * Signing a PDF needs a certificate and a private key, and producing those is
 * not this library's job: in production they come from a CA, a keystore, or an
 * HSM. This file exists only so `pdf-signatures.ts` can run unattended, and it
 * lives beside the examples rather than under `__tests__/` for exactly that
 * reason — an example that imports from a test directory cannot be copied, and
 * the test tree is not a contract. The signature tests reuse it because they
 * need the same input.
 *
 * The key comes from Web Crypto and the certificate from `X509.create`
 * (`documonster/utils`), so it runs on Node and in a browser alike. The
 * equivalent on the command line, if you would rather supply your own:
 *
 * ```sh
 * openssl req -x509 -newkey rsa:2048 -nodes -days 365 \
 *   -subj "/CN=Example Signer" -outform DER -keyout key.der -out cert.der
 * ```
 *
 * Not bundled into any build: `tsconfig.esm.json` excludes `src/**\/examples/**`.
 */
import { X509 } from "@utils/index";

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
