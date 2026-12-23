/**
 * A root → intermediate → leaf chain of RSA certificates, issued at test time with `X509.create`
 * and Web Crypto keys, so it runs unchanged in Node and in a browser. No key is committed: each
 * suite makes its own.
 */
import { Bytes, X509 } from "@utils/index";

/** A certificate and the key it certifies, both DER. */
export interface TestIdentity {
  /** DER X.509 certificate. */
  certificate: Uint8Array;
  /** DER PKCS #8 private key. */
  privateKey: Uint8Array;
}

const RSA = {
  name: "RSASSA-PKCS1-v1_5",
  hash: "SHA-256",
  modulusLength: 2048,
  publicExponent: new Uint8Array([1, 0, 1])
} as const;
const DAY = 24 * 60 * 60 * 1000;

async function exportKey(format: "spki" | "pkcs8", key: CryptoKey): Promise<Uint8Array> {
  return new Uint8Array(await globalThis.crypto.subtle.exportKey(format, key));
}

/** A new RSA identity, issued by `issuer` — or self-signed, a root, without one. */
export async function createIdentity(
  commonName: string,
  serial: number,
  options: { issuer?: TestIdentity; ca: boolean }
): Promise<TestIdentity> {
  const pair = await globalThis.crypto.subtle.generateKey(RSA, true, ["sign", "verify"]);
  const privateKey = await exportKey("pkcs8", pair.privateKey);
  const certificate = await X509.create({
    subject: { commonName },
    publicKey: await exportKey("spki", pair.publicKey),
    signingKey: options.issuer?.privateKey ?? privateKey,
    issuerCertificate: options.issuer?.certificate,
    serialNumber: BigInt(serial),
    notBefore: new Date(Date.now() - DAY),
    ca: options.ca
  });
  return { certificate, privateKey };
}

/** A root CA, an intermediate CA it certifies, and a leaf the intermediate certifies. */
export interface TestChain {
  root: TestIdentity;
  intermediate: TestIdentity;
  leaf: TestIdentity;
}

export async function createChain(): Promise<TestChain> {
  const root = await createIdentity("documonster test root", 1, { ca: true });
  const intermediate = await createIdentity("documonster test intermediate", 2, {
    issuer: root,
    ca: true
  });
  const leaf = await createIdentity("documonster test signer", 3, {
    issuer: intermediate,
    ca: false
  });
  return { root, intermediate, leaf };
}

/** A certificate for a P-256 key, issued by `issuer` — a signer an RSA-only signer cannot use. */
export async function createEcCertificate(issuer: TestIdentity): Promise<Uint8Array> {
  const pair = await globalThis.crypto.subtle.generateKey(
    { name: "ECDSA", namedCurve: "P-256" },
    true,
    ["sign", "verify"]
  );
  return X509.create({
    subject: { commonName: "documonster test ec" },
    publicKey: await exportKey("spki", pair.publicKey),
    signingKey: issuer.privateKey,
    issuerCertificate: issuer.certificate,
    serialNumber: 9n
  });
}

/** PEM armour for a DER certificate, as `openssl -CAfile` reads it. */
export function toPem(der: Uint8Array): string {
  const lines = Bytes.toBase64(der).match(/.{1,64}/g) ?? [];
  return `-----BEGIN CERTIFICATE-----\n${lines.join("\n")}\n-----END CERTIFICATE-----\n`;
}
