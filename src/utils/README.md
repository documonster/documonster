# Utils

[中文](README_zh.md)

Format-neutral building blocks, with one behaviour on Node.js, Bun and every supported browser:
byte and text conversions the platforms offer unevenly, and the signing material no document
format owns — a DER codec, X.509 certificates and detached CMS (PKCS #7) signatures.

```ts
import { Bytes, Der, Pkcs7, X509 } from "documonster/utils";
// Bytes.fromBase64, Bytes.toBase64, Bytes.fromHex, Bytes.toHex, Bytes.concat,
// Bytes.fromText, Bytes.toText, Bytes.random
// Der.parse, Der.sequence, Der.setOf, Der.oid, Der.integer, Der.time, … (see below)
// X509.create
// Pkcs7.signDetached
```

## Why

- **Base64** — `Uint8Array.fromBase64` / `toBase64` are ES2026: absent from Node 22 and 24 and
  from browsers older than Chrome 140, Firefox 133 and Safari 18.2. The decoders that stand in
  for them disagree about malformed text — Node's `Buffer.from(text, "base64")` skips characters
  it does not know, `atob` throws a `DOMException`. `Bytes.fromBase64` refuses them everywhere,
  and uses the native decoder where there is one. Its names and options are the native ones.
- **Hex** — `Uint8Array.fromHex` / `toHex` are ES2026 too, with the same gaps. `Bytes.fromHex`
  takes pairs of `0-9`, `a-f`, `A-F` and nothing else; `Bytes.toHex` writes lower case.
- **Concatenation** — there is no native `Uint8Array` concatenation; `Buffer.concat` is Node's.
- **Random bytes** — `crypto.getRandomValues` refuses more than 65,536 bytes in one call;
  `Bytes.random` fills in pieces.
- **Text** — `TextEncoder` / `TextDecoder`, with a refusal reported as this entry's error.

Every result is a plain `Uint8Array` over an `ArrayBuffer` of its own: never a Node `Buffer`, and
never a view of memory something else holds.

## Usage

```ts
import { Bytes, UtilsArgumentError } from "documonster/utils";

const bytes = Bytes.fromBase64("aGVsbG8=");
Bytes.toText(bytes); // "hello"
Bytes.toBase64(bytes, { alphabet: "base64url", omitPadding: true }); // "aGVsbG8"

Bytes.concat([Bytes.fromText("a"), Bytes.random(16)]);

try {
  Bytes.fromBase64("aGVs!bG8=");
} catch (error) {
  if (error instanceof UtilsArgumentError) {
    console.log(error.field); // "text"
  }
}
```

## Base64 rules

ASCII white space is ignored anywhere. Padding is optional, but padding that is present must
complete the last group (`YQ` and `YQ==` are read, `YQ=` is refused). Any other character outside
the alphabet is refused — including the other alphabet's `+` `/` or `-` `_` — and so is a lone
final character. These are the rules of `atob` and of `Uint8Array.fromBase64` in its default
mode.

## Detached signatures (`Pkcs7`)

`Pkcs7.signDetached(data, options)` returns a DER-encoded CMS SignedData (RFC 5652, the
standardised PKCS #7) over `data`, which is not embedded: SHA-256 and RSA PKCS #1 v1.5 (RFC 5754),
the signed attributes `contentType`, `signingTime` and `messageDigest`, the signer named by issuer
and serial number, and the signer's certificate plus `additionalCertificates` embedded. It is what
an Apple Wallet pass's `signature` file, a `.p7s` file or a PDF's `/Contents` holds — PDF signing
uses this same signer.

```ts
import { Pkcs7 } from "documonster/utils";

const signature = await Pkcs7.signDetached(manifestJson, {
  certificate: passCertificateDer, // DER X.509, RSA key
  privateKey: passKeyPkcs8Der, // DER PKCS #8
  additionalCertificates: [wwdrIntermediateDer] // the intermediates a verifier may lack
});
```

- **DER, not merely BER.** Every `SET OF` — the signed attributes, the certificates, the digest
  algorithms — is sorted by encoding (X.690 §11.6), and the signature is over exactly the
  attributes that are embedded. A verifier that re-encodes what it reads agrees with what was
  signed.
- **The chain is yours to give.** Pass the intermediates between the signer and a root the
  verifier trusts; they may come in any order, and a certificate given twice is embedded once.
  Apple Wallet refuses a pass whose signature lacks the WWDR intermediate, without saying why.
- **Reproducible.** `signingTime` defaults to now; fix it and the output is the same bytes every
  time. It is written as UTCTime for 1950–2049 and GeneralizedTime otherwise (RFC 5652 §11.3).
- **Checked before it is returned.** A certificate that is not DER X.509, a certificate whose key
  is not RSA, a key that is not DER PKCS #8 RSA, and a key that is not the certificate's are each
  refused as `UtilsArgumentError` naming the field. Nothing checks a chain or a validity period:
  that is the verifier's decision.
- **Asynchronous** because signing goes through the platform: `node:crypto` on Node, Web Crypto
  in a browser.

Keys and certificates are DER; `X509.create` issues certificates to test with. From PEM, strip the armour and decode the base64 —
`Bytes.fromBase64(pem.replace(/-----[^-]+-----/g, ""))` — for a key in PKCS #8
(`-----BEGIN PRIVATE KEY-----`); convert a PKCS #1 key first with
`openssl pkcs8 -topk8 -nocrypt -in key.pem -out key.pk8.pem`.

## Certificates (`X509`)

`X509.create(options)` issues a DER X.509 v3 certificate signed with RSA (SHA-256): self-signed
without `issuerCertificate`, issued by it with one. It is for test and development material — a
chain to sign with in CI, a local root to trust — not a certificate authority. Keys come from the
platform, which offers them the same way everywhere:

```ts
import { X509 } from "documonster/utils";

const rsa = {
  name: "RSASSA-PKCS1-v1_5",
  modulusLength: 2048,
  publicExponent: new Uint8Array([1, 0, 1]),
  hash: "SHA-256"
};
const exportDer = async (format: "spki" | "pkcs8", key: CryptoKey) =>
  new Uint8Array(await crypto.subtle.exportKey(format, key));

const rootKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
const rootKey = await exportDer("pkcs8", rootKeys.privateKey);
const root = await X509.create({
  subject: { commonName: "Test Root", country: "AU" },
  publicKey: await exportDer("spki", rootKeys.publicKey),
  signingKey: rootKey, // self-signed: the subject's own key
  ca: true
});

const leafKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
const leaf = await X509.create({
  subject: { commonName: "Test Signer", organization: "Example" },
  publicKey: await exportDer("spki", leafKeys.publicKey),
  signingKey: rootKey, // the issuer's key
  issuerCertificate: root
});
```

The certificate carries what RFC 5280 asks of a conforming CA's — critical `basicConstraints`
and `keyUsage` (`keyCertSign`/`cRLSign` for a CA, `digitalSignature` otherwise), and subject and
authority key identifiers — so `openssl verify -x509_strict` accepts the chain. The serial number
defaults to 16 random octets and the validity to a year from now. The signature is verified with
the issuer's key before it is returned, so a signing key that is not the issuer's is refused, and
so is an issuer certificate that cannot issue (a leaf, without `cA` or `keyCertSign`).

## DER (`Der`)

The codec `X509` and `Pkcs7` are written with, for building or reading another structure.
Each encoder returns one complete element, so elements compose by nesting:

```ts
import { Der } from "documonster/utils";

// AlgorithmIdentifier ::= SEQUENCE { algorithm OBJECT IDENTIFIER, parameters NULL }
const sha256WithRsa = Der.sequence([Der.oid("1.2.840.113549.1.1.11"), Der.null()]);

const node = Der.parse(sha256WithRsa); // { tag: 0x30, bytes, children: [...] }
Der.getOid(node.children[0]); // "1.2.840.113549.1.1.11"
```

| Encode                                                        | Writes                                                                |
| ------------------------------------------------------------- | --------------------------------------------------------------------- |
| `Der.sequence(elements)` / `Der.setOf(elements)`              | SEQUENCE in order / SET OF sorted by encoding (X.690 §11.6)           |
| `Der.integer(value)`                                          | INTEGER from a `bigint` or safe integer, in the fewest octets         |
| `Der.oid(text)`                                               | OBJECT IDENTIFIER from dotted text                                    |
| `Der.boolean`, `Der.null`, `Der.octetString`, `Der.bitString` | the primitive, `bitString` with `{ unusedBits }`                      |
| `Der.utf8String`, `Der.printableString`                       | the string types X.509 names use                                      |
| `Der.time(date)`                                              | UTCTime for 1950–2049, GeneralizedTime otherwise (RFC 5280, RFC 5652) |
| `Der.explicit(n, element)` / `Der.implicit(n, element)`       | `[n] EXPLICIT` around / `[n] IMPLICIT` re-tagging                     |
| `Der.encode(tag, content)`                                    | any other element                                                     |

`Der.parse(bytes)` decodes one element into a tree of `{ tag, bytes, children }` over a copy of its
input; bytes after that element are ignored. `Der.getOid`, `Der.getInteger` (a `bigint`) and
`Der.getTime` read a node's value. Bytes whose structure is not DER — truncated, an indefinite or
non-minimal length, a tag number from 31 — and a node of the wrong type or of malformed content
are refused as `UtilsArgumentError`.
