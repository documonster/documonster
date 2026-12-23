/**
 * The option types of `documonster/utils`.
 */

/** A base64 alphabet: standard (`+` `/`, RFC 4648 §4) or URL-safe (`-` `_`, §5). */
export type UtilsBase64Alphabet = "base64" | "base64url";

/** Options of `Bytes.fromBase64`, as `Uint8Array.fromBase64` takes them. */
export interface UtilsFromBase64Options {
  /** The alphabet `text` is in. Default `"base64"`; the other alphabet's two characters are refused. */
  readonly alphabet?: UtilsBase64Alphabet;
}

/** Options of `Bytes.toBase64`, as `Uint8Array.prototype.toBase64` takes them. */
export interface UtilsToBase64Options {
  /** The alphabet to write. Default `"base64"`. */
  readonly alphabet?: UtilsBase64Alphabet;
  /** Leave out the `=` padding. Default `false`. */
  readonly omitPadding?: boolean;
}

/** Options of `Pkcs7.signDetached`: who signs, what is embedded beside the signer, and when. */
export interface UtilsPkcs7SignOptions {
  /**
   * The signer's certificate, DER-encoded X.509 (not PEM). Embedded, and named in the SignerInfo
   * by its issuer and serial number. Its public key must be RSA.
   */
  readonly certificate: Uint8Array;
  /** The signer's private key, DER-encoded PKCS #8 `PrivateKeyInfo` (not PEM), RSA. */
  readonly privateKey: Uint8Array;
  /**
   * Further DER X.509 certificates to embed beside the signer's — typically the intermediates
   * between it and a root the verifier trusts, which a verifier may need and not have (Apple
   * Wallet refuses a pass whose signature lacks the WWDR intermediate). In any order: the
   * embedded set is sorted as DER requires, and a certificate given twice is embedded once. The
   * root itself is normally left out, since the verifier must already trust it. Default none.
   */
  readonly additionalCertificates?: readonly Uint8Array[];
  /**
   * The `signingTime` signed attribute, to the second, in UTC: UTCTime for 1950–2049,
   * GeneralizedTime otherwise (RFC 5652 §11.3). Years 0000–9999. Default: now. Fix it to make
   * the output reproducible.
   */
  readonly signingTime?: Date;
}

/** Options of `Bytes.toText`, as `TextDecoder` takes them. */
export interface UtilsToTextOptions {
  /** A `TextDecoder` encoding label. Default `"utf-8"`. */
  readonly encoding?: string;
  /** Refuse bytes that are not valid in the encoding, rather than writing U+FFFD for them. Default `false`. */
  readonly fatal?: boolean;
}

/** One decoded DER element, as `Der.parse` returns it. */
export interface UtilsDerNode {
  /** The identifier octet: class, constructed bit and tag number (`0x30` is a SEQUENCE). */
  readonly tag: number;
  /**
   * The content octets — for a constructed element, the encodings of its {@link children}. A
   * view of the copy `Der.parse` made of its input, which every node of one parse shares.
   */
  readonly bytes: Uint8Array;
  /** The elements a constructed element holds, in order; empty for a primitive one. */
  readonly children: readonly UtilsDerNode[];
}

/** Options of `Der.bitString`. */
export interface UtilsDerBitStringOptions {
  /** How many low-order bits of the last byte are padding, 0–7. Default 0; must be 0 when there are no bytes. */
  readonly unusedBits?: number;
}

/** The subject of a certificate `X509.create` issues: one attribute per RDN. */
export interface UtilsX509Name {
  /** `CN`. */
  readonly commonName: string;
  /** `O`. */
  readonly organization?: string;
  /** `OU`. */
  readonly organizationalUnit?: string;
  /** `C`: an ISO 3166 two-letter code, `"AU"`. */
  readonly country?: string;
}

/** Options of `X509.create`: whose key, in whose name, signed by whom, valid when. */
export interface UtilsX509CreateOptions {
  /** The subject the certificate names. */
  readonly subject: UtilsX509Name;
  /**
   * The subject's public key, DER SubjectPublicKeyInfo — what Web Crypto's
   * `exportKey("spki", …)` and `node:crypto`'s `export({ type: "spki", format: "der" })` give.
   * Any algorithm: only the signing key must be RSA.
   */
  readonly publicKey: Uint8Array;
  /**
   * The key that signs the certificate, DER PKCS #8 RSA: the issuer's, or for a self-signed
   * certificate the subject's own — then it must be the private half of {@link publicKey}.
   */
  readonly signingKey: Uint8Array;
  /**
   * The issuer's certificate, DER X.509 with an RSA key: its subject becomes the issuer name and
   * its key identifier the authority key identifier, and {@link signingKey} must be its key.
   * Omit it for a self-signed certificate (a root).
   */
  readonly issuerCertificate?: Uint8Array;
  /**
   * A positive serial number of at most 20 octets (RFC 5280 §4.1.2.2), unique per issuer.
   * Default: 16 random octets.
   */
  readonly serialNumber?: bigint;
  /** The start of the validity period, to the second. Default: now. */
  readonly notBefore?: Date;
  /** The end of the validity period, to the second, after {@link notBefore}. Default: a year after it. */
  readonly notAfter?: Date;
  /**
   * Whether the subject is a CA that may sign certificates: `basicConstraints cA` and
   * `keyUsage keyCertSign, cRLSign`. Default `false`: an end-entity, `keyUsage digitalSignature`.
   */
  readonly ca?: boolean;
}
