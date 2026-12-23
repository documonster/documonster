/**
 * PDF digital signature — verification and creation.
 *
 * Implements:
 * - PKCS#7 / CMS SignedData, through the shared signer and parser (`@utils/cms`)
 * - PDF /ByteRange extraction and hash computation
 * - Signature verification (RSA PKCS#1 v1.5 + SHA-256)
 * - Signature creation (with ByteRange placeholder/backfill)
 *
 * Uses platform-native RSA via `@utils/crypto` (node:crypto on Node,
 * Web Crypto API in browsers).
 *
 * @see RFC 5652 — CMS (Cryptographic Message Syntax)
 * @see ITU-T X.690 — ASN.1 DER encoding rules
 * @see ISO 32000-2:2020 §12.8 — Digital Signatures in PDF
 */

import { rethrowDerError } from "@pdf/core/asn1";
import { PdfSignaturePlaceholderMissingError } from "@pdf/errors";
import { uint8ArrayEquals } from "@utils/binary";
import { buildDetachedSignedData, parseCmsSignedData } from "@utils/cms";
import { sha256, md5, hash, rsaVerify } from "@utils/crypto";
import { encodeHex } from "@utils/hex";
import { certificateSpki } from "@utils/x509";

export { asn1Parse } from "@pdf/core/asn1";
export type { Asn1Node } from "@pdf/core/asn1";
export { parseCmsSignedData } from "@utils/cms";
export type { CmsSignedData } from "@utils/cms";
export { certificateCommonName, certificateValidity } from "@utils/x509";

const OID_SHA256 = "2.16.840.1.101.3.4.2.1";

// =============================================================================
// PKCS#7 / CMS SignedData — Build
// =============================================================================

/** Options for building a CMS SignedData for PDF signing. */
export interface SignOptions {
  /** DER-encoded X.509 certificate. */
  certificate: Uint8Array;
  /** DER-encoded PKCS#8 private key. */
  privateKey: Uint8Array;
  /** The data to sign (the PDF byte ranges). */
  data: Uint8Array;
}

/**
 * The CMS SignedData of a PDF signature (`/SubFilter /adbe.pkcs7.detached`): the shared
 * detached signer behind `Pkcs7.signDetached` (`@utils/cms`), with the signer's certificate
 * alone embedded and the signing time now. The material is checked where it is given
 * (`checkSigningMaterial`), not here.
 */
export async function buildCmsSignedData(options: SignOptions): Promise<Uint8Array> {
  const { certificate, privateKey, data } = options;
  // The deprecated `Pdf.sign` reaches this unchecked, and has always reported a certificate that
  // is not DER as `PdfStructureError`.
  return buildDetachedSignedData(data, { certificate, privateKey, signingTime: new Date() }).catch(
    rethrowDerError
  );
}

// =============================================================================
// PDF Signature Verification
// =============================================================================

/** Result of verifying a PDF signature. */
/**
 * What `Pdf.Signature.verify` reports for one signature — the same field names as
 * `PdfSignatureReport`.
 */
export interface PdfSignatureCheck {
  /** Whether the signature is cryptographically intact over the given byte ranges. */
  intact: boolean;
  /** Whether the signed byte ranges cover the entire file (no unsigned gaps). */
  coversWholeFile: boolean;
  /** Digest algorithm OID the signature uses; empty when it could not be read. */
  digestAlgorithm: string;
  /** Why the signature is not {@link intact}, when it is not. */
  failure?: string;
}

/** What the deprecated `Pdf.verifySignature` returns; see {@link PdfSignatureCheck}. */
export interface SignatureVerificationResult {
  /** Whether the signature is cryptographically valid. */
  valid: boolean;
  /** Whether the signed byte ranges cover the entire file (no unsigned gaps). */
  coversWholeFile: boolean;
  /** Digest algorithm used. */
  digestAlgorithm: string;
  /** Reason for failure, if any. */
  reason?: string;
}

/**
 * Verify a digital signature in a PDF document.
 *
 * @param pdfData - The complete PDF file bytes
 * @param signatureHex - The hex-encoded PKCS#7 signature from the /Contents field
 * @param byteRange - The /ByteRange array [offset1, length1, offset2, length2]
 */
export async function verifyPdfSignature(
  pdfData: Uint8Array,
  signatureHex: string,
  byteRange: [number, number, number, number]
): Promise<SignatureVerificationResult> {
  let sigBytes: Uint8Array;
  try {
    sigBytes = hexToBytes(signatureHex);
  } catch (err) {
    return {
      valid: false,
      coversWholeFile: false,
      digestAlgorithm: "",
      reason: `Signature verification error: ${err instanceof Error ? err.message : String(err)}`
    };
  }
  return verifyPdfSignatureBytes(pdfData, sigBytes, byteRange);
}

/** {@link verifyPdfSignature} for a signature already decoded from hex. */
export async function verifyPdfSignatureBytes(
  pdfData: Uint8Array,
  sigBytes: Uint8Array,
  byteRange: [number, number, number, number]
): Promise<SignatureVerificationResult> {
  try {
    const cms = parseCmsSignedData(sigBytes);

    // Extract the signed byte ranges from the PDF
    const [off1, len1, off2, len2] = byteRange;
    const range1 = pdfData.subarray(off1, off1 + len1);
    const range2 = pdfData.subarray(off2, off2 + len2);
    const signedData = new Uint8Array(len1 + len2);
    signedData.set(range1);
    signedData.set(range2, len1);

    // Verify message digest using the algorithm from the signature
    const computedDigest = hashByOid(cms.digestAlgorithmOid, signedData);
    if (!uint8ArrayEquals(computedDigest, cms.messageDigest)) {
      return {
        valid: false,
        coversWholeFile: checkCoversWholeFile(byteRange, pdfData.length),
        digestAlgorithm: cms.digestAlgorithmOid,
        reason: "Message digest mismatch — PDF content was modified after signing"
      };
    }

    // Verify RSA signature over signed attributes
    const spki = certificateSpki(cms.certificate);
    const valid = await rsaVerify(spki, cms.signature, cms.signedAttrsRaw);

    return {
      valid,
      coversWholeFile: checkCoversWholeFile(byteRange, pdfData.length),
      digestAlgorithm: cms.digestAlgorithmOid,
      reason: valid ? undefined : "RSA signature verification failed"
    };
  } catch (err) {
    return {
      valid: false,
      coversWholeFile: false,
      digestAlgorithm: "",
      reason: `Signature verification error: ${err instanceof Error ? err.message : String(err)}`
    };
  }
}

// =============================================================================
// PDF Signature Creation — ByteRange Placeholder
// =============================================================================

/**
 * Estimated maximum size (in bytes) for the PKCS#7 signature hex string.
 * A 2048-bit RSA signature with certificate is typically ~3000 bytes DER,
 * which is ~6000 hex chars. We use 8192 to be safe.
 */
const SIGNATURE_PLACEHOLDER_SIZE = 8192;

/**
 * Create a PDF signature dictionary string with a placeholder /Contents.
 * Returns the dict string and the placeholder that will be replaced.
 *
 * @param signerName - Optional signer name for /Name field
 * @param reason - Optional reason for /Reason field
 */
export function buildSignatureDictPlaceholder(options?: {
  name?: string;
  reason?: string;
  location?: string;
  contactInfo?: string;
}): { dictString: string; placeholder: string } {
  const placeholder = "0".repeat(SIGNATURE_PLACEHOLDER_SIZE * 2); // hex chars

  let dict = "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached";
  dict += ` /Contents <${placeholder}>`;
  dict += " /ByteRange [0 0000000000 0000000000 0000000000]"; // placeholder, will be patched

  if (options?.name) {
    dict += ` /Name (${escPdfString(options.name)})`;
  }
  if (options?.reason) {
    dict += ` /Reason (${escPdfString(options.reason)})`;
  }
  if (options?.location) {
    dict += ` /Location (${escPdfString(options.location)})`;
  }
  if (options?.contactInfo) {
    dict += ` /ContactInfo (${escPdfString(options.contactInfo)})`;
  }

  // Add /M (signing time)
  const now = new Date();
  const m = formatPdfDate(now);
  dict += ` /M (${m})`;
  dict += " >>";

  return { dictString: dict, placeholder };
}

/** Signing material for `Pdf.Signature.fillPlaceholder`. */
export interface SignPdfOptions {
  /** DER-encoded X.509 certificate. */
  certificate: Uint8Array;
  /** DER-encoded PKCS#8 private key. */
  privateKey: Uint8Array;
}

/**
 * Patch a PDF with a real signature after the /ByteRange placeholder has been written.
 *
 * @param pdfBytes - The PDF bytes with placeholder /Contents and /ByteRange
 * @param certificate - DER-encoded X.509 certificate
 * @param privateKey - DER-encoded PKCS#8 private key
 * @returns The signed PDF bytes
 */
export async function signPdf(
  pdfBytes: Uint8Array,
  certificate: Uint8Array,
  privateKey: Uint8Array
): Promise<Uint8Array> {
  const result = new Uint8Array(pdfBytes);

  // Find /ByteRange first — this uniquely identifies the signature dictionary
  const byteRangePattern = findPattern(result, "/ByteRange [");
  if (byteRangePattern === -1) {
    throw new PdfSignaturePlaceholderMissingError(
      "The PDF has no signature placeholder: no /ByteRange [...] was found."
    );
  }

  // Search for /Contents <hex> near /ByteRange (within the same object, search backwards)
  // The signature dict typically has /Contents before /ByteRange, but search both directions
  const searchStart = Math.max(0, byteRangePattern - 20000); // signature hex can be ~16K
  const searchEnd = Math.min(result.length, byteRangePattern + 200);
  let contentsPattern = -1;
  const contentsBytes = new TextEncoder().encode("/Contents <");
  for (let i = searchStart; i < searchEnd; i++) {
    let matched = true;
    for (let j = 0; j < contentsBytes.length; j++) {
      if (result[i + j] !== contentsBytes[j]) {
        matched = false;
        break;
      }
    }
    if (matched) {
      contentsPattern = i;
      break;
    }
  }
  if (contentsPattern === -1) {
    throw new PdfSignaturePlaceholderMissingError(
      "The PDF has no signature placeholder: no /Contents <...> was found near its /ByteRange."
    );
  }

  const hexStart = contentsPattern + "/Contents <".length;
  // Find the closing >
  let hexEnd = hexStart;
  while (hexEnd < result.length && result[hexEnd] !== 0x3e /* > */) {
    hexEnd++;
  }

  const brStart = byteRangePattern + "/ByteRange [".length;
  let brEnd = brStart;
  while (brEnd < result.length && result[brEnd] !== 0x5d /* ] */) {
    brEnd++;
  }

  // Compute actual byte range: before <hex> and after <hex>
  const sigDictContentsStart = hexStart - 1; // position of <
  const sigDictContentsEnd = hexEnd + 1; // position after >

  const byteRange: [number, number, number, number] = [
    0,
    sigDictContentsStart,
    sigDictContentsEnd,
    result.length - sigDictContentsEnd
  ];

  // Patch the ByteRange value
  const brValue = `${byteRange[0]} ${byteRange[1]} ${byteRange[2]} ${byteRange[3]}`;
  const brPadded = brValue.padEnd(brEnd - brStart, " ");
  for (let i = 0; i < brPadded.length; i++) {
    result[brStart + i] = brPadded.charCodeAt(i);
  }

  // Compute the signed data from byte ranges
  const range1 = result.subarray(byteRange[0], byteRange[0] + byteRange[1]);
  const range2 = result.subarray(byteRange[2], byteRange[2] + byteRange[3]);
  const signedData = new Uint8Array(byteRange[1] + byteRange[3]);
  signedData.set(range1);
  signedData.set(range2, byteRange[1]);

  // Build CMS SignedData
  const cms = await buildCmsSignedData({ certificate, privateKey, data: signedData });

  // Hex-encode the signature
  const hexSig = encodeHex(cms).padEnd(hexEnd - hexStart, "0");
  for (let i = 0; i < hexSig.length && i < hexEnd - hexStart; i++) {
    result[hexStart + i] = hexSig.charCodeAt(i);
  }

  return result;
}

// =============================================================================
// Helpers
// =============================================================================

function hexToBytes(hex: string): Uint8Array {
  const clean = hex.replace(/\s/g, "");
  const bytes = new Uint8Array(clean.length / 2);
  for (let i = 0; i < bytes.length; i++) {
    bytes[i] = parseInt(clean.substring(i * 2, i * 2 + 2), 16);
  }
  return bytes;
}

function checkCoversWholeFile(
  byteRange: [number, number, number, number],
  fileSize: number
): boolean {
  // The two ranges should cover everything except the /Contents hex value
  return byteRange[0] === 0 && byteRange[2] + byteRange[3] === fileSize;
}

/** Map digest algorithm OID to a hash function. Falls back to sha256 for unknown OIDs. */
function hashByOid(oid: string, data: Uint8Array): Uint8Array {
  switch (oid) {
    case "1.3.14.3.2.26": // SHA-1
      return hash("SHA-1", data);
    case OID_SHA256: // SHA-256
      return sha256(data);
    case "2.16.840.1.101.3.4.2.2": // SHA-384
      return hash("SHA-384", data);
    case "2.16.840.1.101.3.4.2.3": // SHA-512
      return hash("SHA-512", data);
    case "1.2.840.113549.2.5": // MD5
      return md5(data);
    default:
      // Fallback to SHA-256 for unrecognized OIDs
      return sha256(data);
  }
}

function findPattern(data: Uint8Array, pattern: string): number {
  const patBytes = new TextEncoder().encode(pattern);
  for (let i = 0; i <= data.length - patBytes.length; i++) {
    let matched = true;
    for (let j = 0; j < patBytes.length; j++) {
      if (data[i + j] !== patBytes[j]) {
        matched = false;
        break;
      }
    }
    if (matched) {
      return i;
    }
  }
  return -1;
}

function escPdfString(s: string): string {
  return s.replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");
}

function formatPdfDate(d: Date): string {
  const pad = (n: number) => String(n).padStart(2, "0");
  return `D:${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`;
}
