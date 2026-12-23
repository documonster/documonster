/**
 * PDF's boundary to the shared DER codec and signing-material checks (`@utils/der`,
 * `@utils/x509`): the same code, reported as this module's errors.
 *
 * Its own module so the builder can check a certificate and key when `sign()` is called
 * without statically pulling the CMS and RSA code of `digital-signature.ts`, which it loads
 * only when a document is actually signed.
 *
 * @see ITU-T X.690 — ASN.1 DER encoding rules
 */

import { PdfArgumentError, PdfStructureError } from "@pdf/errors";
import { asn1Parse as derParse } from "@utils/der";
import type { Asn1Node } from "@utils/der";
import { DerParseError } from "@utils/errors";
import { certificateProblem, rsaPrivateKeyProblem } from "@utils/x509";

export type { Asn1Node } from "@utils/der";

/**
 * Decode the DER element at the start of `data`.
 *
 * @throws {PdfStructureError} The bytes are not DER — what `Pdf.Signature.parseAsn1` has
 *   always documented, whichever layer the decoder lives in.
 */
export function asn1Parse(data: Uint8Array): Asn1Node {
  try {
    return derParse(data);
  } catch (err) {
    return rethrowDerError(err);
  }
}

/** Rethrow `err` — the shared decoder's {@link DerParseError} as this module's `PdfStructureError`. */
export function rethrowDerError(err: unknown): never {
  if (err instanceof DerParseError) {
    throw new PdfStructureError(err.message, { cause: err });
  }
  throw err;
}

/**
 * Throw {@link PdfArgumentError} unless `certificate` is a DER X.509 certificate and
 * `privateKey` a DER PKCS#8 RSA private key — what signing (RSA PKCS#1 v1.5 + SHA-256) needs.
 *
 * Checked when the material is given: other bytes used to pass `sign()` and fail inside
 * `toBuffer()` with a `TypeError` from the certificate walk, or a raw `node:crypto` error from
 * the key import. Only the structure is read; whether the key matches the certificate is
 * what signing itself finds out.
 */
export function checkSigningMaterial(
  where: string,
  certificate: Uint8Array,
  privateKey: Uint8Array
): void {
  const certificateError = certificateProblem(certificate);
  if (certificateError !== undefined) {
    throw new PdfArgumentError(
      "options.certificate",
      `${where}: options.certificate is not a DER X.509 certificate — ${certificateError}`
    );
  }
  const keyError = rsaPrivateKeyProblem(privateKey);
  if (keyError !== undefined) {
    throw new PdfArgumentError(
      "options.privateKey",
      `${where}: options.privateKey is not a DER PKCS#8 RSA private key — ${keyError}`
    );
  }
}
