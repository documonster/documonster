/**
 * The argument checks the namespaces of `documonster/utils` share.
 */

import { DerParseError } from "../errors";
import { s } from "../schema";
import type { SchemaCheckOptions } from "../schema";
import { UtilsArgumentError } from "./errors";

/** Where an argument check of `where` reports, as this entry's argument error. */
export function at(where: string, field: string): SchemaCheckOptions {
  return { where, field, error: (f, message) => new UtilsArgumentError(f, message) };
}

/** Bytes: a `Uint8Array`, from any realm. */
export const bytesSchema = s.custom<Uint8Array>(
  v => ArrayBuffer.isView(v) && Object.prototype.toString.call(v) === "[object Uint8Array]",
  "a Uint8Array"
);

/**
 * A `Date` DER can write: valid, in the years 0000–9999 — GeneralizedTime has a four-digit
 * year.
 */
export const derDateSchema = s.builtin<Date>("Date").refine(d => {
  const year = d.getUTCFullYear();
  return Number.isFinite(d.getTime()) && year >= 0 && year <= 9999;
}, "a valid Date in the years 0000 to 9999");

/** A copy over an `ArrayBuffer` of its own, so a caller's later edit cannot reach the result. */
export function own(bytes: Uint8Array): Uint8Array {
  return new Uint8Array(bytes);
}

/**
 * A refusal of `field` by `where` for what the bytes hold rather than what type they are — a
 * structure read from them, which the schema's `got …` could only describe as "a Uint8Array".
 */
export function refuse(
  where: string,
  field: string,
  message: string,
  cause?: unknown
): UtilsArgumentError {
  return new UtilsArgumentError(
    field,
    `${where}: ${field} ${message}`,
    cause === undefined ? undefined : { cause }
  );
}

/** `err` as a refusal of `field` when it is the decoder's, rethrown as it is otherwise. */
export function refuseDer(where: string, field: string, err: unknown): never {
  if (err instanceof DerParseError) {
    throw refuse(where, field, `is not DER — ${err.message}`, err);
  }
  throw err;
}
