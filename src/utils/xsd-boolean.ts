/**
 * `xsd:boolean`, as every OOXML reader reads it.
 *
 * Its own file at Layer 0 because both document modules read the type: Excel's xforms and Word's DrawingML and
 * DrawingML-chart attributes. Each used to compare against `"1"` alone, which read a `"true"` — what POI, LibreOffice
 * and other writers spell — as false.
 */

/**
 * Parse an OOXML boolean attribute (`xsd:boolean`).
 *
 * Accepts the four canonical forms — `"1"`, `"0"`, `"true"`, `"false"` —
 * per the XSD 1.1 spec. Leading / trailing whitespace is stripped
 * first because XML 1.0 §3.3.3 attribute-value normalisation isn't
 * guaranteed by every parser, and third-party writers legitimately
 * emit `" 1 "` / `"0\n"` / etc. Without the trim, those values would
 * silently downgrade to the schema default (typically `false`),
 * losing state on round-trip.
 *
 * Returns `undefined` for any other value so call sites can
 * distinguish "attribute absent / unrecognised" from "explicit false"
 * and apply the element's schema default via `?? true` / `?? false`.
 */
export function parseXsdBoolean(value: string | undefined): boolean | undefined {
  if (value === undefined) {
    return undefined;
  }
  const trimmed = value.trim();
  if (trimmed === "1" || trimmed === "true") {
    return true;
  }
  if (trimmed === "0" || trimmed === "false") {
    return false;
  }
  return undefined;
}
