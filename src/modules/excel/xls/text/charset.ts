/**
 * Turning the bytes of a text workbook (HTML or SpreadsheetML saved as `.xls`) into a string.
 *
 * The order is the one a browser uses for HTML, and the one an XML parser uses for XML, reduced to what these files
 * carry in practice:
 *
 * 1. A byte order mark decides, and nothing else is consulted (UTF-8, UTF-16LE, UTF-16BE).
 * 2. UTF-16 without a mark is recognised by its first character being `<` with a zero byte beside it.
 * 3. A declaration in the file's prefix — `<meta charset>`, `<meta http-equiv content="…; charset=…">` or
 *    `<?xml encoding?>`, found by the caller's `declared` — names the encoding, if `TextDecoder` knows the label.
 *    A declared UTF-16 in a file that is not UTF-16 is read as UTF-8, as the HTML standard requires: the declaration
 *    was itself readable as ASCII, so the bytes cannot be UTF-16. A declared UTF-8 whose bytes are not UTF-8 is still
 *    read as UTF-8 — the file said so — with the bad sequences replaced by U+FFFD and reported as `malformed`.
 * 4. Otherwise UTF-8 — and when the bytes are not valid UTF-8, windows-1252, which is what an undeclared legacy file
 *    from a Western Windows machine is, and which decodes every byte.
 */

import { asciiView, byteOrderMark, unmarkedUtf16 } from "@excel/xls/text/prefix";
import { getTextDecoder } from "@utils/binary";

/** How the bytes were read. */
export interface DecodedText {
  readonly text: string;
  /** The WHATWG name of the encoding used (`"utf-8"`, `"windows-1252"`, `"gbk"`, …). */
  readonly encoding: string;
  /** Where the encoding came from. */
  readonly source: "bom" | "declared" | "default" | "fallback";
  /** A declared label `TextDecoder` does not know, which was therefore ignored. */
  readonly unknownLabel?: string;
  /** The file declared UTF-8 but holds byte sequences that are not UTF-8; each was read as U+FFFD. */
  readonly malformed?: true;
}

/**
 * How much of the file a declaration is searched for in. The HTML standard's prescan reads 1024 bytes, which is
 * enough for a page whose `<meta>` comes first; generators also put a long `<style>` or `<script>` ahead of it, so the
 * search goes further, and the HTML caller stops at the end of the head (see `declaredHtmlCharset`).
 */
const DECLARATION_PREFIX_BYTES = 65536;

/** Decode `bytes`, consulting `declared` with an ASCII-compatible view of the prefix when no BOM decides. */
export function decodeTextWorkbook(
  bytes: Uint8Array,
  declared: (prefix: string) => string | undefined
): DecodedText {
  const bom = byteOrderMark(bytes);
  if (bom !== undefined) {
    const body = bytes.subarray(bom.length);
    return bom.encoding === "utf-8"
      ? { ...decodeUtf8(body), encoding: "utf-8", source: "bom" }
      : { text: decodeWith(bom.encoding, body), encoding: bom.encoding, source: "bom" };
  }
  const utf16 = unmarkedUtf16(bytes);
  if (utf16 !== undefined) {
    return { text: decodeWith(utf16, bytes), encoding: utf16, source: "default" };
  }
  const prefix = asciiView(bytes.subarray(0, DECLARATION_PREFIX_BYTES));
  const label = declared(prefix)?.trim();
  let unknownLabel: string | undefined;
  if (label) {
    const decoder = decoderFor(label);
    if (decoder === undefined) {
      unknownLabel = label;
    } else {
      // A declaration readable as ASCII rules UTF-16 out (HTML standard, "prescan a byte stream").
      const encoding = decoder.encoding.startsWith("utf-16") ? "utf-8" : decoder.encoding;
      if (encoding === "utf-8") {
        return { ...decodeUtf8(bytes), encoding, source: "declared" };
      }
      return { text: decodeWith(encoding, bytes), encoding, source: "declared" };
    }
  }
  const extra = unknownLabel === undefined ? {} : { unknownLabel };
  try {
    return {
      text: new TextDecoder("utf-8", { fatal: true }).decode(bytes),
      encoding: "utf-8",
      source: "default",
      ...extra
    };
  } catch {
    return {
      text: decodeWith("windows-1252", bytes),
      encoding: "windows-1252",
      source: "fallback",
      ...extra
    };
  }
}

/** The `encoding` of an `<?xml?>` declaration at the very start of `prefix`. */
export function xmlDeclaredEncoding(prefix: string): string | undefined {
  return /^\s*<\?xml[^>]*\bencoding\s*=\s*["']([^"']+)["']/i.exec(prefix)?.[1];
}

function decoderFor(label: string): TextDecoder | undefined {
  try {
    return getTextDecoder(label);
  } catch {
    return undefined;
  }
}

function decodeUtf8(bytes: Uint8Array): { text: string; malformed?: true } {
  try {
    return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes) };
  } catch {
    return { text: decodeWith("utf-8", bytes), malformed: true };
  }
}

function decodeWith(encoding: string, bytes: Uint8Array): string {
  return getTextDecoder(encoding).decode(bytes);
}
