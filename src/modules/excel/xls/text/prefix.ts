/**
 * The byte-level primitives both recognising a text workbook (`detect.ts`) and decoding one (`charset.ts`) need. Kept
 * apart from the decoder and the MHTML reader because `Workbook.read` imports the sniffer statically: this file must
 * stay small, and must not pull in a parser.
 */

/** The encoding a byte order mark at the start of `bytes` names, and the mark's length; `undefined` without one. */
export function byteOrderMark(
  bytes: Uint8Array
): { readonly encoding: "utf-8" | "utf-16le" | "utf-16be"; readonly length: number } | undefined {
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return { encoding: "utf-8", length: 3 };
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return { encoding: "utf-16le", length: 2 };
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return { encoding: "utf-16be", length: 2 };
  }
  return undefined;
}

/** `"utf-16le"` / `"utf-16be"` for a file starting `<` (after optional whitespace) in UTF-16 with no mark. */
export function unmarkedUtf16(bytes: Uint8Array): "utf-16le" | "utf-16be" | undefined {
  if (bytes.length < 4) {
    return undefined;
  }
  if (bytes[0] !== 0 && bytes[1] === 0 && bytes[2] !== 0 && bytes[3] === 0) {
    return "utf-16le";
  }
  if (bytes[0] === 0 && bytes[1] !== 0 && bytes[2] === 0 && bytes[3] !== 0) {
    return "utf-16be";
  }
  return undefined;
}

/** The bytes with each one as one character (ISO-8859-1), so ASCII markup can be searched whatever the encoding. */
export function asciiView(bytes: Uint8Array): string {
  let text = "";
  for (let at = 0; at < bytes.length; at += 0x8000) {
    text += String.fromCharCode(...bytes.subarray(at, at + 0x8000));
  }
  return text;
}

/** The offset just past a MIME header block — its blank line — or the end of `text` when there is none. */
export function mimeHeaderEnd(text: string): number {
  const match = /\r?\n\r?\n/.exec(text);
  return match === null ? text.length : match.index + match[0].length;
}

/** Whether `prefix` (the start of a file, as text) opens a MIME message of related parts — MHTML ([RFC 2557]). */
export function isMhtml(prefix: string): boolean {
  const headers = prefix.slice(0, mimeHeaderEnd(prefix));
  return /^MIME-Version\s*:/im.test(headers) && /multipart\/related/i.test(headers);
}
