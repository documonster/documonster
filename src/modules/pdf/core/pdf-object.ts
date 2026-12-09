/**
 * Low-level PDF object primitives.
 *
 * PDF is built from a small set of object types: booleans, numbers, strings,
 * names, arrays, dictionaries, streams, and indirect object references.
 * This module provides serialization for all of them.
 *
 * @see PDF Reference 1.7, Chapter 3 - Objects
 */

import { textEncoder } from "@utils/binary";
import { encodeHex } from "@utils/hex";

// =============================================================================
// PDF Object Serialization
// =============================================================================

/**
 * Escape a string for PDF string literal (parentheses-delimited).
 * Escapes backslash, parentheses, and non-printable characters.
 */
export function pdfString(value: string): string {
  if (!isAsciiPdfString(value)) {
    return pdfHexString(encodePdfUtf16String(value));
  }
  const escaped = value
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)")
    .replace(/\r\n/g, "\\n")
    .replace(/\r/g, "\\n")
    .replace(/\n/g, "\\n");
  return `(${escaped})`;
}

/**
 * Format a PDF hex string from raw bytes.
 */
export function pdfHexString(bytes: Uint8Array): string {
  return `<${encodeHex(bytes)}>`;
}

/** Whether a byte has to be written as `#xx` in a name (ISO 32000-1 §7.3.5). */
function isNameEscapedByte(code: number): boolean {
  return (
    code < 0x21 ||
    code > 0x7e ||
    code === 0x23 || // #
    code === 0x25 || // %
    code === 0x28 || // (
    code === 0x29 || // )
    code === 0x2f || // /
    code === 0x3c || // <
    code === 0x3e || // >
    code === 0x5b || // [
    code === 0x5d || // ]
    code === 0x7b || // {
    code === 0x7d //    }
  );
}

function nameFromByteCodes(codeAt: (i: number) => number, length: number): string {
  let result = "/";
  for (let i = 0; i < length; i++) {
    const code = codeAt(i);
    result += isNameEscapedByte(code)
      ? "#" + code.toString(16).padStart(2, "0")
      : String.fromCharCode(code);
  }
  return result;
}

/**
 * Format a PDF name object from text. A name is a sequence of bytes, and text is written as
 * its UTF-8 bytes (ISO 32000-1 §7.3.5); every byte outside `!`–`~`, `#` and the delimiters
 * are escaped as `#xx`.
 *
 * For a name read from a file — which the reader decodes to one character per byte — use
 * {@link pdfNameBytes}, or every byte from 0x80 up would be encoded twice.
 */
export function pdfName(name: string): string {
  // Dictionary keys are written constantly and are almost always ASCII, whose UTF-8 bytes
  // are its char codes: skip the encoder for them.
  // oxlint-disable-next-line no-control-regex
  if (/^[\x00-\x7f]*$/.test(name)) {
    return pdfNameBytes(name);
  }
  const bytes = textEncoder.encode(name);
  return nameFromByteCodes(i => bytes[i]!, bytes.length);
}

/**
 * Format a PDF name whose characters are bytes (char codes 0–255), as `PdfTokenizer`
 * returns a name it read: the same bytes are written back.
 */
export function pdfNameBytes(name: string): string {
  return nameFromByteCodes(i => name.charCodeAt(i) & 0xff, name.length);
}

/**
 * Format a PDF number. Integers are output without decimal point.
 * Floats are rounded to 4 decimal places to avoid floating-point noise.
 */
export function pdfNumber(value: number): string {
  if (!Number.isFinite(value)) {
    return "0";
  }
  if (Number.isInteger(value)) {
    // From 1e21 a number prints in exponent form, which PDF has no syntax for.
    return Math.abs(value) < 1e21 ? value.toString() : BigInt(value).toString();
  }
  // Round to 4 decimal places to avoid floating point artifacts
  const rounded = Math.round(value * 10000) / 10000;
  return rounded.toString();
}

/**
 * Format a PDF boolean.
 */
export function pdfBoolean(value: boolean): string {
  return value ? "true" : "false";
}

/**
 * Format a PDF array from pre-serialized elements.
 */
export function pdfArray(elements: string[]): string {
  return "[" + elements.join(" ") + "]";
}

/**
 * Format a PDF indirect object reference.
 */
export function pdfRef(objectNumber: number, generation = 0): string {
  return `${objectNumber} ${generation} R`;
}

/**
 * Format a PDF date string conforming to the PDF date format.
 * Format: D:YYYYMMDDHHmmSSOHH'mm
 */
export function pdfDate(date: Date): string {
  const year = date.getUTCFullYear().toString().padStart(4, "0");
  const month = (date.getUTCMonth() + 1).toString().padStart(2, "0");
  const day = date.getUTCDate().toString().padStart(2, "0");
  const hours = date.getUTCHours().toString().padStart(2, "0");
  const minutes = date.getUTCMinutes().toString().padStart(2, "0");
  const seconds = date.getUTCSeconds().toString().padStart(2, "0");
  return `(D:${year}${month}${day}${hours}${minutes}${seconds}Z)`;
}

function isAsciiPdfString(value: string): boolean {
  for (let i = 0; i < value.length; i++) {
    const code = value.charCodeAt(i);
    if (code > 0x7f) {
      return false;
    }
  }
  return true;
}

function encodePdfUtf16String(value: string): Uint8Array {
  const bytes = new Uint8Array(2 + value.length * 2);
  bytes[0] = 0xfe;
  bytes[1] = 0xff;
  for (let i = 0; i < value.length; i++) {
    const code = value.charCodeAt(i);
    bytes[2 + i * 2] = (code >> 8) & 0xff;
    bytes[3 + i * 2] = code & 0xff;
  }
  return bytes;
}

// =============================================================================
// PDF Dictionary Builder
// =============================================================================

/**
 * Builds a PDF dictionary object from key-value pairs.
 * Values are already-serialized PDF strings.
 */
export class PdfDict {
  private entries: Array<[string, string]> = [];
  /** When set, toString() returns this raw string. set() appends/replaces entries within it. */
  private _raw: string | null = null;

  /**
   * Create a PdfDict that wraps a pre-serialized dictionary string.
   * toString() returns the raw string (with any set() overrides applied).
   */
  static fromRawString(raw: string): PdfDict {
    const d = new PdfDict();
    d._raw = raw;
    return d;
  }

  /**
   * Set a dictionary entry. The key should NOT include the leading /.
   * The value should be a pre-serialized PDF value string.
   */
  set(key: string, value: string): this {
    if (this._raw !== null) {
      // Update or append the entry in the raw string.
      // Use a regex that matches /Key followed by a simple token value (number, name, ref).
      // This is safe for keys like /Length, /Filter which have simple values.
      const keyPattern = new RegExp(`(/${key})\\s+\\S+(?:\\s+\\d+\\s+R)?`);
      if (keyPattern.test(this._raw)) {
        this._raw = this._raw.replace(keyPattern, `/${key} ${value}`);
      } else {
        // Append before the closing >>
        this._raw = this._raw.replace(/>>$/, `\n${pdfName(key)} ${value}\n>>`);
      }
      return this;
    }
    const idx = this.entries.findIndex(([k]) => k === key);
    if (idx >= 0) {
      this.entries[idx] = [key, value];
    } else {
      this.entries.push([key, value]);
    }
    return this;
  }

  /**
   * Conditionally set a dictionary entry.
   */
  setIf(condition: boolean, key: string, value: string): this {
    if (condition) {
      this.set(key, value);
    }
    return this;
  }

  /**
   * Remove a dictionary entry by key.
   */
  delete(key: string): this {
    const idx = this.entries.findIndex(([k]) => k === key);
    if (idx >= 0) {
      this.entries.splice(idx, 1);
    }
    return this;
  }

  /**
   * Serialize to a PDF dictionary string.
   */
  toString(): string {
    if (this._raw !== null) {
      return this._raw;
    }
    const parts = ["<<"];
    for (const [key, value] of this.entries) {
      parts.push(`${pdfName(key)} ${value}`);
    }
    parts.push(">>");
    return parts.join("\n");
  }
}
