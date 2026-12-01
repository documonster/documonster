/**
 * Token boundaries of CSS text, as CSS Syntax Level 3 §4 draws them — enough for a reader that does not need the
 * tokens' values to know where a string, a `url(…)`, a comment or a block ends, so a `;`, a brace or a `/*` inside one
 * is never taken for structure. Shared by the declaration parser and the `.xls` HTML reader's style sheets, so the two
 * cannot disagree about where something ends.
 */

/** The index after the token that starts at `i`, which must be a token boundary. */
export function cssTokenEnd(text: string, i: number): number {
  const code = text.charCodeAt(i);
  if (isWhitespace(code)) {
    return whitespaceEnd(text, i + 1);
  }
  if (code === 0x22 /* " */ || code === 0x27 /* ' */) {
    return stringEnd(text, i);
  }
  if (text.startsWith("/*", i)) {
    const close = text.indexOf("*/", i + 2);
    return close < 0 ? text.length : close + 2;
  }
  if (text.startsWith("<!--", i)) {
    return i + 4;
  }
  // CDC is tried before an identifier, whose `--` it would otherwise start (§4.3.1, U+002D).
  if (text.startsWith("-->", i)) {
    return i + 3;
  }
  if (code === 0x23 /* # */) {
    return isNameCodePoint(text.charCodeAt(i + 1)) || isValidEscape(text, i + 1)
      ? nameEnd(text, i + 1)
      : i + 1;
  }
  if (code === 0x40 /* @ */) {
    return startsIdentifier(text, i + 1) ? nameEnd(text, i + 1) : i + 1;
  }
  if (isNameCodePoint(code) || isValidEscape(text, i)) {
    const end = nameEnd(text, i);
    if (text.charCodeAt(end) === 0x28 /* ( */ && isUrlName(text, i, end)) {
      const after = whitespaceEnd(text, end + 1);
      const next = text.charCodeAt(after);
      // `url("…")` is a function whose argument is a string; only an unquoted address is one `url` token.
      if (next !== 0x22 && next !== 0x27) {
        return urlEnd(text, after);
      }
    }
    return end;
  }
  return i + 1;
}

/** Whether the token at `i` is a comment. */
export function isCssComment(text: string, i: number): boolean {
  return text.startsWith("/*", i);
}

/** Whether the token at `i` is `<!--` or `-->`, which a style sheet ignores at its top level. */
export function isCssMarker(text: string, i: number): boolean {
  return text.startsWith("<!--", i) || text.startsWith("-->", i);
}

/**
 * The index of the bracket that closes the block opened at `open` — a `{`, `(` or `[` — or `text.length` when the
 * text ends first. Brackets of other kinds nest inside it, and a closing bracket that matches none is content (§5.4.8).
 */
export function cssBlockEnd(text: string, open: number): number {
  const closers: number[] = [];
  let i = open;
  while (i < text.length) {
    const end = cssTokenEnd(text, i);
    if (end === i + 1) {
      const code = text.charCodeAt(i);
      const closer = closerOf(code);
      if (closer !== undefined) {
        closers.push(closer);
      } else if (code === closers[closers.length - 1]) {
        closers.pop();
        if (closers.length === 0) {
          return i;
        }
      }
    }
    i = end;
  }
  return text.length;
}

function closerOf(code: number): number | undefined {
  return code === 0x7b ? 0x7d : code === 0x28 ? 0x29 : code === 0x5b ? 0x5d : undefined;
}

function isWhitespace(code: number): boolean {
  return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d || code === 0x0c;
}

function isNewline(code: number): boolean {
  return code === 0x0a || code === 0x0d || code === 0x0c;
}

function isHexDigit(code: number): boolean {
  return (
    (code >= 0x30 && code <= 0x39) ||
    (code >= 0x41 && code <= 0x46) ||
    (code >= 0x61 && code <= 0x66)
  );
}

/** The letters, digits, `_`, `-` and non-ASCII characters CSS names are made of. */
function isNameCodePoint(code: number): boolean {
  return (
    (code >= 0x61 && code <= 0x7a) ||
    (code >= 0x41 && code <= 0x5a) ||
    (code >= 0x30 && code <= 0x39) ||
    code === 0x5f ||
    code === 0x2d ||
    code >= 0x80
  );
}

function isNameStartCodePoint(code: number): boolean {
  return (
    (code >= 0x61 && code <= 0x7a) ||
    (code >= 0x41 && code <= 0x5a) ||
    code === 0x5f ||
    code >= 0x80
  );
}

/** A `\` that escapes what follows: anything but a newline or the end of the text (§4.3.8). */
function isValidEscape(text: string, i: number): boolean {
  return text.charCodeAt(i) === 0x5c && i + 1 < text.length && !isNewline(text.charCodeAt(i + 1));
}

/** Whether an identifier starts at `i` (§4.3.9). */
function startsIdentifier(text: string, i: number): boolean {
  const code = text.charCodeAt(i);
  if (code === 0x2d /* - */) {
    const next = text.charCodeAt(i + 1);
    return isNameStartCodePoint(next) || next === 0x2d || isValidEscape(text, i + 1);
  }
  return isNameStartCodePoint(code) || isValidEscape(text, i);
}

function whitespaceEnd(text: string, i: number): number {
  while (i < text.length && isWhitespace(text.charCodeAt(i))) {
    i++;
  }
  return i;
}

/** The index after the escape whose `\` is at `i` (§4.3.7). */
function escapeEnd(text: string, i: number): number {
  let j = i + 1;
  if (isHexDigit(text.charCodeAt(j))) {
    const limit = Math.min(j + 6, text.length);
    while (j < limit && isHexDigit(text.charCodeAt(j))) {
      j++;
    }
    if (text.startsWith("\r\n", j)) {
      return j + 2;
    }
    return isWhitespace(text.charCodeAt(j)) ? j + 1 : j;
  }
  const code = text.codePointAt(j) ?? 0;
  return j + (code > 0xffff ? 2 : 1);
}

/** The index after the name — name code points and escapes — that starts at `i` (§4.3.11). */
function nameEnd(text: string, i: number): number {
  while (i < text.length) {
    if (isNameCodePoint(text.charCodeAt(i))) {
      i++;
    } else if (isValidEscape(text, i)) {
      i = escapeEnd(text, i);
    } else {
      break;
    }
  }
  return i;
}

/** Whether the name between `start` and `end` is `url`, compared case-insensitively after its escapes are resolved. */
function isUrlName(text: string, start: number, end: number): boolean {
  let name = "";
  let i = start;
  while (i < end && name.length <= 3) {
    if (text.charCodeAt(i) === 0x5c) {
      const escapeStop = escapeEnd(text, i);
      const digits = /^[0-9A-Fa-f]{1,6}/.exec(text.slice(i + 1, escapeStop));
      name += digits
        ? String.fromCodePoint(Math.min(Number.parseInt(digits[0], 16), 0x10ffff))
        : text[i + 1];
      i = escapeStop;
    } else {
      name += text[i];
      i++;
    }
  }
  return i === end && name.length === 3 && name.toLowerCase() === "url";
}

/** The index after the string whose opening quote is at `start`: its closing quote, or the newline that ends it. */
function stringEnd(text: string, start: number): number {
  const quote = text.charCodeAt(start);
  let i = start + 1;
  while (i < text.length) {
    const code = text.charCodeAt(i);
    if (code === quote) {
      return i + 1;
    }
    if (isNewline(code)) {
      return i;
    }
    // An escaped newline continues the string; `\r\n` is one newline.
    i += code === 0x5c ? (text.startsWith("\r\n", i + 1) ? 3 : 2) : 1;
  }
  return text.length;
}

/** The index after the unquoted `url(` token whose address starts at `i`, past any leading white space (§4.3.6). */
function urlEnd(text: string, i: number): number {
  while (i < text.length) {
    const code = text.charCodeAt(i);
    if (code === 0x29 /* ) */) {
      return i + 1;
    }
    if (isWhitespace(code)) {
      const after = whitespaceEnd(text, i);
      if (after >= text.length || text.charCodeAt(after) === 0x29) {
        return Math.min(after + 1, text.length);
      }
      return badUrlEnd(text, after);
    }
    if (code === 0x5c) {
      if (!isValidEscape(text, i)) {
        return badUrlEnd(text, i + 1);
      }
      i = escapeEnd(text, i);
    } else if (code === 0x22 || code === 0x27 || code === 0x28 || isNonPrintable(code)) {
      return badUrlEnd(text, i + 1);
    } else {
      i++;
    }
  }
  return text.length;
}

/** The index after what remains of a malformed `url(`: up to its `)`, which an escape does not end (§4.3.14). */
function badUrlEnd(text: string, i: number): number {
  while (i < text.length) {
    if (text.charCodeAt(i) === 0x29) {
      return i + 1;
    }
    i = isValidEscape(text, i) ? escapeEnd(text, i) : i + 1;
  }
  return text.length;
}

function isNonPrintable(code: number): boolean {
  return code <= 0x08 || code === 0x0b || (code >= 0x0e && code <= 0x1f) || code === 0x7f;
}
