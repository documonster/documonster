/**
 * CSS declaration blocks — the text of a `style` attribute or of a rule's braces. Shared by the `.xls` HTML reader
 * and Word's HTML import.
 */

import { cssBlockEnd, cssTokenEnd, isCssComment } from "./css-tokens";

/** Declarations by property name, lower-cased, with their values as written (trimmed). */
export type CssDeclarations = Map<string, string>;

/**
 * Parse a declaration block (`a: b; c: "d;e"`), dropping `!important`. A declaration ends at a `;` outside every
 * string, `url(…)` and bracketed block, and a comment separates what is either side of it, as white space. A property
 * given twice keeps its last value, and its place among the others is where that last value was written, so iterating
 * applies declarations in the order the cascade does.
 */
export function parseCssDeclarations(text: string): CssDeclarations {
  const declarations: CssDeclarations = new Map();
  const flush = (start: number, end: number): void => {
    const part = withoutComments(text, start, end);
    const colon = part.indexOf(":");
    if (colon > 0) {
      const name = part.slice(0, colon).trim().toLowerCase();
      const value = part
        .slice(colon + 1)
        .replace(/!\s*important\s*$/i, "")
        .trim();
      if (name.length > 0) {
        declarations.delete(name);
        declarations.set(name, value);
      }
    }
  };
  let start = 0;
  let i = 0;
  while (i < text.length) {
    const ch = text[i];
    if (ch === "(" || ch === "[" || ch === "{") {
      i = Math.min(cssBlockEnd(text, i) + 1, text.length);
    } else if (ch === ";") {
      flush(start, i);
      i = start = i + 1;
    } else {
      i = cssTokenEnd(text, i);
    }
  }
  flush(start, text.length);
  return declarations;
}

/** `text` from `start` to `end`, a run of whole tokens, with each comment in it read as a space. */
function withoutComments(text: string, start: number, end: number): string {
  if (!text.includes("/*", start)) {
    return text.slice(start, end);
  }
  let out = "";
  let from = start;
  let i = start;
  while (i < end) {
    const next = cssTokenEnd(text, i);
    if (isCssComment(text, i)) {
      out += `${text.slice(from, i)} `;
      from = next;
    }
    i = next;
  }
  return out + text.slice(from, end);
}
