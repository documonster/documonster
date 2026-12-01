/**
 * CSS declaration blocks — the text of a `style` attribute or of a rule's braces. Shared by the `.xls` HTML reader
 * and Word's HTML import.
 */

/** Declarations by property name, lower-cased, with their values as written (trimmed). */
export type CssDeclarations = Map<string, string>;

/**
 * Parse a declaration block (`a: b; c: "d;e"`), honouring quotes and dropping `!important`. A property given twice
 * keeps its last value, and its place among the others is where that last value was written, so iterating applies
 * declarations in the order the cascade does.
 */
export function parseCssDeclarations(text: string): CssDeclarations {
  const declarations: CssDeclarations = new Map();
  let start = 0;
  let quote: string | undefined;
  const flush = (end: number): void => {
    const part = text.slice(start, end);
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
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quote !== undefined) {
      if (ch === "\\") {
        i++;
      } else if (ch === quote) {
        quote = undefined;
      }
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ";") {
      flush(i);
      start = i + 1;
    }
  }
  flush(text.length);
  return declarations;
}
