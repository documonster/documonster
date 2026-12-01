/**
 * The CSS these files use, and no more: declarations in `style` attributes and in `<style>` elements, with simple
 * selectors.
 *
 * - **Selectors**: a type (`td`), a class (`.xl65`), both (`td.xl65`), an id (`#t1`), the universal selector, and
 *   comma lists of those. A selector with a combinator, attribute or pseudo-class is skipped — Excel's exports do not
 *   use them for cell formatting, and applying one as if it were simpler would format cells it does not match.
 * - **Cascade**: rules are ordered by specificity (id, then class, then type), then by order in the file; an inline
 *   `style` wins over every rule. `!important` is not distinguished.
 * - **At-rules** (`@page`, `@media`, `@font-face`) are skipped with their blocks. Comments and the `<!-- -->` that
 *   old pages wrap their rules in are ignored.
 */

import { parseCssDeclarations } from "@utils/css-declarations";
import type { CssDeclarations } from "@utils/css-declarations";
import { cssBlockEnd, cssTokenEnd, isCssComment, isCssMarker } from "@utils/css-tokens";
import { parseCssColor as parseColor } from "@utils/svg-lex";
import { rgb01ToHex } from "@utils/theme-colors";
import { pixelToPoints } from "@utils/units";

interface CssRule {
  readonly tag: string | undefined;
  readonly classes: readonly string[];
  readonly id: string | undefined;
  readonly specificity: number;
  readonly order: number;
  readonly declarations: CssDeclarations;
}

/** The rules of a page's `<style>` elements, ready to match elements. */
export interface StyleSheet {
  readonly rules: readonly CssRule[];
}

/** Parse the text of `<style>` elements into one sheet. */
export function parseStyleSheet(texts: readonly string[]): StyleSheet {
  const rules: CssRule[] = [];
  for (const text of texts) {
    // The prelude of the rule being read, as its comma-separated selectors.
    let selectors: string[] = [""];
    let i = 0;
    while (i < text.length) {
      const ch = text[i];
      if (ch === "{") {
        const close = cssBlockEnd(text, i);
        const prelude = selectors.map(selector => selector.trim());
        // An at-rule (`@page`, `@media`, `@font-face`) is skipped with its block.
        if (!prelude[0]!.startsWith("@")) {
          const declarations = parseCssDeclarations(text.slice(i + 1, close));
          for (const selector of prelude) {
            const parsed = parseSelector(selector);
            if (parsed) {
              rules.push({ ...parsed, order: rules.length, declarations });
            }
          }
        }
        selectors = [""];
        i = close + 1;
        continue;
      }
      const end = cssTokenEnd(text, i);
      if (ch === ";") {
        // A stray `;` or an at-statement (`@import …;`) before the selector.
        selectors = [""];
      } else if (ch === ",") {
        selectors.push("");
      } else if (!isCssComment(text, i) && !isCssMarker(text, i)) {
        selectors[selectors.length - 1] += text.slice(i, end);
      }
      i = end;
    }
  }
  rules.sort((a, b) => a.specificity - b.specificity || a.order - b.order);
  return { rules };
}

function parseSelector(
  selector: string
): Pick<CssRule, "tag" | "classes" | "id" | "specificity"> | undefined {
  const match = /^(\*|[A-Za-z][\w-]*)?((?:[.#][\w-]+)*)$/.exec(selector);
  if (!match || selector.length === 0) {
    return undefined;
  }
  const tag = match[1] === undefined || match[1] === "*" ? undefined : match[1].toLowerCase();
  const classes: string[] = [];
  let id: string | undefined;
  for (const part of match[2]!.match(/[.#][\w-]+/g) ?? []) {
    if (part.startsWith(".")) {
      classes.push(part.slice(1));
    } else {
      id = part.slice(1);
    }
  }
  return {
    tag,
    classes,
    id,
    specificity: (id === undefined ? 0 : 10000) + classes.length * 100 + (tag === undefined ? 0 : 1)
  };
}

/** The declarations the sheet's rules give an element with this tag, classes and id, in cascade order. */
export function matchRules(
  sheet: StyleSheet,
  tag: string,
  classAttribute: string | undefined,
  id: string | undefined
): CssDeclarations {
  const classes = classAttribute === undefined ? [] : classAttribute.split(/\s+/).filter(Boolean);
  const result: CssDeclarations = new Map();
  for (const rule of sheet.rules) {
    if (rule.tag !== undefined && rule.tag !== tag) {
      continue;
    }
    if (rule.id !== undefined && rule.id !== id) {
      continue;
    }
    if (!rule.classes.every(name => classes.includes(name))) {
      continue;
    }
    for (const [name, value] of rule.declarations) {
      result.set(name, value);
    }
  }
  return result;
}

/**
 * The text of a CSS string or identifier value: quotes removed and escapes resolved — `\0022` is `"`, `\@` is `@`.
 * Excel writes number formats this way (`mso-number-format:"\#\,\#\#0\.00"`).
 */
export function cssUnescape(value: string): string {
  let text = value.trim();
  if (text.length >= 2 && (text[0] === '"' || text[0] === "'") && text.endsWith(text[0])) {
    text = text.slice(1, -1);
  }
  return text.replace(
    /\\(?:([0-9A-Fa-f]{1,6})[ \t\n]?|([^]))/g,
    (_, hex: string | undefined, char: string | undefined) => {
      if (hex !== undefined) {
        const code = Number.parseInt(hex, 16);
        return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff)
          ? String.fromCodePoint(code)
          : "\ufffd";
      }
      return char === "\n" ? "" : (char ?? "");
    }
  );
}

/**
 * A CSS colour as `FFRRGGBB`, or `undefined` for one this reader does not resolve (`transparent`, a fully transparent
 * colour, `inherit`, system colours other than `window`/`windowtext`). Everything CSS Color 4 writes is read through
 * the shared parser — hex, `rgb()`/`rgba()`, `hsl()`/`hsla()`, the 148 named colours — with any alpha dropped, as a
 * cell colour has none. Hex digits without a `#` are read only as six of them (`FF0000`), the form SpreadsheetML and
 * old pages use; a bare `bad` or `ace` is a word, not a colour.
 */
export function parseCssColor(value: string | undefined): string | undefined {
  if (value === undefined) {
    return undefined;
  }
  const text = value.trim().toLowerCase();
  if (text === "windowtext") {
    return "FF000000";
  }
  if (text === "window") {
    return "FFFFFFFF";
  }
  if (/^[0-9a-f]+$/.test(text) && text.length !== 6) {
    return undefined;
  }
  const color = parseColor(text);
  if (color === undefined || color.a === 0) {
    return undefined;
  }
  return `FF${rgb01ToHex(color)}`;
}

/**
 * A CSS length in points: `pt`, `px` (¾ pt), `in`, `cm`, `mm`, `pc`, and a bare number read as pixels (an HTML
 * `width`/`height` attribute). Percentages, `em` and `auto` are `undefined`: they depend on a layout this reader does
 * not do.
 */
export function parseCssLength(value: string | undefined): number | undefined {
  if (value === undefined) {
    return undefined;
  }
  const match = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(pt|px|in|cm|mm|pc)?\s*$/i.exec(value);
  if (!match) {
    return undefined;
  }
  const n = Number.parseFloat(match[1]!);
  switch ((match[2] ?? "px").toLowerCase()) {
    case "pt":
      return n;
    case "px":
      return pixelToPoints(n);
    case "in":
      return n * 72;
    case "cm":
      return (n * 72) / 2.54;
    case "mm":
      return (n * 72) / 25.4;
    case "pc":
      return n * 12;
  }
  return undefined;
}
