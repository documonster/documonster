/**
 * A lenient HTML tokenizer, reduced to what reading a table needs.
 *
 * It follows the HTML standard's tokenizer where that changes what a table reads as, and simplifies where it does
 * not:
 *
 * - Tag and attribute names are lower-cased; prefixes are kept (`x:num`, `x:str`). Attribute values may be
 *   double-quoted, single-quoted or unquoted; a repeated attribute keeps its first value, as browsers do.
 * - Character references are decoded in text and attribute values: decimal and hexadecimal (with the standard's
 *   windows-1252 remapping of 0x80–0x9F and U+FFFD for zero, surrogates and out-of-range values) and the HTML 4
 *   named references — see `@utils/html-entities`.
 * - `<script>`, `<style>`, `<xmp>`, `<iframe>`, `<noembed>`, `<noframes>` are raw text, and `<title>` and
 *   `<textarea>` escapable raw text: their content is one text token, ended only by the matching end tag.
 * - Comments, including Office's downlevel-hidden conditional comments (`<!--[if gte mso 9]>…<![endif]-->`), are one
 *   token. The downlevel-revealed form (`<![if !supportLists]>…<![endif]>`) is markup around ordinary content, so its
 *   two markers are dropped and what lies between them is read. Doctypes, CDATA outside foreign content and
 *   processing instructions (`<?xml …?>`) are skipped.
 * - Input ending inside a tag drops that tag; input ending inside a comment or raw text ends it there.
 */

import { decodeCharacterReferences, isHtmlSpace } from "@utils/html-entities";

/** One token of the input. */
export type HtmlToken =
  | {
      readonly type: "start";
      readonly name: string;
      readonly attributes: ReadonlyMap<string, string>;
      readonly selfClosing: boolean;
    }
  | { readonly type: "end"; readonly name: string }
  | { readonly type: "text"; readonly text: string }
  | { readonly type: "comment"; readonly text: string };

const RAW_TEXT = new Set(["script", "style", "xmp", "iframe", "noembed", "noframes", "plaintext"]);
const ESCAPABLE_RAW_TEXT = new Set(["title", "textarea"]);

/** Tokenize `html`, calling `emit` for each token in order. */
export function tokenizeHtml(html: string, emit: (token: HtmlToken) => void): void {
  const length = html.length;
  let i = 0;
  let textStart = 0;
  const flushText = (end: number): void => {
    if (end > textStart) {
      emit({ type: "text", text: decodeCharacterReferences(html.slice(textStart, end), false) });
    }
  };
  while (i < length) {
    const lt = html.indexOf("<", i);
    if (lt < 0) {
      break;
    }
    const next = html.charCodeAt(lt + 1);
    if (html.startsWith("<!--", lt)) {
      flushText(lt);
      const end = html.indexOf("-->", lt + 4);
      emit({ type: "comment", text: html.slice(lt + 4, end < 0 ? length : end) });
      i = textStart = end < 0 ? length : end + 3;
      continue;
    }
    if (next === 0x21 /* ! */ || next === 0x3f /* ? */) {
      // A doctype, a downlevel-revealed conditional marker, a CDATA section or a processing instruction.
      flushText(lt);
      if (html.startsWith("<![CDATA[", lt)) {
        const end = html.indexOf("]]>", lt + 9);
        emit({ type: "text", text: html.slice(lt + 9, end < 0 ? length : end) });
        i = textStart = end < 0 ? length : end + 3;
        continue;
      }
      const end = html.indexOf(">", lt + 2);
      i = textStart = end < 0 ? length : end + 1;
      continue;
    }
    if (next === 0x2f /* / */) {
      const name = /^<\/([A-Za-z][^\s/>]*)/.exec(html.slice(lt, lt + 256));
      const end = html.indexOf(">", lt + 2);
      if (end < 0) {
        flushText(lt);
        i = textStart = length;
        break;
      }
      flushText(lt);
      if (name) {
        emit({ type: "end", name: name[1]!.toLowerCase() });
      }
      // `</>` and `</ …>` are dropped, or read as a bogus comment, as the standard has it — either way, nothing.
      i = textStart = end + 1;
      continue;
    }
    if (!isAsciiAlpha(next)) {
      // `<` that does not start a tag is text.
      i = lt + 1;
      continue;
    }
    flushText(lt);
    const tag = readStartTag(html, lt);
    if (tag === undefined) {
      i = textStart = length;
      break;
    }
    emit({
      type: "start",
      name: tag.name,
      attributes: tag.attributes,
      selfClosing: tag.selfClosing
    });
    i = textStart = tag.end;
    if (RAW_TEXT.has(tag.name) || ESCAPABLE_RAW_TEXT.has(tag.name)) {
      const close = findClosingTag(html, i, tag.name);
      const raw = html.slice(i, close);
      if (raw.length > 0) {
        emit({
          type: "text",
          text: ESCAPABLE_RAW_TEXT.has(tag.name) ? decodeCharacterReferences(raw, false) : raw
        });
      }
      if (close < length) {
        emit({ type: "end", name: tag.name });
        const gt = html.indexOf(">", close);
        i = textStart = gt < 0 ? length : gt + 1;
      } else {
        i = textStart = length;
      }
    }
  }
  flushText(length);
}

function findClosingTag(html: string, from: number, name: string): number {
  const lower = `</${name}`;
  let at = from;
  for (;;) {
    const found = html.indexOf("</", at);
    if (found < 0) {
      return html.length;
    }
    if (html.slice(found, found + lower.length).toLowerCase() === lower) {
      const after = html.charCodeAt(found + lower.length);
      if (Number.isNaN(after) || isHtmlSpace(after) || after === 0x2f || after === 0x3e) {
        return found;
      }
    }
    at = found + 2;
  }
}

interface StartTag {
  readonly name: string;
  readonly attributes: Map<string, string>;
  readonly selfClosing: boolean;
  /** The index after the tag's `>`. */
  readonly end: number;
}

function readStartTag(html: string, lt: number): StartTag | undefined {
  const length = html.length;
  let i = lt + 1;
  const nameStart = i;
  while (i < length && !isHtmlSpace(html.charCodeAt(i)) && html[i] !== "/" && html[i] !== ">") {
    i++;
  }
  const name = html.slice(nameStart, i).toLowerCase();
  const attributes = new Map<string, string>();
  let selfClosing = false;
  for (;;) {
    while (i < length && (isHtmlSpace(html.charCodeAt(i)) || html[i] === "/")) {
      selfClosing = html[i] === "/";
      i++;
    }
    if (i >= length) {
      return undefined;
    }
    if (html[i] === ">") {
      return { name, attributes, selfClosing, end: i + 1 };
    }
    selfClosing = false;
    const attrStart = i;
    // The first character of a name may be `=`, which the standard then takes as part of it.
    i++;
    while (
      i < length &&
      !isHtmlSpace(html.charCodeAt(i)) &&
      html[i] !== "/" &&
      html[i] !== ">" &&
      html[i] !== "="
    ) {
      i++;
    }
    const attrName = html.slice(attrStart, i).toLowerCase();
    while (i < length && isHtmlSpace(html.charCodeAt(i))) {
      i++;
    }
    let value = "";
    if (html[i] === "=") {
      i++;
      while (i < length && isHtmlSpace(html.charCodeAt(i))) {
        i++;
      }
      const quote = html[i];
      if (quote === '"' || quote === "'") {
        const close = html.indexOf(quote, i + 1);
        if (close < 0) {
          return undefined;
        }
        value = html.slice(i + 1, close);
        i = close + 1;
      } else {
        const valueStart = i;
        while (i < length && !isHtmlSpace(html.charCodeAt(i)) && html[i] !== ">") {
          i++;
        }
        value = html.slice(valueStart, i);
      }
      value = decodeCharacterReferences(value, true);
    }
    if (!attributes.has(attrName)) {
      attributes.set(attrName, value);
    }
  }
}

function isAsciiAlpha(code: number): boolean {
  return (code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a);
}
