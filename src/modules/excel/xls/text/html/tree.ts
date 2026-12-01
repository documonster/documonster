/**
 * Building a tree from {@link tokenizeHtml}'s tokens, with the parts of the HTML standard's tree construction that
 * decide which cell a piece of text belongs to:
 *
 * - **Void elements** (`br`, `col`, `img`, `meta`, …) never have content.
 * - **Implied end tags.** A `<tr>` closes an open cell and row; a `<td>`/`<th>` closes an open cell; a table section
 *   (`thead`, `tbody`, `tfoot`), `caption` or `colgroup` closes what is open inside the table; `<li>`, `<dt>`/`<dd>`,
 *   `<option>` close their open sibling; a block element closes an open `<p>`. Nothing closes past an open `table`,
 *   so a nested table's rows cannot end the outer table's cell.
 * - **Implied start tags.** Table parts that arrive with no table open — a fragment that starts at `<thead>` or `<tr>`
 *   — get an implied `table`; a cell with no row open gets an implied `tr`. That one rule is what lets a bare
 *   fragment read exactly as the same rows inside `<table>` would.
 * - **End tags** close the nearest open element of their name within the current table scope, and are ignored
 *   otherwise (a stray `</td>` cannot close a table).
 * - **Foster parenting.** Non-whitespace text directly inside a table, outside every cell, is moved before the table,
 *   which is where a browser shows it; whitespace there is dropped.
 * - At the end of input every open element is closed.
 */

import { ExcelLimitExceededError } from "@excel/errors";
import type { HtmlToken } from "@excel/xls/text/html/tokenizer";
import { tokenizeHtml } from "@excel/xls/text/html/tokenizer";

/** An element of the tree. */
export interface HtmlElement {
  readonly tag: string;
  readonly attributes: ReadonlyMap<string, string>;
  readonly children: HtmlNode[];
  /** Whether the element was implied by the tree builder rather than written in the file. */
  readonly implied?: boolean;
}

/** An element or a text run. */
export type HtmlNode = HtmlElement | string;

const VOID = new Set([
  "area",
  "base",
  "br",
  "col",
  "embed",
  "hr",
  "img",
  "input",
  "link",
  "meta",
  "param",
  "source",
  "track",
  "wbr",
  "basefont",
  "bgsound",
  "frame",
  "keygen"
]);

/** Start tags that close an open `<p>`. */
const CLOSES_P = new Set([
  "address",
  "article",
  "aside",
  "blockquote",
  "center",
  "details",
  "dir",
  "div",
  "dl",
  "fieldset",
  "figcaption",
  "figure",
  "footer",
  "form",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "header",
  "hr",
  "main",
  "menu",
  "nav",
  "ol",
  "p",
  "pre",
  "section",
  "table",
  "ul",
  "li",
  "dd",
  "dt"
]);

const TABLE_SECTIONS = new Set(["thead", "tbody", "tfoot"]);
const CELLS = new Set(["td", "th"]);
/** Elements that belong to a table's structure, and so need one. */
const TABLE_PARTS = new Set([
  "caption",
  "colgroup",
  "col",
  "thead",
  "tbody",
  "tfoot",
  "tr",
  "td",
  "th"
]);

/**
 * How deep elements nest in the tree. Past it, an element that is not part of a table is not opened — its content
 * goes to the element that is open, as text in the same place — so sloppy markup that never closes a `<font>` or a
 * `<div>` reads as its text instead of as a tree thousands of levels deep. Table structure is still opened, up to
 * {@link MAX_TABLE_TREE_DEPTH}, because it decides which cell text belongs to.
 */
const MAX_TREE_DEPTH = 256;

/** How deep table structure may nest before the page is refused: 128 levels of `table`/`tr`/`td`. */
export const MAX_TABLE_TREE_DEPTH = 512;

/**
 * Parse `html` into a tree under a synthetic root element (`#root`).
 *
 * Every scope question — the innermost table, whether a `<p>` is open in button scope, the nearest open element of a
 * name — is answered from per-name stacks of open positions rather than by searching the stack of open elements, so
 * building the tree is linear in the number of tokens however deeply the page nests.
 *
 * @throws {ExcelLimitExceededError} when table structure nests deeper than {@link MAX_TABLE_TREE_DEPTH}.
 */
export function parseHtml(html: string): HtmlElement {
  const root: HtmlElement = { tag: "#root", attributes: new Map(), children: [] };
  const stack: HtmlElement[] = [root];
  /** The stack positions of the open elements of each name, innermost last. */
  const positions = new Map<string, number[]>();
  const current = (): HtmlElement => stack[stack.length - 1]!;
  const last = (tag: string): number => {
    const open = positions.get(tag);
    return open === undefined || open.length === 0 ? -1 : open[open.length - 1]!;
  };
  const lastOf = (tags: Iterable<string>): number => {
    let at = -1;
    for (const tag of tags) {
      at = Math.max(at, last(tag));
    }
    return at;
  };
  const push = (element: HtmlElement): void => {
    let open = positions.get(element.tag);
    if (open === undefined) {
      open = [];
      positions.set(element.tag, open);
    }
    open.push(stack.length);
    stack.push(element);
  };
  /** Close every element from stack position `index` up. */
  const popTo = (index: number): void => {
    while (stack.length > Math.max(1, index)) {
      positions.get(stack.pop()!.tag)!.pop();
    }
  };
  /** The index of the innermost open `table`, or -1. */
  const tableIndex = (): number => last("table");
  /** Whether an element may be opened at the current depth; refuses table structure past its own bound. */
  const mayOpen = (tag: string): boolean => {
    if (stack.length < MAX_TREE_DEPTH) {
      return true;
    }
    if (!TABLE_PARTS.has(tag) && tag !== "table") {
      return false;
    }
    if (stack.length >= MAX_TABLE_TREE_DEPTH) {
      throw new ExcelLimitExceededError("HTML table nesting level", MAX_TABLE_TREE_DEPTH);
    }
    return true;
  };
  const open = (
    tag: string,
    attributes: ReadonlyMap<string, string>,
    implied = false
  ): HtmlElement => {
    const element: HtmlElement = implied
      ? { tag, attributes, children: [], implied }
      : { tag, attributes, children: [] };
    current().children.push(element);
    push(element);
    return element;
  };
  /** Close what is open inside the innermost table, down to the table itself (or one of `keep`). */
  const closeInsideTable = (keep: ReadonlySet<string>): void => {
    const table = tableIndex();
    if (table < 0) {
      return;
    }
    popTo(Math.max(table, lastOf(keep)) + 1);
  };
  const ensureTable = (): void => {
    if (tableIndex() < 0) {
      open("table", new Map(), true);
    }
  };
  /** Close the innermost open element named one of `tags`, unless one of `boundaries` is open inside it. */
  const closeSibling = (tags: readonly string[], boundaries: readonly string[]): void => {
    const at = lastOf(tags);
    if (at > 0 && at > lastOf(boundaries)) {
      popTo(at);
    }
  };

  const handle = (token: HtmlToken): void => {
    switch (token.type) {
      case "comment":
        return;
      case "text": {
        const parent = current();
        if (isTableStructure(parent.tag)) {
          if (/^[ \t\n\r\f]*$/.test(token.text)) {
            return;
          }
          fosterText(stack, tableIndex(), token.text);
          return;
        }
        parent.children.push(token.text);
        return;
      }
      case "end": {
        const name = token.name;
        if (name === "br") {
          // `</br>` is read as `<br>`, as the standard has it.
          current().children.push({ tag: "br", attributes: new Map(), children: [] });
          return;
        }
        // The nearest open element of the name, within the innermost table unless it is the table itself.
        const at = last(name);
        const limit = name === "table" ? 0 : tableIndex();
        if (at > Math.max(0, limit)) {
          popTo(at);
        }
        return;
      }
      case "start": {
        const name = token.name;
        if (name === "html" || name === "body" || name === "head") {
          // Kept as one element each, wherever they appear; their content is read in place.
          if (last(name) >= 0) {
            return;
          }
        }
        if (CLOSES_P.has(name)) {
          // `p`'s button scope, reduced: stopped by a table or a cell, so a `<p>` in a cell is not closed from
          // outside it.
          closeSibling(["p"], P_SCOPE_BOUNDARIES);
        }
        if (name === "li") {
          closeSibling(["li"], ["ul", "ol", "menu", "table", "td", "th"]);
        } else if (name === "dt" || name === "dd") {
          closeSibling(["dt", "dd"], ["dl", "table", "td", "th"]);
        } else if (name === "option") {
          closeSibling(["option"], ["select", "datalist", "table", "td", "th"]);
        }
        if (!mayOpen(name)) {
          return;
        }
        if (TABLE_PARTS.has(name)) {
          ensureTable();
          if (name === "caption" || name === "colgroup") {
            closeInsideTable(NONE);
          } else if (name === "col") {
            if (current().tag !== "colgroup") {
              closeInsideTable(NONE);
            }
          } else if (TABLE_SECTIONS.has(name)) {
            closeInsideTable(NONE);
          } else if (name === "tr") {
            closeInsideTable(TABLE_SECTIONS);
          } else {
            closeInsideTable(ROW);
            if (current().tag !== "tr") {
              closeInsideTable(TABLE_SECTIONS);
              open("tr", new Map(), true);
            }
          }
        } else if (name === "table" && current().tag === "table") {
          // A table started directly inside a table, outside any cell, ends the first (HTML standard).
          popTo(tableIndex());
        } else if (isTableStructure(current().tag) && name !== "table") {
          // Content inside a table but outside any cell is fostered before the table; as an element that is what
          // its text would be, so open it there.
          const table = stack[tableIndex()]!;
          const tableParent = stack[tableIndex() - 1]!;
          const element: HtmlElement = { tag: name, attributes: token.attributes, children: [] };
          tableParent.children.splice(tableParent.children.lastIndexOf(table), 0, element);
          if (!VOID.has(name) && !token.selfClosing) {
            push(element);
          }
          return;
        }
        open(name, token.attributes);
        if (VOID.has(name) || (token.selfClosing && !CELLS.has(name) && name !== "table")) {
          popTo(stack.length - 1);
        }
        return;
      }
    }
  };
  tokenizeHtml(html, handle);
  return root;
}

const NONE: ReadonlySet<string> = new Set();
const ROW: ReadonlySet<string> = new Set(["tr"]);
const P_SCOPE_BOUNDARIES = ["table", "td", "th", "caption", "button"];

function isTableStructure(tag: string): boolean {
  return tag === "table" || tag === "tr" || TABLE_SECTIONS.has(tag) || tag === "colgroup";
}

function fosterText(stack: HtmlElement[], tableIndex: number, text: string): void {
  if (tableIndex < 1) {
    return;
  }
  const table = stack[tableIndex]!;
  const parent = stack[tableIndex - 1]!;
  // The open table is its parent's last child but for what was fostered before it, so the search is short.
  parent.children.splice(parent.children.lastIndexOf(table), 0, text);
}
