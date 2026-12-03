/**
 * Computing an element's style from the page's CSS, its presentational attributes and its ancestors, and turning the
 * result into a cell's `Style`.
 *
 * **Inheritance.** Every property is inherited except box properties (`width`, `height`, `border*`, `padding*`,
 * `margin*`, `display`) — broader than CSS on purpose, for two properties a reader of a table cares about:
 * `text-decoration`, which CSS does not inherit but paints through to descendants, and `background`, which CSS does
 * not inherit but which a row or table paints behind its cells. The background of anything outside a table (the
 * body, a `div`) is dropped at the table's edge, so a page colour does not fill every cell. `mso-number-format` is
 * inherited as Excel does, so a format set on a row or a `col`-less table reaches its cells.
 *
 * **Defaults** are the user-agent styles that change a cell: `th` is bold and centred, `caption` centred, `b`,
 * `strong`, `i`, `em`, `u`, `s`, `h1`–`h6`, `sup`, `sub`, `center` as in a browser.
 *
 * **Presentational attributes** are read as the CSS they stand for: `bgcolor`, `align` (except on a table, where it
 * floats the table), `valign`, `nowrap`, `<font color size face>`; `width`/`height` are kept per element by the layout.
 */

import type { Alignment, Border, BorderStyle, Borders, Font, Style } from "@excel/types";
import type { StyleSheet } from "@excel/xls/text/html/css";
import { cssUnescape, matchRules, parseCssColor, parseCssLength } from "@excel/xls/text/html/css";
import type { HtmlElement } from "@excel/xls/text/html/tree";
import { resolveNamedFormat, type TextFormat } from "@excel/xls/text/number-formats";
import { parseCssDeclarations } from "@utils/css-declarations";
import type { CssDeclarations } from "@utils/css-declarations";

/** An element's computed declarations. */
export type ComputedStyle = ReadonlyMap<string, string>;

const NOT_INHERITED = /^(?:width|height|border|padding|margin|display|mso-style-parent)/;

const TAG_DEFAULTS: Readonly<Record<string, string>> = {
  th: "font-weight:bold;text-align:center",
  caption: "text-align:center",
  b: "font-weight:bold",
  strong: "font-weight:bold",
  i: "font-style:italic",
  em: "font-style:italic",
  cite: "font-style:italic",
  var: "font-style:italic",
  u: "text-decoration:underline",
  ins: "text-decoration:underline",
  s: "text-decoration:line-through",
  strike: "text-decoration:line-through",
  del: "text-decoration:line-through",
  h1: "font-weight:bold;font-size:24pt",
  h2: "font-weight:bold;font-size:18pt",
  h3: "font-weight:bold;font-size:14pt",
  h4: "font-weight:bold;font-size:12pt",
  h5: "font-weight:bold;font-size:10pt",
  h6: "font-weight:bold;font-size:8pt",
  sup: "vertical-align:super",
  sub: "vertical-align:sub",
  center: "text-align:center",
  pre: "white-space:pre",
  a: "color:#0000ff;text-decoration:underline"
};

const FONT_SIZES = [7.5, 10, 12, 13.5, 18, 24, 36];

/** The computed style of `element`, given its parent's. */
export function computeStyle(
  element: HtmlElement,
  parent: ComputedStyle | undefined,
  sheet: StyleSheet
): ComputedStyle {
  const style = new Map<string, string>();
  if (parent !== undefined) {
    for (const [name, value] of parent) {
      if (NOT_INHERITED.test(name)) {
        continue;
      }
      if (element.tag === "table" && (name === "background" || name === "background-color")) {
        continue;
      }
      style.set(name, value);
    }
  }
  const defaults = TAG_DEFAULTS[element.tag];
  if (defaults !== undefined) {
    assign(style, parseCssDeclarations(defaults));
  }
  assign(style, presentationalHints(element));
  assign(
    style,
    matchRules(sheet, element.tag, element.attributes.get("class"), element.attributes.get("id"))
  );
  const inline = element.attributes.get("style");
  if (inline !== undefined) {
    assign(style, parseCssDeclarations(inline));
  }
  return style;
}

function assign(target: Map<string, string>, source: CssDeclarations): void {
  for (const [name, value] of source) {
    // A shorthand resets the longhands an earlier rule set, as the cascade would.
    if (name === "background") {
      target.delete("background-color");
    } else if (name === "font") {
      for (const longhand of ["font-weight", "font-style", "font-size", "font-family"]) {
        target.delete(longhand);
      }
    }
    target.set(name, value);
  }
}

function presentationalHints(element: HtmlElement): CssDeclarations {
  const hints: CssDeclarations = new Map();
  const attrs = element.attributes;
  const bgcolor = attrs.get("bgcolor");
  if (bgcolor !== undefined) {
    hints.set("background-color", bgcolor);
  }
  const align = attrs.get("align");
  if (align !== undefined && element.tag !== "table" && element.tag !== "img") {
    hints.set("text-align", align.toLowerCase());
  }
  const valign = attrs.get("valign");
  if (valign !== undefined) {
    hints.set("vertical-align", valign.toLowerCase());
  }
  if (attrs.has("nowrap")) {
    hints.set("white-space", "nowrap");
  }
  if (element.tag === "font") {
    const color = attrs.get("color");
    if (color !== undefined) {
      hints.set("color", color);
    }
    const face = attrs.get("face");
    if (face !== undefined) {
      hints.set("font-family", face);
    }
    const size = attrs.get("size");
    if (size !== undefined) {
      const match = /^\s*([+-]?)(\d)/.exec(size);
      if (match) {
        const n = +match[2]!;
        const level = match[1] === "+" ? 3 + n : match[1] === "-" ? 3 - n : n;
        hints.set("font-size", `${FONT_SIZES[Math.max(1, Math.min(7, level)) - 1]}pt`);
      }
    }
  }
  return hints;
}

/** The font a text run in this style is drawn with; only what the page states. */
export function fontOf(style: ComputedStyle): Partial<Font> {
  const font: Partial<Font> = {};
  const shorthand = style.get("font");
  const weight =
    style.get("font-weight") ?? (shorthand && /\bbold\b/i.test(shorthand) ? "bold" : undefined);
  if (weight !== undefined && (/^bold(?:er)?$/i.test(weight) || Number(weight) >= 600)) {
    font.bold = true;
  }
  const fontStyle =
    style.get("font-style") ?? (shorthand && /\bitalic\b/i.test(shorthand) ? "italic" : undefined);
  if (fontStyle !== undefined && /^(?:italic|oblique)/i.test(fontStyle)) {
    font.italic = true;
  }
  const decoration = `${style.get("text-decoration") ?? ""} ${style.get("text-decoration-line") ?? ""}`;
  const msoUnderline = style.get("text-underline-style") ?? style.get("text-underline");
  if (msoUnderline !== undefined && /double/i.test(msoUnderline)) {
    font.underline = "double";
  } else if (
    /underline/i.test(decoration) ||
    (msoUnderline !== undefined && /single/i.test(msoUnderline))
  ) {
    font.underline = true;
  }
  if (/line-through/i.test(decoration)) {
    font.strike = true;
  }
  const vertical = style.get("vertical-align");
  if (vertical === "super") {
    font.vertAlign = "superscript";
  } else if (vertical === "sub") {
    font.vertAlign = "subscript";
  }
  const color = parseCssColor(style.get("color"));
  if (color !== undefined) {
    font.color = { argb: color };
  }
  const size = parseCssLength(style.get("font-size") ?? sizeFromShorthand(shorthand));
  if (size !== undefined && size > 0) {
    font.size = Math.round(size * 2) / 2;
  }
  const family = style.get("font-family");
  if (family !== undefined) {
    const first = family
      .split(",")[0]!
      .trim()
      .replace(/^["']|["']$/g, "");
    if (
      first.length > 0 &&
      !/^(?:serif|sans-serif|monospace|cursive|fantasy|inherit)$/i.test(first)
    ) {
      font.name = first;
    }
  }
  return font;
}

function sizeFromShorthand(shorthand: string | undefined): string | undefined {
  return shorthand === undefined ? undefined : /(\d+(?:\.\d+)?(?:pt|px))/.exec(shorthand)?.[1];
}

/** The number format a style asks for, from `mso-number-format`; `undefined` for General. */
export function numFmtOf(style: ComputedStyle): TextFormat | undefined {
  const format = style.get("mso-number-format");
  return format === undefined ? undefined : resolveNamedFormat(cssUnescape(format));
}

/** A cell's style apart from its font, which comes from its text. */
export function cellStyleOf(style: ComputedStyle, tableBorder: boolean): Partial<Style> {
  const result: Partial<Style> = {};
  const background = parseCssColor(
    style.get("background-color") ?? backgroundColorFromShorthand(style.get("background"))
  );
  if (background !== undefined) {
    result.fill = { type: "pattern", pattern: "solid", fgColor: { argb: background } };
  }
  const alignment: Partial<Alignment> = {};
  const align = style
    .get("text-align")
    ?.toLowerCase()
    .replace(/^-\w+-/, "");
  if (align === "left" || align === "right" || align === "center" || align === "justify") {
    alignment.horizontal = align;
  } else if (align === "start") {
    alignment.horizontal = "left";
  } else if (align === "end") {
    alignment.horizontal = "right";
  }
  const vertical = style.get("vertical-align")?.toLowerCase();
  if (vertical === "top" || vertical === "bottom") {
    alignment.vertical = vertical;
  } else if (vertical === "middle" || vertical === "center") {
    alignment.vertical = "middle";
  } else if (vertical === "baseline") {
    alignment.vertical = "bottom";
  }
  if (Object.keys(alignment).length > 0) {
    result.alignment = alignment;
  }
  const border = bordersOf(style, tableBorder);
  if (border !== undefined) {
    result.border = border;
  }
  return result;
}

function backgroundColorFromShorthand(value: string | undefined): string | undefined {
  if (value === undefined) {
    return undefined;
  }
  return value.split(/\s+(?![^(]*\))/).find(part => parseCssColor(part) !== undefined);
}

/** Whether text in this style keeps its whitespace (`white-space: pre`, `pre-wrap`, `pre-line` keeps newlines). */
export function whiteSpaceOf(style: ComputedStyle): "normal" | "nowrap" | "pre" | "pre-line" {
  const value = style.get("white-space")?.toLowerCase();
  if (value === "nowrap") {
    return "nowrap";
  }
  if (value === "pre" || value === "pre-wrap" || value === "break-spaces") {
    return "pre";
  }
  if (value === "pre-line") {
    return "pre-line";
  }
  return "normal";
}

function bordersOf(style: ComputedStyle, tableBorder: boolean): Partial<Borders> | undefined {
  const borders: Partial<Borders> = {};
  const all = style.get("border");
  for (const side of ["top", "right", "bottom", "left"] as const) {
    const value = style.get(`border-${side}`) ?? all;
    const border =
      value === undefined
        ? tableBorder
          ? { style: "thin" as const }
          : undefined
        : parseBorder(value);
    if (border !== undefined) {
      borders[side] = border;
    }
  }
  return Object.keys(borders).length > 0 ? borders : undefined;
}

/** `".5pt solid windowtext"` → a thin black border. Widths: up to 1px/0.75pt thin, to 2px medium, thicker thick. */
function parseBorder(value: string): Partial<Border> | undefined {
  const parts = value.trim().split(/\s+(?![^(]*\))/);
  let lineStyle: string | undefined;
  let width: number | undefined;
  let color: string | undefined;
  for (const part of parts) {
    const lower = part.toLowerCase();
    if (/^(?:none|hidden|solid|dotted|dashed|double|groove|ridge|inset|outset)$/.test(lower)) {
      lineStyle = lower;
    } else if (lower === "thin") {
      width = 0.75;
    } else if (lower === "medium") {
      width = 1.5;
    } else if (lower === "thick") {
      width = 2.25;
    } else if (parseCssLength(lower) !== undefined) {
      width = parseCssLength(lower);
    } else if (parseCssColor(lower) !== undefined) {
      color = parseCssColor(lower);
    }
  }
  if (lineStyle === undefined || lineStyle === "none" || lineStyle === "hidden" || width === 0) {
    return undefined;
  }
  const w = width ?? 0.75;
  let excel: BorderStyle;
  if (lineStyle === "double") {
    excel = "double";
  } else if (lineStyle === "dotted") {
    excel = "dotted";
  } else if (lineStyle === "dashed") {
    excel = w > 0.75 ? "mediumDashed" : "dashed";
  } else {
    excel = w <= 0.75 ? "thin" : w <= 1.5 ? "medium" : "thick";
  }
  return color === undefined ? { style: excel } : { style: excel, color: { argb: color } };
}
