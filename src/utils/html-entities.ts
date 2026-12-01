/**
 * HTML character references, decoded as the HTML standard's tokenizer decodes them: decimal and hexadecimal
 * references (with the windows-1252 remapping of 0x80–0x9F and U+FFFD for zero, surrogates and out-of-range values),
 * and the named references in {@link NAMED_ENTITIES}, including the legacy names the standard accepts without a
 * semicolon. An unknown name is left as written, which is also what a browser does with a name it does not know.
 *
 * Shared by the `.xls` HTML reader and Word's HTML import.
 */

/** The named character references decoded — the HTML 4 set (Latin-1, symbols and Greek, special characters), not the standard's 2,231. */
const NAMED_ENTITIES: ReadonlyMap<string, string> = /* @__PURE__ */ buildEntities();

function buildEntities(): Map<string, string> {
  const map = new Map<string, string>([
    ["amp", "&"],
    ["lt", "<"],
    ["gt", ">"],
    ["quot", '"'],
    ["apos", "'"],
    ["euro", "€"],
    ["ndash", "–"],
    ["mdash", "—"],
    ["lsquo", "‘"],
    ["rsquo", "’"],
    ["sbquo", "‚"],
    ["ldquo", "“"],
    ["rdquo", "”"],
    ["bdquo", "„"],
    ["bull", "•"],
    ["hellip", "…"],
    ["trade", "™"],
    ["permil", "‰"],
    ["dagger", "†"],
    ["Dagger", "‡"],
    ["lsaquo", "‹"],
    ["rsaquo", "›"],
    ["oelig", "œ"],
    ["OElig", "Œ"],
    ["scaron", "š"],
    ["Scaron", "Š"],
    ["Yuml", "Ÿ"],
    ["fnof", "ƒ"],
    ["circ", "ˆ"],
    ["tilde", "˜"],
    ["ensp", "\u2002"],
    ["emsp", "\u2003"],
    ["thinsp", "\u2009"],
    ["zwnj", "\u200c"],
    ["zwj", "\u200d"],
    ["lrm", "\u200e"],
    ["rlm", "\u200f"],
    ["minus", "−"],
    ["larr", "←"],
    ["rarr", "→"],
    ["uarr", "↑"],
    ["darr", "↓"],
    ["le", "≤"],
    ["ge", "≥"],
    ["ne", "≠"],
    ["infin", "∞"],
    ["prime", "\u2032"],
    ["Prime", "\u2033"],
    ["oline", "\u203E"],
    ["lowast", "\u2217"],
    ["radic", "\u221A"],
    ["sum", "\u2211"],
    ["prod", "\u220F"],
    ["int", "\u222B"],
    ["part", "\u2202"],
    ["nabla", "\u2207"],
    ["equiv", "\u2261"],
    ["asymp", "\u2248"],
    ["sub", "\u2282"],
    ["sup", "\u2283"],
    ["nsub", "\u2284"],
    ["sube", "\u2286"],
    ["supe", "\u2287"],
    ["oplus", "\u2295"],
    ["otimes", "\u2297"],
    ["perp", "\u22A5"],
    ["and", "\u2227"],
    ["or", "\u2228"],
    ["exist", "\u2203"],
    ["forall", "\u2200"],
    ["empty", "\u2205"],
    ["isin", "\u2208"],
    ["notin", "\u2209"],
    ["ni", "\u220B"],
    ["there4", "\u2234"],
    ["sim", "\u223C"],
    ["cong", "\u2245"],
    ["prop", "\u221D"],
    ["alpha", "\u03B1"],
    ["beta", "\u03B2"],
    ["gamma", "\u03B3"],
    ["delta", "\u03B4"],
    ["epsilon", "\u03B5"],
    ["zeta", "\u03B6"],
    ["eta", "\u03B7"],
    ["theta", "\u03B8"],
    ["iota", "\u03B9"],
    ["kappa", "\u03BA"],
    ["lambda", "\u03BB"],
    ["mu", "\u03BC"],
    ["nu", "\u03BD"],
    ["xi", "\u03BE"],
    ["omicron", "\u03BF"],
    ["pi", "\u03C0"],
    ["rho", "\u03C1"],
    ["sigma", "\u03C3"],
    ["tau", "\u03C4"],
    ["upsilon", "\u03C5"],
    ["phi", "\u03C6"],
    ["chi", "\u03C7"],
    ["psi", "\u03C8"],
    ["omega", "\u03C9"],
    ["Alpha", "\u0391"],
    ["Beta", "\u0392"],
    ["Gamma", "\u0393"],
    ["Delta", "\u0394"],
    ["Epsilon", "\u0395"],
    ["Zeta", "\u0396"],
    ["Eta", "\u0397"],
    ["Theta", "\u0398"],
    ["Iota", "\u0399"],
    ["Kappa", "\u039A"],
    ["Lambda", "\u039B"],
    ["Mu", "\u039C"],
    ["Nu", "\u039D"],
    ["Xi", "\u039E"],
    ["Omicron", "\u039F"],
    ["Pi", "\u03A0"],
    ["Rho", "\u03A1"],
    ["Sigma", "\u03A3"],
    ["Tau", "\u03A4"],
    ["Upsilon", "\u03A5"],
    ["Phi", "\u03A6"],
    ["Chi", "\u03A7"],
    ["Psi", "\u03A8"],
    ["Omega", "\u03A9"],
    ["harr", "\u2194"],
    ["lArr", "\u21D0"],
    ["uArr", "\u21D1"],
    ["rArr", "\u21D2"],
    ["dArr", "\u21D3"],
    ["hArr", "\u21D4"],
    ["crarr", "\u21B5"],
    ["frac13", "\u2153"],
    ["frac23", "\u2154"],
    ["frac15", "\u2155"],
    ["frac18", "\u215B"],
    ["frac38", "\u215C"],
    ["frac58", "\u215D"],
    ["frac78", "\u215E"],
    ["spades", "\u2660"],
    ["clubs", "\u2663"],
    ["hearts", "\u2665"],
    ["diams", "\u2666"],
    ["loz", "\u25CA"]
  ]);
  // U+00A0 … U+00FF, in code point order: the HTML 4 Latin-1 names.
  const latin1 =
    "nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute " +
    "micro para middot cedil sup1 ordm raquo frac14 frac12 frac34 iquest Agrave Aacute Acirc Atilde Auml Aring AElig " +
    "Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash " +
    "Ugrave Uacute Ucirc Uuml Yacute THORN szlig agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc " +
    "euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml " +
    "yacute thorn yuml";
  latin1.split(" ").forEach((name, index) => map.set(name, String.fromCharCode(0xa0 + index)));
  return map;
}

/** The names the standard also accepts without a semicolon, among those {@link NAMED_ENTITIES} holds. */
const LEGACY_NO_SEMICOLON = /* @__PURE__ */ new Set([
  "amp",
  "lt",
  "gt",
  "quot",
  "nbsp",
  "copy",
  "reg"
]);

/** The standard's replacements for numeric references to C1 controls, which are read as windows-1252. */
const C1_REMAP: Readonly<Record<number, number>> = {
  0x80: 0x20ac,
  0x82: 0x201a,
  0x83: 0x0192,
  0x84: 0x201e,
  0x85: 0x2026,
  0x86: 0x2020,
  0x87: 0x2021,
  0x88: 0x02c6,
  0x89: 0x2030,
  0x8a: 0x0160,
  0x8b: 0x2039,
  0x8c: 0x0152,
  0x8e: 0x017d,
  0x91: 0x2018,
  0x92: 0x2019,
  0x93: 0x201c,
  0x94: 0x201d,
  0x95: 0x2022,
  0x96: 0x2013,
  0x97: 0x2014,
  0x98: 0x02dc,
  0x99: 0x2122,
  0x9a: 0x0161,
  0x9b: 0x203a,
  0x9c: 0x0153,
  0x9e: 0x017e,
  0x9f: 0x0178
};

/**
 * Decode character references in `text`. In an attribute value a legacy name without its semicolon followed by an
 * alphanumeric or `=` is left alone (`?a=1&copy=2`), as the standard requires.
 */
export function decodeCharacterReferences(text: string, inAttribute: boolean): string {
  if (!text.includes("&")) {
    return text;
  }
  return text.replace(
    /&(#[xX][0-9A-Fa-f]+;?|#[0-9]+;?|[A-Za-z][A-Za-z0-9]*;?)/g,
    (whole: string, body: string, offset: number, input: string) => {
      if (body.startsWith("#")) {
        const hex = body[1] === "x" || body[1] === "X";
        const digits = body.slice(hex ? 2 : 1).replace(";", "");
        let code = Number.parseInt(digits, hex ? 16 : 10);
        if (C1_REMAP[code] !== undefined) {
          code = C1_REMAP[code]!;
        }
        if (!(code > 0 && code <= 0x10ffff) || (code >= 0xd800 && code <= 0xdfff)) {
          return "\ufffd";
        }
        return String.fromCodePoint(code);
      }
      const terminated = body.endsWith(";");
      const name = terminated ? body.slice(0, -1) : body;
      if (terminated) {
        const value = NAMED_ENTITIES.get(name);
        if (value !== undefined) {
          return value;
        }
      }
      // Without a semicolon only a legacy name is recognised, and it may be a prefix of what follows (`&ampx`).
      for (let cut = Math.min(name.length, 6); cut >= 2; cut--) {
        const prefix = name.slice(0, cut);
        if (LEGACY_NO_SEMICOLON.has(prefix) && (!terminated || cut < name.length)) {
          const rest = whole.slice(1 + cut);
          if (inAttribute && /^[A-Za-z0-9=]/.test(rest + input.charAt(offset + whole.length))) {
            return whole;
          }
          return NAMED_ENTITIES.get(prefix)! + rest;
        }
      }
      return whole;
    }
  );
}

/** ASCII whitespace as the HTML standard defines it. */
export function isHtmlSpace(code: number): boolean {
  return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d || code === 0x0c;
}
