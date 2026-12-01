import { parseCssDeclarations } from "@utils/css-declarations";
import { cssBlockEnd, cssTokenEnd, isCssComment, isCssMarker } from "@utils/css-tokens";
import { describe, expect, it } from "vitest";

function tokens(text: string): string[] {
  const out: string[] = [];
  for (let i = 0; i < text.length;) {
    const end = cssTokenEnd(text, i);
    out.push(text.slice(i, end));
    i = end;
  }
  return out;
}

describe("cssTokenEnd", () => {
  it("reads strings to their closing quote, past escapes, and unclosed to the newline", () => {
    expect(tokens(`"a\\"}"x`)).toEqual([`"a\\"}"`, "x"]);
    expect(tokens(`'a\\\r\nb'`)).toEqual([`'a\\\r\nb'`]);
    expect(tokens(`"ab\nc`)).toEqual([`"ab`, "\n", "c"]);
  });

  it("reads an unquoted url( as one token, whatever its address holds", () => {
    expect(tokens("url(a/*b*/c{d};e)x")).toEqual(["url(a/*b*/c{d};e)", "x"]);
    expect(tokens("URL( a\\)b )")).toEqual(["URL( a\\)b )"]);
    expect(tokens("u\\72l(<!--x-->)")).toEqual(["u\\72l(<!--x-->)"]);
    expect(tokens("url(a")).toEqual(["url(a"]);
  });

  it("reads a malformed url( to its )", () => {
    expect(tokens("url(a b;c)d")).toEqual(["url(a b;c)", "d"]);
    expect(tokens('url(a"b\\)c)d')).toEqual(['url(a"b\\)c)', "d"]);
    expect(tokens("url(a(b)c")).toEqual(["url(a(b)", "c"]);
  });

  it("leaves a quoted url( a function and its string", () => {
    expect(tokens('url( "a)b" )')).toEqual(["url", "(", " ", '"a)b"', " ", ")"]);
    expect(tokens("myurl(a;b)")).toEqual(["myurl", "(", "a", ";", "b", ")"]);
    expect(tokens("-url(a)")).toEqual(["-url", "(", "a", ")"]);
  });

  it("reads --> as a marker only where a token starts", () => {
    expect(tokens("<!--a-->")).toEqual(["<!--", "a--", ">"]);
    expect(tokens(".-->")).toEqual([".", "-->"]);
    expect(tokens("#-->")).toEqual(["#--", ">"]);
    expect(tokens("@-->")).toEqual(["@--", ">"]);
    expect(tokens("a\\ -->")).toEqual(["a\\ --", ">"]);
    expect(tokens("a/**/-->")).toEqual(["a", "/**/", "-->"]);
  });

  it("reads comments whole, unclosed to the end", () => {
    expect(tokens('/* "x */"y"')).toEqual(['/* "x */', '"y"']);
    expect(tokens("a/* x")).toEqual(["a", "/* x"]);
    expect(isCssComment("a/**/", 1)).toBe(true);
    expect(isCssMarker("a<!--", 1)).toBe(true);
  });
});

describe("cssBlockEnd", () => {
  it("finds the matching bracket, nesting the others and passing strings and url(", () => {
    const text = `{a:(b}) "}" url(}) [}] {}}x`;
    expect(cssBlockEnd(text, 0)).toBe(text.length - 2);
    expect(cssBlockEnd("(a]b)", 0)).toBe(4);
    expect(cssBlockEnd("{a", 0)).toBe(2);
  });
});

describe("parseCssDeclarations", () => {
  it("ends a declaration only at a ; outside strings, url( and blocks", () => {
    expect([...parseCssDeclarations('a: url(x;y); b: "c;d"; e: f(g;h); i: [j;k]; l: m')]).toEqual([
      ["a", "url(x;y)"],
      ["b", '"c;d"'],
      ["e", "f(g;h)"],
      ["i", "[j;k]"],
      ["l", "m"]
    ]);
  });

  it("reads a comment as white space, outside strings and url(", () => {
    expect([
      ...parseCssDeclarations(
        '/* a: 1; */ b: 1px/**/solid; c: "/*x*/"; d: url(/*y*/) !/**/important'
      )
    ]).toEqual([
      ["b", "1px solid"],
      ["c", '"/*x*/"'],
      ["d", "url(/*y*/)"]
    ]);
  });
});
