import { getWorksheets } from "@excel/core/workbook-core";
import { ExcelLimitExceededError, XlsParseError } from "@excel/errors";
import { getHyperlink, getStyle, getValue } from "@excel/surface/cell";
import { getWidth as getColumnWidth } from "@excel/surface/column";
import { find as findValidation } from "@excel/surface/data-validation";
import { getModel as getNamesModel } from "@excel/surface/defined-names";
import * as Hyperlink from "@excel/surface/hyperlink";
import { toString as rangeToString } from "@excel/surface/range";
import { isHidden as isRowHidden } from "@excel/surface/row";
import { getAutoFilter, getMergedRegions, getName } from "@excel/surface/worksheet";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { sniffTextWorkbook } from "@excel/xls/text/detect";
import { parseCssColor } from "@excel/xls/text/html/css";
import { declaredHtmlCharset, parseHtmlWorkbook } from "@excel/xls/text/html/read";
import { parseHtml } from "@excel/xls/text/html/tree";
import type { HtmlElement } from "@excel/xls/text/html/tree";
import { DECIMAL_POINT, parseNumberText } from "@excel/xls/text/html/value-typing";
import { parseFormattedDate } from "@excel/xls/text/number-formats";
import { MAX_MERGED_CELLS } from "@excel/xls/text/read-common";
import { r1c1ToA1 } from "@excel/xls/text/spreadsheetml/r1c1";
import { parseSpreadsheetMl } from "@excel/xls/text/spreadsheetml/read";
import { decodeCharacterReferences } from "@utils/html-entities";
import { describe, expect, it } from "vitest";

const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

function read(html: string) {
  const { workbook } = loaded(parseHtmlWorkbook(encode(html)));
  return workbook._worksheets.find(Boolean)!;
}

/** A SpreadsheetML workbook around `sheets` (each a `<Worksheet>`), with `styles` and workbook-level `names`. */
function sml(sheets: string, styles = "", names = ""): Uint8Array {
  return encode(
    `<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>` +
      `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
      `<Styles>${styles}</Styles>${names === "" ? "" : `<Names>${names}</Names>`}${sheets}</Workbook>`
  );
}

function readSml(sheets: string, styles = "", names = "") {
  const { workbook, diagnostics } = loaded(parseSpreadsheetMl(sml(sheets, styles, names)));
  return { workbook, diagnostics, ws: getWorksheets(workbook)[0]! };
}

function shape(element: HtmlElement): unknown {
  return [
    element.tag,
    ...element.children.map(child => (typeof child === "string" ? child : shape(child)))
  ];
}

describe("sniffTextWorkbook", () => {
  it("recognises HTML and SpreadsheetML past a prolog", () => {
    expect(sniffTextWorkbook(encode("\ufeff  <!-- x --><!DOCTYPE html><html>"))).toBe("html");
    expect(sniffTextWorkbook(encode("<TABLE border=1>"))).toBe("html");
    expect(sniffTextWorkbook(encode("\n<tr><td>1"))).toBe("html");
    expect(
      sniffTextWorkbook(
        encode('<?xml version="1.0"?>\n<?mso-application progid="Excel.Sheet"?>\n<Workbook>')
      )
    ).toBe("spreadsheetml");
    expect(
      sniffTextWorkbook(
        encode('<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">')
      )
    ).toBe("spreadsheetml");
  });

  it("claims Workbook only in the SpreadsheetML namespace its own start tag binds", () => {
    for (const root of [
      '<Workbook data="urn:schemas-microsoft-com:office:spreadsheet">',
      '<ss:Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">',
      '<Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">',
      '<Workbook xmlns="urn:other"><x xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>'
    ]) {
      expect(sniffTextWorkbook(encode(`<?xml version="1.0"?>${root}`)), root).toBeUndefined();
    }
  });

  it("recognises a page that opens with a title above its table", () => {
    for (const first of [
      "<p>Statement</p>",
      "<span>x</span>",
      "<font size=4>T</font>",
      "<br>",
      "<h1>R</h1>",
      "<center>c</center>",
      "<b>B</b>",
      "<i>I</i>"
    ]) {
      expect(sniffTextWorkbook(encode(`${first}\n<table><tr><td>1</td></tr></table>`)), first).toBe(
        "html"
      );
      // Without a table it is any fragment of markup, not a workbook.
      expect(sniffTextWorkbook(encode(`${first} plain text`)), first).toBeUndefined();
    }
  });

  it("looks past a long comment before SpreadsheetML", () => {
    const comment = `<!-- ${"licence text ".repeat(800)} -->`;
    expect(comment.length).toBeGreaterThan(4096);
    expect(
      sniffTextWorkbook(
        encode(
          `<?xml version="1.0"?>${comment}<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">`
        )
      )
    ).toBe("spreadsheetml");
  });

  it("claims XML that starts with a table only as XHTML", () => {
    expect(sniffTextWorkbook(encode('<?xml version="1.0"?><table><tr/></table>'))).toBeUndefined();
    expect(
      sniffTextWorkbook(
        encode('<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml"><table>')
      )
    ).toBe("html");
    // The namespace must be the root's default one, not a string that contains it.
    for (const root of [
      '<html data-x="http://www.w3.org/1999/xhtml">',
      '<html xmlns="http://www.w3.org/1999/xhtml.evil">',
      '<html xmlns:h="http://www.w3.org/1999/xhtml">',
      // Inside another attribute's value, whatever that value holds.
      `<html title=" xmlns='http://www.w3.org/1999/xhtml'">`,
      // Not a well-formed start tag, so no attribute of it is read.
      '<html xmlns="http://www.w3.org/1999/xhtml" xmlns="x">',
      '<html a=1 xmlns="http://www.w3.org/1999/xhtml">',
      '<html xmlns="http://www.w3.org/1999/xhtml"'
    ]) {
      expect(
        sniffTextWorkbook(encode(`<?xml version="1.0"?>${root}<table>`)),
        root
      ).toBeUndefined();
    }
    for (const root of [
      "<html xmlns='http://www.w3.org/1999/xhtml'>",
      // A `>` in an earlier value does not end the tag.
      '<html title="a > b" xmlns="http://www.w3.org/1999/xhtml">',
      // The value is compared with its references decoded.
      '<html xmlns="http&#58;//www.w3.org/1999/xhtml">',
      '<html\n  xmlns = "http://www.w3.org/1999/xhtml" />'
    ]) {
      expect(sniffTextWorkbook(encode(`<?xml version='1.0'?>${root}<table>`)), root).toBe("html");
    }
    expect(sniffTextWorkbook(encode('<?xml version="1.0"?><!DOCTYPE html><html><table>'))).toBe(
      "html"
    );
  });

  it("claims nothing else", () => {
    expect(sniffTextWorkbook(encode("a,<table>,c\n1,2,3\n"))).toBeUndefined();
    expect(sniffTextWorkbook(encode("plain text\n<p>then markup</p><table>"))).toBeUndefined();
    expect(sniffTextWorkbook(encode("a,b,c\n1,2,3\n"))).toBeUndefined();
    expect(sniffTextWorkbook(encode("hello <table>"))).toBeUndefined();
    expect(sniffTextWorkbook(encode('<?xml version="1.0"?><root/>'))).toBeUndefined();
    expect(sniffTextWorkbook(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0]))).toBeUndefined();
    expect(sniffTextWorkbook(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1]))).toBeUndefined();
    expect(sniffTextWorkbook(new Uint8Array())).toBeUndefined();
  });
});

describe("HTML tokenizer and tree", () => {
  it("decodes character references as the standard does", () => {
    expect(
      decodeCharacterReferences("&amp;&lt;&#65;&#x42;&#128;&eacute;&nbsp&unknown;", false)
    ).toBe("&<AB€é\u00a0&unknown;");
    expect(decodeCharacterReferences("?a=1&copy=2", true)).toBe("?a=1&copy=2");
  });

  it("implies table structure and closes cells", () => {
    expect(shape(parseHtml("<td>a<td>b<tr><td>c"))).toEqual([
      "#root",
      ["table", ["tr", ["td", "a"], ["td", "b"]], ["tr", ["td", "c"]]]
    ]);
  });

  it("reads attributes in every quoting style and skips raw text", () => {
    const root = parseHtml(
      `<td a=1 b='2' c="3" d><script>"<td>"</script><!--[if gte mso 9]><td>x<![endif]--></td>`
    );
    const td = (root.children[0] as HtmlElement).children[0] as HtmlElement;
    const cell = td.children[0] as HtmlElement;
    expect([...cell.attributes]).toEqual([
      ["a", "1"],
      ["b", "2"],
      ["c", "3"],
      ["d", ""]
    ]);
    expect(shape(cell)).toEqual(["td", ["script", '"<td>"']]);
  });
});

describe("HTML cells", () => {
  it("collapses whitespace and keeps <br> and blocks as line breaks", () => {
    const ws = read(
      "<table><tr><td>  a \n b <br> c<p>d</p></td><td><pre>x  y</pre></td></tr></table>"
    );
    expect(getValue(ws, "A1")).toBe("a b\nc\nd");
    expect(getValue(ws, "B1")).toBe("x  y");
  });

  it("types plain values conservatively", () => {
    const ws = read(
      "<table><tr><td>007</td><td>1234567890123456</td><td>-1.5e2</td><td>TRUE</td><td>$5</td><td>5%</td></tr></table>"
    );
    expect(getValue(ws, "A1")).toBe("007");
    expect(getValue(ws, "B1")).toBe("1234567890123456");
    expect(getValue(ws, "C1")).toBe(-150);
    expect(getValue(ws, "D1")).toBe(true);
    expect(getValue(ws, "E1")).toBe(5);
    expect(getStyle(ws, "E1").numFmt).toBe('"$"#,##0_);[Red]\\("$"#,##0\\)');
    expect(getValue(ws, "F1")).toBe(0.05);
  });

  it("reads a value through an mso-number-format", () => {
    const ws = read(
      `<style>.d{mso-number-format:"dd\\/mm\\/yyyy"} .n{mso-number-format:Standard}</style>` +
        `<table><tr><td class=d>03/04/2024</td><td class=n>(1,234.50)</td>` +
        `<td style="mso-number-format:'\\@'">00123</td></tr></table>`
    );
    expect(getValue(ws, "A1")).toEqual(new Date(Date.UTC(2024, 3, 3)));
    expect(getValue(ws, "B1")).toBe(-1234.5);
    expect(getStyle(ws, "B1").numFmt).toBe("#,##0.00");
    expect(getValue(ws, "C1")).toBe("00123");
  });

  it("drops comments and <!-- --> from a style sheet outside strings only", () => {
    const ws = read(
      `<style><!-- /* td{color:red} */ .a{mso-number-format:"<!--0"} --> .b/**/.c{mso-number-format:"/*0*/"} ` +
        `<<!--!-- .d{mso-number-format:"0.0"}</style>` +
        `<table><tr><td class=a>1</td><td class="b c">2</td><td class=d>3</td></tr></table>`
    );
    expect(getStyle(ws, "A1").numFmt).toBe("<!--0");
    expect(getStyle(ws, "B1").numFmt).toBe("/*0*/");
    // Removing the inner marker leaves `<!--` in the text, which is not a marker and spoils the selector.
    expect(getStyle(ws, "C1").numFmt).toBeUndefined();
  });

  it("reads a style sheet's strings and escapes as one token wherever it scans", () => {
    const ws = read(
      // An escaped quote does not end the string, so its `}` does not end the rule.
      `<style>.e{mso-number-format:"a\\"}"} .f{mso-number-format:"0.0"} ` +
        // `-->` continues a name it follows (`.x--` and `>`), so the selector is not `.x`.
        `.x-->{mso-number-format:"0.00"}</style>` +
        `<table><tr><td class=e>1</td><td class=f>2</td><td class=x>3</td></tr></table>`
    );
    expect(getStyle(ws, "A1").numFmt).toBe('a"}');
    expect(getStyle(ws, "B1").numFmt).toBe("0.0");
    expect(getStyle(ws, "C1").numFmt).toBeUndefined();
  });

  it("reads an unquoted url( in a style sheet or a style attribute as one value", () => {
    const ws = read(
      `<style>.u{background:url(a/*b{c};d}e);mso-number-format:"0.0"} .v{mso-number-format:"0.00"}</style>` +
        `<table><tr><td class=u>1</td><td class=v>2</td>` +
        `<td style="background:url(x;y);mso-number-format:'0.000'">3</td></tr></table>`
    );
    expect(getStyle(ws, "A1").numFmt).toBe("0.0");
    expect(getStyle(ws, "B1").numFmt).toBe("0.00");
    expect(getStyle(ws, "C1").numFmt).toBe("0.000");
  });

  it("applies inline CSS and rich text", () => {
    const ws = read(
      `<table><tr><td style="font-weight:bold;color:#00f;background-color:rgb(255,0,0);text-align:right;vertical-align:middle">x</td>` +
        `<td><b>bold</b> plain</td></tr></table>`
    );
    expect(getStyle(ws, "A1")).toMatchObject({
      font: { bold: true, color: { argb: "FF0000FF" } },
      fill: { fgColor: { argb: "FFFF0000" } },
      alignment: { horizontal: "right", vertical: "middle" }
    });
    expect(getValue(ws, "B1")).toEqual({
      richText: [{ text: "bold", font: { bold: true } }, { text: " plain" }]
    });
  });

  it("gives rowspan its grid occupancy", () => {
    const ws = read(
      "<table><tr><td rowspan=3>a</td><td>b</td></tr><tr><td>c</td></tr><tr><td colspan=2>d</td></tr></table>"
    );
    expect(getValue(ws, "B2")).toBe("c");
    expect(getValue(ws, "B3")).toBe("d");
    expect(
      getMergedRegions(ws)
        .map(range => rangeToString(range))
        .sort()
    ).toEqual(["A1:A3", "B3:C3"]);
  });

  it("places thead first and tfoot last", () => {
    const ws = read(
      "<table><tfoot><tr><td>foot</td></tr></tfoot><tbody><tr><td>body</td></tr></tbody><thead><tr><td>head</td></tr></thead></table>"
    );
    expect([getValue(ws, "A1"), getValue(ws, "A2"), getValue(ws, "A3")]).toEqual([
      "head",
      "body",
      "foot"
    ]);
  });

  it("is bounded by maxCols, a large colspan included", () => {
    expect(() =>
      loaded(
        parseHtmlWorkbook(encode("<table><tr><td colspan=5>x</td></tr></table>"), { maxCols: 4 })
      )
    ).toThrow(ExcelLimitExceededError);
    expect(() =>
      loaded(
        parseHtmlWorkbook(encode("<table><tr><td>a</td><td colspan=1000>x</td></tr></table>"), {
          maxCols: 1000
        })
      )
    ).toThrow(ExcelLimitExceededError);
    expect(() =>
      loaded(
        parseHtmlWorkbook(encode("<table><tr><td>a</td><td colspan=999>x</td></tr></table>"), {
          maxCols: 1000
        })
      )
    ).not.toThrow();
  });

  it("refuses a page of huge spans at the first cell past the grid, without building it", () => {
    const html = `<table><tr>${"<td colspan=1000 rowspan=0>x".repeat(40)}${"<tr><td>y".repeat(50000)}</table>`;
    // Refused at layout, before a sheet exists: a page this size built first would hold 40 000 × 50 000 merged cells.
    // Its wall-clock budget is pinned in `text-readers-timing.node.test.ts`.
    expect(() => loaded(parseHtmlWorkbook(encode(html)))).toThrow(ExcelLimitExceededError);
    expect(() => loaded(parseHtmlWorkbook(encode(html), { maxRows: 100 }))).toThrow(
      ExcelLimitExceededError
    );
  });

  it("counts an HTML table's rows and cells as they are written, its merges' slots among them", () => {
    const table = `<table><tr><td rowspan=5 colspan=2>m</td><td>x</td></tr>${"<tr><td>y</td></tr>".repeat(4)}</table>`;
    expect(() => loaded(parseHtmlWorkbook(encode(table), { maxRows: 4 }))).toThrow(
      expect.objectContaining({ limit: "maxRows" })
    );
    expect(() => loaded(parseHtmlWorkbook(encode(table), { maxCols: 2 }))).toThrow(
      expect.objectContaining({ limit: "maxCols" })
    );
    expect(() =>
      loaded(parseHtmlWorkbook(encode(table), { maxRows: 5, maxCols: 3 }))
    ).not.toThrow();

    // A row with a height and no cell counts against `maxEmptyRows`, not `maxRows`.
    const sized = "<table><tr><td>1</td></tr><tr height=30></tr><tr height=30></tr></table>";
    expect(() => loaded(parseHtmlWorkbook(encode(sized), { maxRows: 1, maxEmptyRows: 1 }))).toThrow(
      expect.objectContaining({ limit: "maxEmptyRows" })
    );
    expect(() =>
      loaded(parseHtmlWorkbook(encode(sized), { maxRows: 1, maxEmptyRows: 2 }))
    ).not.toThrow();
  });

  it("reads merges over more cells than a sheet could hold, when they make none", () => {
    // A merge holds no cell for a covered slot with nothing of its own, so 300 columns merged down 20,000 rows cost 300
    // records — they used to be refused, as if each slot were a cell.
    const ws = read(
      `<table><tr>${"<td rowspan=0>x".repeat(300)}${"<tr><td>y".repeat(20000)}</table>`
    );
    expect(getMergedRegions(ws)).toHaveLength(300);
    expect(getValue(ws, "KN20001")).toBe("x");
  });

  it("refuses formatted merges that would make more cells than a sheet can hold in memory", () => {
    // A formatted top-left cell gives every covered slot its style, and so a cell.
    const html = `<table><tr>${"<td rowspan=0><b>x</b>".repeat(300)}${"<tr><td>y".repeat(20000)}</table>`;
    let error: unknown;
    try {
      loaded(parseHtmlWorkbook(encode(html)));
    } catch (caught) {
      error = caught;
    }
    // The merged-cell budget, not the grid: the refusal comes from counting a merge's cells, before it makes them.
    expect(error).toBeInstanceOf(ExcelLimitExceededError);
    expect((error as ExcelLimitExceededError).allowed).toBe(MAX_MERGED_CELLS);
  });

  it("spans rowspan=0 to the end of its row group", () => {
    const ws = read(
      "<table><tbody><tr><td rowspan=0>a<td>b<tr><td>c<tr><td>d</tbody><tbody><tr><td>e</tbody></table>"
    );
    expect(getValue(ws, "B2")).toBe("c");
    expect(getValue(ws, "B3")).toBe("d");
    expect(getValue(ws, "A4")).toBe("e");
    expect(getMergedRegions(ws).map(range => rangeToString(range))).toEqual(["A1:A3"]);
  });

  it("cuts a colspan short where a rowspan above reaches into it, and reports it", () => {
    const { workbook, diagnostics } = loaded(
      parseHtmlWorkbook(
        encode("<table><tr><td>a<td rowspan=2>x</tr><tr><td colspan=3>y</tr></table>")
      )
    );
    const ws = getWorksheets(workbook)[0]!;
    expect(getValue(ws, "A2")).toBe("y");
    expect(getValue(ws, "B1")).toBe("x");
    expect(
      getMergedRegions(ws)
        .map(range => rangeToString(range))
        .sort()
    ).toEqual(["B1:B2"]);
    expect(diagnostics.lost).toEqual([
      "Sheet1!A2: colspan 3 cut to 1, where a cell above spans down into the row"
    ]);
  });

  it("reads deeply nested markup without overflowing the stack", () => {
    const depth = 100000;
    for (const tag of ["div", "font", "b", "p", "li", "table"]) {
      const html = `${`<${tag}>`.repeat(depth)}<table><tr><td>deep</td></tr></table>`;
      let result: unknown;
      try {
        result = loaded(parseHtmlWorkbook(encode(html)));
      } catch (caught) {
        result = caught;
      }
      expect(result, tag).not.toBeInstanceOf(RangeError);
      // A `<table>` directly inside a table ends it, so those 100 000 tables are siblings, not nested.
      expect(getValue(getWorksheets((result as { workbook: never }).workbook)[0]!, "A1"), tag).toBe(
        "deep"
      );
    }
    const cells = `<table>${"<tr><td><table>".repeat(20000)}`;
    expect(() => parseHtml(cells)).toThrow(ExcelLimitExceededError);
  });

  it("links text and formulas, and keeps a number a number", () => {
    const { workbook, diagnostics } = loaded(
      parseHtmlWorkbook(
        encode(
          `<table><tr><td><a href="https://e.com/a">text</a></td><td><a href="https://e.com/n">42</a></td>` +
            `<td x:num="3" x:fmla="=1+2"><a href="https://e.com/f">3</a></td></tr></table>`
        )
      )
    );
    const ws = getWorksheets(workbook)[0]!;
    expect(getHyperlink(ws, "A1")).toBe("https://e.com/a");
    expect(getValue(ws, "B1")).toBe(42);
    expect(getValue(ws, "C1")).toMatchObject({ formula: "1+2", result: 3 });
    expect(getHyperlink(ws, "C1")).toBe("https://e.com/f");
    // The number keeps its value and the link is held beside it.
    expect(getHyperlink(ws, "B1")).toBe("https://e.com/n");
    expect(Hyperlink.find(ws, "B1")).toEqual({ ref: "B1", target: "https://e.com/n" });
    expect(diagnostics.lost).toEqual([]);
  });
});

describe("HTML charset declarations", () => {
  it("finds a declaration past a long style, and only in the head", () => {
    const style = `<style>${"td{color:red}".repeat(1000)}</style>`;
    expect(declaredHtmlCharset(`<html><head>${style}<meta charset="gbk">`)).toBe("gbk");
    expect(declaredHtmlCharset(`<html><body><table><meta charset=gbk>`)).toBeUndefined();
    expect(declaredHtmlCharset(`<head></head><meta charset=gbk>`)).toBeUndefined();
    expect(
      declaredHtmlCharset(
        `<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">`
      )
    ).toBe("windows-1252");
  });

  it("ignores a meta in a comment or a script", () => {
    expect(
      declaredHtmlCharset(
        `<!-- <meta charset=gbk> --><script>"<meta charset=shift_jis>"</script><meta charset=utf-8>`
      )
    ).toBe("utf-8");
  });

  it("reads a page declared past the first 4096 bytes in its encoding", () => {
    const head = `<html><head><style>${" ".repeat(6000)}</style><meta charset="windows-1252"></head>`;
    const bytes = new Uint8Array([
      ...encode(`${head}<table><tr><td>Caf`),
      0xe9,
      ...encode("</table>")
    ]);
    const { workbook, diagnostics } = loaded(parseHtmlWorkbook(bytes));
    expect(diagnostics.encoding).toBe("windows-1252");
    expect(getValue(getWorksheets(workbook)[0]!, "A1")).toBe("Café");
  });

  it("reports bytes that are not UTF-8 in a page that says it is", () => {
    const bytes = new Uint8Array([
      ...encode(`<meta charset="utf-8"><table><tr><td>Caf`),
      0xe9,
      ...encode("</table>")
    ]);
    const { workbook, diagnostics } = loaded(parseHtmlWorkbook(bytes));
    expect(diagnostics.encoding).toBe("utf-8");
    expect(getValue(getWorksheets(workbook)[0]!, "A1")).toBe("Caf\ufffd");
    expect(diagnostics.lost).toEqual([
      "the page declares UTF-8 but holds bytes that are not UTF-8: each was read as U+FFFD"
    ]);
  });
});

describe("CSS colours", () => {
  it("reads CSS colours and refuses words that are not colours", () => {
    expect(parseCssColor("#00f")).toBe("FF0000FF");
    expect(parseCssColor("FF0000")).toBe("FFFF0000");
    expect(parseCssColor("rgb(255, 0, 0)")).toBe("FFFF0000");
    expect(parseCssColor("hsl(120, 100%, 25%)")).toBe("FF008000");
    expect(parseCssColor("RebeccaPurple")).toBe("FF663399");
    expect(parseCssColor("windowtext")).toBe("FF000000");
    expect(parseCssColor("window")).toBe("FFFFFFFF");
    expect(parseCssColor("transparent")).toBeUndefined();
    expect(parseCssColor("constructor")).toBeUndefined();
    expect(parseCssColor("toString")).toBeUndefined();
    expect(parseCssColor("bad")).toBeUndefined();
  });
});

describe("number reading", () => {
  const n = (text: string): number | Date | undefined =>
    parseNumberText(text, DECIMAL_POINT)?.value;

  it("parses plain and formatted numbers", () => {
    expect(n("0.5")).toBe(0.5);
    expect(n("1,000")).toBe(1000);
    expect(n("€ 1,234.5")).toBe(1234.5);
    expect(n("1,23")).toBeUndefined();
    expect(n("-12%")).toBe(-0.12);
  });

  it("reads the Unicode minus sign, and refuses a sign inside accounting parentheses", () => {
    expect(n("\u22125")).toBe(-5);
    expect(n("\u22121,234.50")).toBe(-1234.5);
    expect(n("(5)")).toBe(-5);
    expect(n("(-5)")).toBeUndefined();
    expect(n("--5")).toBeUndefined();
    expect(n("-5-")).toBeUndefined();
  });

  it("reads -0 as 0", () => {
    expect(Object.is(n("-0"), 0)).toBe(true);
    expect(Object.is(n("-0.00"), 0)).toBe(true);
    expect(Object.is(n("(0)"), 0)).toBe(true);
  });

  it("counts significant digits only, with or without grouping", () => {
    expect(n("100000000000000000000")).toBe(1e20);
    expect(n("123456789012345.000")).toBe(123456789012345);
    expect(n("1234567890123456")).toBeUndefined();
    expect(n("1,234,567,890,123,456")).toBeUndefined();
    expect(n("123,456,789,012,345")).toBe(123456789012345);
  });

  it("tells minutes from months in a date format's field order", () => {
    expect(parseFormattedDate("03/04/2024", "h:mm dd/mm/yyyy")).toEqual(
      new Date(Date.UTC(2024, 3, 3))
    );
    expect(parseFormattedDate("03/04/2024", "mm/dd/yyyy h:mm")).toEqual(
      new Date(Date.UTC(2024, 2, 4))
    );
    expect(parseFormattedDate("03/04/2024", "dddd, mmmm d, yyyy")).toEqual(
      new Date(Date.UTC(2024, 2, 4))
    );
  });
});

describe("r1c1ToA1", () => {
  it("converts references and leaves the rest alone", () => {
    expect(r1c1ToA1("SUM(R[-2]C:R[-1]C)", 5, 3)).toBe("SUM(C3:C4)");
    expect(r1c1ToA1("R1C1+RC[1]", 2, 2)).toBe("$A$1+C2");
    expect(r1c1ToA1('ROUND(Rate,2)&"R1C1"', 1, 1)).toBe('ROUND(Rate,2)&"R1C1"');
    expect(r1c1ToA1("SUM(R2:R4)+SUM(C[-1])", 1, 3)).toBe("SUM($2:$4)+SUM(B:B)");
    expect(r1c1ToA1("'R1 Sheet'!R1C2", 1, 1)).toBe("'R1 Sheet'!$B$1");
  });

  it("copies structured references and external workbook indices through", () => {
    expect(r1c1ToA1("SUM(Tbl[[#This Row],[C2]])+RC[1]", 2, 2)).toBe(
      "SUM(Tbl[[#This Row],[C2]])+C2"
    );
    expect(r1c1ToA1("Tbl[Rate]*R1C1", 1, 1)).toBe("Tbl[Rate]*$A$1");
    expect(r1c1ToA1("Tbl[[Col'[x']]]", 1, 1)).toBe("Tbl[[Col'[x']]]");
    expect(r1c1ToA1("[1]Sheet1!R1C1", 1, 1)).toBe("[1]Sheet1!$A$1");
  });

  it("turns a reference outside the grid into #REF! and reports it", () => {
    const invalid: string[] = [];
    expect(r1c1ToA1("R0C1+C20000+R1C1", 1, 1, ref => invalid.push(ref))).toBe("#REF!+#REF!+$A$1");
    expect(invalid).toEqual(["R0C1", "C20000"]);
  });
});

describe("SpreadsheetML in memory", () => {
  it("resolves a style's Parent chain over Default", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table><Row><Cell ss:StyleID="child"><Data ss:Type="Number">1</Data></Cell></Row></Table></Worksheet>`,
      `<Style ss:ID="Default"><Font ss:FontName="Arial" ss:Size="10"/></Style>` +
        `<Style ss:ID="base"><Font ss:Bold="1"/><Interior ss:Color="#FFFF00" ss:Pattern="Solid"/></Style>` +
        `<Style ss:ID="child" ss:Parent="base"><Font ss:Italic="1"/><NumberFormat ss:Format="Fixed"/></Style>`
    );
    expect(getStyle(ws, "A1")).toMatchObject({
      font: { name: "Arial", size: 10, italic: true },
      fill: { pattern: "solid", fgColor: { argb: "FFFFFF00" } },
      numFmt: "0.00"
    });
  });

  it("reads a Number its style shows as a date or a time as a Date, as the other readers do", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table>` +
        `<Row><Cell ss:StyleID="t"><Data ss:Type="Number">0.75</Data></Cell></Row>` +
        `<Row><Cell ss:StyleID="d"><Data ss:Type="Number">45000.5</Data></Cell></Row>` +
        `<Row><Cell ss:StyleID="d"><Data ss:Type="Number">-1</Data></Cell></Row>` +
        `</Table></Worksheet>`,
      `<Style ss:ID="t"><NumberFormat ss:Format="h:mm"/></Style>` +
        `<Style ss:ID="d"><NumberFormat ss:Format="m/d/yy h:mm"/></Style>`
    );
    expect(getValue(ws, "A1")).toEqual(new Date(Date.UTC(1899, 11, 31, 18)));
    expect(getValue(ws, "A2")).toEqual(new Date(Date.UTC(2023, 2, 15, 12)));
    // Outside Excel's date range it stays the number Excel shows as `#####`.
    expect(getValue(ws, "A3")).toBe(-1);
  });

  it("merges across and down, and places cells by ss:Index past gaps", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table>` +
        `<Row><Cell ss:MergeAcross="1" ss:MergeDown="1"><Data ss:Type="String">m</Data></Cell><Cell ss:Index="5"><Data ss:Type="String">e</Data></Cell><Cell><Data ss:Type="String">f</Data></Cell></Row>` +
        `<Row><Cell ss:Index="3"><Data ss:Type="String">c2</Data></Cell></Row>` +
        `<Row ss:Index="10"><Cell><Data ss:Type="String">a10</Data></Cell></Row>` +
        `</Table></Worksheet>`
    );
    expect(getMergedRegions(ws).map(range => rangeToString(range))).toEqual(["A1:B2"]);
    expect(getValue(ws, "E1")).toBe("e");
    expect(getValue(ws, "F1")).toBe("f");
    expect(getValue(ws, "C2")).toBe("c2");
    expect(getValue(ws, "A10")).toBe("a10");
  });

  it("reads DateTime, Boolean and every error value", () => {
    const { ws, diagnostics } = readSml(
      `<Worksheet ss:Name="S"><Table><Row>` +
        `<Cell><Data ss:Type="DateTime">2024-02-29T13:45:30.250</Data></Cell>` +
        `<Cell><Data ss:Type="Boolean">1</Data></Cell>` +
        `<Cell><Data ss:Type="Error">#SPILL!</Data></Cell>` +
        `<Cell><Data ss:Type="Error">#CALC!</Data></Cell>` +
        `<Cell><Data ss:Type="Error">#GETTING_DATA</Data></Cell>` +
        `</Row></Table></Worksheet>`
    );
    expect(getValue(ws, "A1")).toEqual(new Date(Date.UTC(2024, 1, 29, 13, 45, 30, 250)));
    expect(getValue(ws, "B1")).toBe(true);
    expect(getValue(ws, "C1")).toEqual({ error: "#SPILL!" });
    expect(getValue(ws, "D1")).toEqual({ error: "#CALC!" });
    expect(getValue(ws, "E1")).toEqual({ error: "#GETTING_DATA" });
    expect(diagnostics.lost).toEqual([]);
  });

  it("reads a data validation in R1C1", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table/><DataValidation xmlns="urn:schemas-microsoft-com:office:excel">` +
        `<Range>R2C2:R5C2</Range><Type>Whole</Type><Min>1</Min><Max>R1C1</Max></DataValidation></Worksheet>`
    );
    expect(findValidation(ws, "B3")).toMatchObject({
      type: "whole",
      operator: "between",
      formulae: [1, "$A$1"]
    });
  });

  it("keeps a linked formula's formula and a linked number's value", () => {
    const { ws, diagnostics } = readSml(
      `<Worksheet ss:Name="S"><Table><Row>` +
        `<Cell ss:HRef="https://e.com/f" ss:Formula="=1+2"><Data ss:Type="Number">3</Data></Cell>` +
        `<Cell ss:HRef="https://e.com/n"><Data ss:Type="Number">5</Data></Cell>` +
        `<Cell ss:HRef="https://e.com/t" ss:HRefScreenTip="tip"><Data ss:Type="String">t</Data></Cell>` +
        `</Row></Table></Worksheet>`
    );
    expect(getValue(ws, "A1")).toMatchObject({ formula: "1+2", result: 3 });
    expect(getHyperlink(ws, "A1")).toBe("https://e.com/f");
    expect(getValue(ws, "B1")).toBe(5);
    expect(getValue(ws, "C1")).toEqual({ text: "t", hyperlink: "https://e.com/t", tooltip: "tip" });
    expect(Hyperlink.find(ws, "B1")).toEqual({ ref: "B1", target: "https://e.com/n" });
    expect(diagnostics.lost).toEqual([]);
  });

  it("refuses a position outside the grid or going backwards, naming where it is in the file", () => {
    const cases = [
      `<Row><Cell ss:Index="0"/></Row>`,
      `<Row ss:Index="-1"/>`,
      `<Row><Cell ss:Index="16385"/></Row>`,
      `<Row ss:Index="1048577"/>`,
      `<Row><Cell ss:Index="3"/><Cell ss:Index="2"/></Row>`,
      `<Row ss:Index="3"/><Row ss:Index="3"/>`,
      `<Row><Cell ss:MergeAcross="20000"/></Row>`,
      `<Row ss:Span="1048576"/>`,
      `<Column ss:Index="0"/>`
    ];
    for (const rows of cases) {
      expect(
        () => readSml(`<Worksheet ss:Name="S"><Table>${rows}</Table></Worksheet>`),
        rows
      ).toThrow(XlsParseError);
    }
    expect(() =>
      readSml(
        `<Worksheet ss:Name="S"><Table><Row/><Row><Cell ss:Index="0"/></Row></Table></Worksheet>`
      )
    ).toThrow(/^S: Table\/Row\[2\]\/Cell\[1\] \(row 2\): ss:Index="0"/);
  });

  it("refuses a cell inside a range merged down from above, as Excel does", () => {
    expect(() =>
      readSml(
        `<Worksheet ss:Name="S"><Table>` +
          `<Row><Cell ss:MergeDown="1"><Data ss:Type="String">a</Data></Cell><Cell><Data ss:Type="String">b</Data></Cell></Row>` +
          `<Row><Cell><Data ss:Type="String">c</Data></Cell></Row>` +
          `</Table></Worksheet>`
      )
    ).toThrow(XlsParseError);
  });

  it("reads a merge over the whole sheet as one record", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table><Row><Cell ss:MergeAcross="16383" ss:MergeDown="1048575"><Data ss:Type="String">all</Data></Cell></Row></Table></Worksheet>`
    );
    expect(getMergedRegions(ws).map(range => rangeToString(range))).toEqual(["A1:XFD1048576"]);
    expect(getValue(ws, "XFD1048576")).toBe("all");
  });

  it("refuses a formatted merge too large to hold before building it", () => {
    // 16 384 × 1 048 576 cells, each given the top-left cell's style: built first, the read would exhaust memory long
    // before it could refuse.
    expect(() =>
      readSml(
        `<Worksheet ss:Name="S"><Table><Row><Cell ss:StyleID="b" ss:MergeAcross="16383" ss:MergeDown="1048575"/></Row></Table></Worksheet>`,
        `<Style ss:ID="b"><Font ss:Bold="1"/></Style>`
      )
    ).toThrow(ExcelLimitExceededError);
  });

  it("refuses a huge styled Row ss:Span past maxRows before styling any row", () => {
    expect(() =>
      loaded(
        parseSpreadsheetMl(
          sml(
            `<Worksheet ss:Name="S"><Table><Row ss:Span="1000000" ss:StyleID="s"/></Table></Worksheet>`,
            `<Style ss:ID="s"><Font ss:Bold="1"/></Style>`
          ),
          { maxRows: 1000 }
        )
      )
    ).toThrow(ExcelLimitExceededError);
  });

  it("counts the rows and cells a sheet holds against maxRows and maxCols, not their positions", () => {
    // The same limits as every other reader: a sheet whose one row sits at row 5000, in column Z, holds one row of one
    // cell. Compared with the position, it was refused here and read from the same sheet saved as XLSX.
    const sparse = sml(
      `<Worksheet ss:Name="S"><Table><Row ss:Index="5000"><Cell ss:Index="26"><Data ss:Type="Number">1</Data></Cell></Row></Table></Worksheet>`
    );
    const { workbook } = loaded(parseSpreadsheetMl(sparse, { maxRows: 1, maxCols: 1 }));
    expect(getValue(getWorksheets(workbook)[0]!, "Z5000")).toBe(1);

    // A merge holds a cell for every slot it covers, so those count.
    const merged = (down: number, across: number) =>
      sml(
        `<Worksheet ss:Name="S"><Table><Row><Cell ss:MergeDown="${down}" ss:MergeAcross="${across}"><Data ss:Type="String">m</Data></Cell></Row></Table></Worksheet>`
      );
    expect(() => loaded(parseSpreadsheetMl(merged(9, 0), { maxRows: 9 }))).toThrow(
      expect.objectContaining({ limit: "maxRows" })
    );
    expect(() => loaded(parseSpreadsheetMl(merged(0, 4), { maxCols: 4 }))).toThrow(
      expect.objectContaining({ limit: "maxCols" })
    );
    expect(() =>
      loaded(parseSpreadsheetMl(merged(9, 4), { maxRows: 10, maxCols: 5 }))
    ).not.toThrow();

    // And a row held for a setting of its own counts against `maxEmptyRows`, not `maxRows`.
    const styled = sml(
      `<Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="Number">1</Data></Cell></Row><Row ss:Index="9" ss:Height="30"/></Table></Worksheet>`
    );
    expect(() => loaded(parseSpreadsheetMl(styled, { maxRows: 1, maxEmptyRows: 0 }))).toThrow(
      expect.objectContaining({ limit: "maxEmptyRows" })
    );
    expect(() => loaded(parseSpreadsheetMl(styled, { maxRows: 1, maxEmptyRows: 1 }))).not.toThrow();
  });

  it("reports a formula reference outside the grid", () => {
    const { ws, diagnostics } = readSml(
      `<Worksheet ss:Name="S"><Table><Row><Cell ss:Formula="=R0C1+1"/></Row></Table></Worksheet>`
    );
    expect(getValue(ws, "A1")).toEqual({ formula: "#REF!+1" });
    expect(diagnostics.lost).toEqual(["S!A1: reference R0C1 is outside the grid, read as #REF!"]);
  });

  it("gives built-in names their _xlnm. form and print names to the sheet", () => {
    const { workbook, ws } = readSml(
      `<Worksheet ss:Name="Data"><Names><NamedRange ss:Name="_FilterDatabase" ss:RefersTo="=Data!R1C1:R5C2" ss:Hidden="1"/></Names><Table/></Worksheet>` +
        `<Worksheet ss:Name="Other"><Table/></Worksheet>`,
      "",
      `<NamedRange ss:Name="Print_Area" ss:RefersTo="=Data!R1C1:R4C3"/><NamedRange ss:Name="Print_Titles" ss:RefersTo="=Other!R1"/>`
    );
    expect(ws.pageSetup.printArea).toBe("A1:C4");
    expect(getWorksheets(workbook)[1]!.pageSetup.printTitlesRow).toBe("1:1");
    expect(getNamesModel(workbook._definedNames)).toEqual([
      expect.objectContaining({
        name: "_xlnm._FilterDatabase",
        localSheetId: 0,
        hidden: true,
        ranges: ["Data!$A$1:$B$5"]
      })
    ]);
  });
});

describe("HTML value typing: conventions from the file", () => {
  function page(html: string) {
    const { workbook, diagnostics } = loaded(parseHtmlWorkbook(encode(html)));
    return { ws: getWorksheets(workbook)[0]!, diagnostics, workbook };
  }
  const column = (...cells: string[]): string =>
    `<table>${cells.map(cell => `<tr><td>${cell}</td></tr>`).join("")}</table>`;

  it("reads numbers with a decimal point and comma grouping by default", () => {
    const { ws } = page(
      column("3,200.00", "1,234,567", "1,23", "(12.00)", "12-", "\u221212", "1e3", "5.")
    );
    expect(getValue(ws, "A1")).toBe(3200);
    expect(getStyle(ws, "A1").numFmt).toBe("#,##0.00");
    expect(getValue(ws, "A2")).toBe(1234567);
    expect(getStyle(ws, "A2").numFmt).toBe("#,##0");
    expect(getValue(ws, "A3")).toBe("1,23");
    expect(getValue(ws, "A4")).toBe(-12);
    expect(getStyle(ws, "A4").numFmt).toBeUndefined();
    expect(getValue(ws, "A5")).toBe(-12);
    expect(getValue(ws, "A6")).toBe(-12);
    expect(getValue(ws, "A7")).toBe(1000);
    expect(getStyle(ws, "A7").numFmt).toBe("0.00E+00");
    expect(getValue(ws, "A8")).toBe(5);
  });

  it("keeps digits a number would lose as text", () => {
    const { ws } = page(column("007", "00.5", "1234567890123456789", "0.5", "0"));
    expect(getValue(ws, "A1")).toBe("007");
    expect(getValue(ws, "A2")).toBe("00.5");
    expect(getValue(ws, "A3")).toBe("1234567890123456789");
    expect(getValue(ws, "A4")).toBe(0.5);
    expect(getValue(ws, "A5")).toBe(0);
  });

  it("reads currency and percentages with Excel's formats", () => {
    const { ws } = page(column("$1,234.50", "-$5", "€12", "12 €", "USD 12", "12.5%", "(5%)"));
    expect(getValue(ws, "A1")).toBe(1234.5);
    expect(getStyle(ws, "A1").numFmt).toBe('"$"#,##0.00_);[Red]\\("$"#,##0.00\\)');
    expect(getValue(ws, "A2")).toBe(-5);
    expect(getStyle(ws, "A3").numFmt).toBe("[$€-2]\\ #,##0;[Red]\\-[$€-2]\\ #,##0");
    expect(getValue(ws, "A4")).toBe(12);
    expect(getValue(ws, "A5")).toBe(12);
    expect(getStyle(ws, "A5").numFmt).toBe('"USD "#,##0');
    expect(getValue(ws, "A6")).toBe(0.125);
    expect(getStyle(ws, "A6").numFmt).toBe("0.00%");
    expect(getValue(ws, "A7")).toBe(-0.05);
    expect(getStyle(ws, "A7").numFmt).toBe("0%");
  });

  it("reads a decimal comma from the page's language, its Excel island, or its column", () => {
    const de = page(
      `<html lang="de-DE"><body>${column("1.234,56", "12,5", "3.200")}</body></html>`
    ).ws;
    expect([getValue(de, "A1"), getValue(de, "A2"), getValue(de, "A3")]).toEqual([
      1234.56, 12.5, 3200
    ]);
    const island = page(
      `<html><head><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:DecimalSeparator>,</x:DecimalSeparator>` +
        `<x:ThousandsSeparator> </x:ThousandsSeparator></x:ExcelWorkbook></xml><![endif]--></head>` +
        `<body>${column("1 234,5", "1.5")}</body></html>`
    ).ws;
    expect(getValue(island, "A1")).toBe(1234.5);
    expect(getValue(island, "A2")).toBe("1.5");
    // Column A only reads with a decimal comma, so its `1.234` is a thousand; column B has no evidence.
    const evidence = page(
      "<table><tr><td>12,5</td><td>1.234</td></tr><tr><td>1.234</td><td>1,234</td></tr></table>"
    ).ws;
    expect(getValue(evidence, "A1")).toBe(12.5);
    expect(getValue(evidence, "A2")).toBe(1234);
    expect(getValue(evidence, "B1")).toBe(1.234);
    expect(getValue(evidence, "B2")).toBe(1234);
    // A column that reads both ways stays with the decimal point.
    const mixed = page(column("12,5", "1.5")).ws;
    expect([getValue(mixed, "A1"), getValue(mixed, "A2")]).toEqual(["12,5", 1.5]);
  });

  it("reads ISO, month-name and time-of-day texts as dates and times", () => {
    const { ws } = page(
      column(
        "2026-11-05",
        "2026-11-05 14:30",
        "2026/11/05",
        "5-Nov-2026",
        "14:30",
        "2:30 PM",
        "2026-02-30"
      )
    );
    expect(getValue(ws, "A1")).toEqual(new Date(Date.UTC(2026, 10, 5)));
    // Excel's short date, 14, and with the time, 22: built-ins with no code, kept by their ids.
    expect(getStyle(ws, "A1").numFmt).toBeUndefined();
    expect(getStyle(ws, "A1").numFmtId).toBe(14);
    expect(getValue(ws, "A2")).toEqual(new Date(Date.UTC(2026, 10, 5, 14, 30)));
    expect(getStyle(ws, "A2").numFmt).toBeUndefined();
    expect(getStyle(ws, "A2").numFmtId).toBe(22);
    expect(getValue(ws, "A3")).toEqual(new Date(Date.UTC(2026, 10, 5)));
    expect(getValue(ws, "A4")).toEqual(new Date(Date.UTC(2026, 10, 5)));
    expect(getStyle(ws, "A4").numFmt).toBe("d-mmm-yy");
    // A time alone is a `Date` on Excel's day zero, as the `.xlsx` and `.xls` readers give the same serial.
    expect(getValue(ws, "A5")).toEqual(new Date(Date.UTC(1899, 11, 31, 14, 30)));
    expect(getStyle(ws, "A5").numFmt).toBe("h:mm");
    expect(getValue(ws, "A6")).toEqual(new Date(Date.UTC(1899, 11, 31, 14, 30)));
    expect(getStyle(ws, "A6").numFmt).toBe("h:mm AM/PM");
    expect(getValue(ws, "A7")).toBe("2026-02-30");
  });

  it("orders day and month by the page's language, then the column, else keeps them as text", () => {
    const gb = page(`<html lang="en-GB">${column("03/11/2026")}</html>`).ws;
    expect(getValue(gb, "A1")).toEqual(new Date(Date.UTC(2026, 10, 3)));
    const us = page(`<html lang="en-US">${column("03/11/26", "13/02/2026")}</html>`).ws;
    expect(getValue(us, "A1")).toEqual(new Date(Date.UTC(2026, 2, 11)));
    // Not a month-first date: stays text, and is not an ambiguity.
    expect(getValue(us, "A2")).toBe("13/02/2026");
    const dayFirst = page(column("03/11/2026", "13.02.2026", "05/05/2026")).ws;
    expect(getValue(dayFirst, "A1")).toEqual(new Date(Date.UTC(2026, 10, 3)));
    expect(getValue(dayFirst, "A2")).toEqual(new Date(Date.UTC(2026, 1, 13)));
    const monthFirst = page(column("03/11/2026", "02/13/2026")).ws;
    expect(getValue(monthFirst, "A1")).toEqual(new Date(Date.UTC(2026, 2, 11)));
    const unknown = page(column("Date", "03/11/2026", "05/05/2026", "04/11/2026"));
    expect(getValue(unknown.ws, "A2")).toBe("03/11/2026");
    // The same day either way.
    expect(getValue(unknown.ws, "A3")).toEqual(new Date(Date.UTC(2026, 4, 5)));
    expect(unknown.diagnostics.lost).toEqual([
      "Sheet1!A2:A4: dates with ambiguous day/month order kept as text"
    ]);
    const conflict = page(column("13/02/2026", "02/13/2026"));
    expect(getValue(conflict.ws, "A1")).toBe("13/02/2026");
    expect(conflict.diagnostics.lost).toEqual([
      "Sheet1!A1:A2: dates with ambiguous day/month order kept as text"
    ]);
  });

  it("reads `=` as a formula Excel would enter, and other `=` text as text", () => {
    const { ws } = page(column("=1+2", "=SUM(A1:A1)", "=FOO(", "="));
    expect(getValue(ws, "A1")).toEqual({ formula: "1+2" });
    expect(getValue(ws, "A2")).toEqual({ formula: "SUM(A1:A1)" });
    expect(getValue(ws, "A3")).toBe("=FOO(");
    expect(getValue(ws, "A4")).toBe("=");
    const text = page(
      `<table><tr><td x:str>=1+2</td><td style="mso-number-format:'\\@'">=1</td></tr></table>`
    ).ws;
    expect(getValue(text, "A1")).toBe("=1+2");
    expect(getValue(text, "B1")).toBe("=1");
  });

  it("names the sheet from the Excel island, not the title", () => {
    const named = page(
      `<html><head><title>Statement</title><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>` +
        `<x:ExcelWorksheet><x:Name>Konto &amp; Co</x:Name></x:ExcelWorksheet></x:ExcelWorksheets>` +
        `</x:ExcelWorkbook></xml><![endif]--></head><body>${column("1")}</body></html>`
    );
    expect(getName(named.ws)).toBe("Konto & Co");
    expect(named.workbook.title).toBe("Statement");
    const titled = page(
      `<html><head><title>Statement</title></head><body>${column("1")}</body></html>`
    );
    expect(getName(titled.ws)).toBe("Sheet1");
  });
});

describe("SpreadsheetML page setup, widths and filters", () => {
  it("reads PageSetup, Print and FitToPage, and reports what it cannot hold", () => {
    const { ws, diagnostics } = readSml(
      `<Worksheet ss:Name="S"><Table/><WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">` +
        `<PageSetup><Layout x:Orientation="Landscape" x:CenterHorizontal="1" x:StartPageNumber="2"/>` +
        `<Header x:Margin="0.2" x:Data="&amp;CTitle"/><Footer x:Data="&amp;P"/>` +
        `<PageMargins x:Bottom="0.9" x:Left="0.6" x:Right="0.65" x:Top="0.8"/></PageSetup><FitToPage/>` +
        `<Print><FitWidth>1</FitWidth><FitHeight>0</FitHeight><ValidPrinterInfo/><PaperSizeIndex>9</PaperSizeIndex>` +
        `<Scale>80</Scale><Gridlines/><RowColHeadings/><BlackAndWhite/><DraftQuality/><LeftToRight/>` +
        `<CommentsLayout>SheetEnd</CommentsLayout><PrintErrors>Blank</PrintErrors><NumberofCopies>2</NumberofCopies>` +
        `</Print></WorksheetOptions></Worksheet>`
    );
    expect(ws.pageSetup).toMatchObject({
      orientation: "landscape",
      horizontalCentered: true,
      verticalCentered: false,
      firstPageNumber: 2,
      useFirstPageNumber: true,
      margins: { top: 0.8, bottom: 0.9, left: 0.6, right: 0.65, header: 0.2, footer: 0.5 },
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9,
      scale: 80,
      showGridLines: true,
      showRowColHeaders: true,
      blackAndWhite: true,
      draft: true,
      pageOrder: "overThenDown",
      cellComments: "atEnd",
      errors: "blank",
      copies: 2
    });
    expect(ws.headerFooter).toMatchObject({ oddHeader: "&CTitle", oddFooter: "&P" });
    expect(diagnostics.lost).toEqual([]);
  });

  it("ignores printer settings without ValidPrinterInfo, and gives a sheet Excel 2003's margins", () => {
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table/><WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">` +
        `<Print><PaperSizeIndex>9</PaperSizeIndex><Scale>80</Scale></Print></WorksheetOptions></Worksheet>`
    );
    expect(ws.pageSetup.paperSize).toBeUndefined();
    expect(ws.pageSetup.scale).toBe(100);
    expect(ws.pageSetup.margins).toEqual({
      left: 0.75,
      right: 0.75,
      top: 1,
      bottom: 1,
      header: 0.5,
      footer: 0.5
    });
  });

  it("measures column widths in the Default style's font", () => {
    const sheet = `<Worksheet ss:Name="S"><Table><Column ss:Width="120"/></Table></Worksheet>`;
    const font = (name: string, size: number): string =>
      `<Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="${name}" ss:Size="${size}"/></Style>`;
    // 160 px: Arial 10 and Calibri 11 have a 7-pixel digit, Arial 12 a 9-pixel one.
    expect(getColumnWidth(readSml(sheet, font("Arial", 10)).ws, 1)).toBeCloseTo(160 / 7, 2);
    expect(getColumnWidth(readSml(sheet, font("Calibri", 11)).ws, 1)).toBeCloseTo(160 / 7, 2);
    expect(getColumnWidth(readSml(sheet, font("Arial", 12)).ws, 1)).toBeCloseTo(160 / 9, 2);
    expect(readSml(sheet, font("Arial", 12)).workbook._defaultFont).toMatchObject({
      name: "Arial",
      size: 12
    });
  });

  it("shows the rows of an autofilter that has no criteria", () => {
    const row = (text: string, hidden: boolean): string =>
      `<Row${hidden ? ' ss:Hidden="1"' : ""}><Cell><Data ss:Type="String">${text}</Data></Cell></Row>`;
    const { ws } = readSml(
      `<Worksheet ss:Name="S"><Table>${row("h", true)}${row("a", true)}${row("b", false)}</Table>` +
        `<AutoFilter x:Range="R1C1:R2C1" xmlns="urn:schemas-microsoft-com:office:excel"/></Worksheet>`
    );
    expect([isRowHidden(ws, 1), isRowHidden(ws, 2), isRowHidden(ws, 3)]).toEqual([
      true,
      false,
      false
    ]);
    expect(getAutoFilter(ws)).toBe("A1:A3");
  });
});
