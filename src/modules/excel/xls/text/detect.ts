/**
 * Recognising the two text formats that are routinely saved with an `.xls` name: an HTML table (what web
 * applications and Excel's own "Web Page" export produce) and Excel 2003 XML, "SpreadsheetML".
 *
 * The test is deliberately narrow, because a false positive turns a CSV, a log file or a corrupt binary into an empty
 * workbook instead of an error. It reads at most {@link SNIFF_PREFIX_BYTES}, skips what may precede the first element
 * — a byte order mark, whitespace, comments, an XML declaration, processing instructions, a doctype — and then
 * requires:
 *
 * - **SpreadsheetML**: an `<?mso-application progid="Excel.Sheet"?>` instruction, or a first element named
 *   `Workbook` (any prefix) whose own start tag binds its prefix, or the default namespace, to
 *   `urn:schemas-microsoft-com:office:spreadsheet`.
 * - **HTML**: a first element that is one of the elements such a file starts with — `html`, `head`, `body`, `meta`,
 *   `title`, `style`, `table`, `caption`, `colgroup`, `col`, `thead`, `tbody`, `tfoot`, `tr`, `td`, `th`, `div` —
 *   or an `<!DOCTYPE html>`. A page that opens with a heading or a line of text in markup (`p`, `span`, `font`, `br`,
 *   `h1`–`h6`, `center`, `b`, `i`, …) is HTML when a `<table` follows in the prefix: a report title above its table
 *   is common, and the table is what makes it a workbook rather than any fragment of markup.
 * - After an `<?xml?>` declaration the file is XML, so it is HTML only as XHTML: with an HTML doctype, or with the
 *   XHTML namespace on its first element. `<?xml?><table>` is some other XML vocabulary.
 *
 * - **MHTML** ("Single File Web Page"): MIME headers naming `multipart/related` — read by the HTML reader.
 *
 * Anything else whose first significant byte is not `<` is not claimed, which keeps out CSV, plain text, ZIP (`PK`) and
 * compound files (`D0 CF 11 E0`).
 */

import { asciiView, byteOrderMark, isMhtml, unmarkedUtf16 } from "@excel/xls/text/prefix";
import { isHtmlSpace } from "@utils/html-entities";
import { xmlDecode } from "@utils/xml-encode";
import { isNameChar, isNameStartChar, isS } from "@xml/chars";

/** How much of a file the sniffer looks at — enough for a long licence comment ahead of the first element. */
export const SNIFF_PREFIX_BYTES = 65536;

const HTML_FIRST_ELEMENTS = new Set([
  "html",
  "head",
  "body",
  "meta",
  "title",
  "style",
  "table",
  "caption",
  "colgroup",
  "col",
  "thead",
  "tbody",
  "tfoot",
  "tr",
  "td",
  "th",
  "div"
]);

/** First elements that are HTML when a table follows them. */
const HTML_LEADING_ELEMENTS = new Set([
  "p",
  "span",
  "font",
  "br",
  "hr",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "center",
  "b",
  "i",
  "u",
  "strong",
  "em",
  "small",
  "big",
  "a",
  "img",
  "form",
  "link",
  "script",
  "nobr",
  "pre",
  "section",
  "header"
]);

const SPREADSHEET_NS = "urn:schemas-microsoft-com:office:spreadsheet";
const XHTML_NS = "http://www.w3.org/1999/xhtml";

/** Which text workbook format `bytes` holds, or `undefined` when they are neither. */
export function sniffTextWorkbook(bytes: Uint8Array): "html" | "spreadsheetml" | undefined {
  const text = prefixText(bytes);
  if (isMhtml(text)) {
    return "html";
  }
  let i = 0;
  let sawDoctypeHtml = false;
  let sawMsoApplication = false;
  let sawXmlDeclaration = false;
  for (;;) {
    while (i < text.length && isHtmlSpace(text.charCodeAt(i))) {
      i++;
    }
    if (i >= text.length) {
      return sawDoctypeHtml ? "html" : undefined;
    }
    if (text[i] !== "<") {
      return undefined;
    }
    if (text.startsWith("<!--", i)) {
      const end = text.indexOf("-->", i + 4);
      if (end < 0) {
        return undefined;
      }
      i = end + 3;
      continue;
    }
    if (text.startsWith("<?", i)) {
      const end = text.indexOf("?>", i + 2);
      if (end < 0) {
        return undefined;
      }
      const body = text.slice(i + 2, end);
      if (/^mso-application\b[^]*progid\s*=\s*["']Excel\.Sheet["']/i.test(body)) {
        sawMsoApplication = true;
      } else if (/^xml\b/i.test(body)) {
        sawXmlDeclaration = true;
      }
      i = end + 2;
      continue;
    }
    if (text.startsWith("<!", i)) {
      const end = text.indexOf(">", i + 2);
      if (end < 0) {
        return undefined;
      }
      if (/^<!doctype\s+html\b/i.test(text.slice(i, end + 1))) {
        sawDoctypeHtml = true;
      }
      i = end + 1;
      continue;
    }
    const match = /^<([A-Za-z][\w.-]*:)?([A-Za-z][\w.-]*)(?=[\s/>])/.exec(text.slice(i, i + 64));
    if (!match) {
      return undefined;
    }
    const local = match[2]!;
    const prefix = match[1]?.slice(0, -1);
    // The element's namespace, from its own start tag: the root has no ancestor to inherit one from.
    const namespace = xmlStartTagAttributes(text, i + match[0].length)?.get(
      prefix === undefined ? "xmlns" : `xmlns:${prefix}`
    );
    if (local === "Workbook" && (sawMsoApplication || namespace === SPREADSHEET_NS)) {
      return "spreadsheetml";
    }
    if (sawMsoApplication) {
      return undefined;
    }
    if (sawDoctypeHtml) {
      return "html";
    }
    if (prefix !== undefined) {
      return undefined;
    }
    if (sawXmlDeclaration && namespace !== XHTML_NS) {
      return undefined;
    }
    const name = local.toLowerCase();
    if (HTML_FIRST_ELEMENTS.has(name)) {
      return "html";
    }
    if (HTML_LEADING_ELEMENTS.has(name) && /<table[\s>]/i.test(text.slice(i))) {
      return "html";
    }
    return undefined;
  }
}

/**
 * The attributes of the XML start tag whose name ends at `from`, with references decoded, or `undefined` when the
 * tag is not well-formed or does not end within `text` — so a value is never read out of another attribute's text.
 */
function xmlStartTagAttributes(text: string, from: number): Map<string, string> | undefined {
  const attributes = new Map<string, string>();
  let i = from;
  for (;;) {
    const separated = i < text.length && isS(text.charCodeAt(i));
    while (i < text.length && isS(text.charCodeAt(i))) {
      i++;
    }
    if (text[i] === ">" || text.startsWith("/>", i)) {
      return attributes;
    }
    const first = text.codePointAt(i);
    if (!separated || first === undefined || !isNameStartChar(first)) {
      return undefined;
    }
    const nameStart = i;
    i += first > 0xffff ? 2 : 1;
    for (let c = text.codePointAt(i); c !== undefined && isNameChar(c); c = text.codePointAt(i)) {
      i += c > 0xffff ? 2 : 1;
    }
    const name = text.slice(nameStart, i);
    while (i < text.length && isS(text.charCodeAt(i))) {
      i++;
    }
    if (text[i] !== "=") {
      return undefined;
    }
    i++;
    while (i < text.length && isS(text.charCodeAt(i))) {
      i++;
    }
    const quote = text[i];
    const close = quote === '"' || quote === "'" ? text.indexOf(quote, i + 1) : -1;
    const raw = close < 0 ? "<" : text.slice(i + 1, close);
    if (raw.includes("<") || attributes.has(name)) {
      return undefined;
    }
    attributes.set(name, xmlDecode(raw));
    i = close + 1;
  }
}

/** The prefix as text, enough to read markup: UTF-16 is narrowed, anything else is read byte for byte. */
function prefixText(bytes: Uint8Array): string {
  const bom = byteOrderMark(bytes);
  const utf16 =
    bom === undefined ? unmarkedUtf16(bytes) : bom.encoding === "utf-8" ? undefined : bom.encoding;
  const prefix = bytes.subarray(bom?.length ?? 0, (bom?.length ?? 0) + SNIFF_PREFIX_BYTES);
  if (utf16 === undefined) {
    return asciiView(prefix);
  }
  return new TextDecoder(utf16).decode(prefix.subarray(0, prefix.length & ~1));
}
