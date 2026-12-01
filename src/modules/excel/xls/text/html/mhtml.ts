/**
 * MHTML ([RFC 2557]): the "Single File Web Page" Excel saves a workbook as — a MIME `multipart/related` message whose
 * first part is a frameset page naming one HTML part per sheet, with the stylesheet and the tab strip as further parts.
 * Files of this kind are routinely given an `.xls` name.
 *
 * This reads the message into its parts, each body decoded from its transfer encoding into bytes; which charset the
 * bytes are in is the HTML reader's question, answered as it answers it for a plain page.
 */

import { asciiView, mimeHeaderEnd } from "@excel/xls/text/prefix";
import { decodeBase64 } from "@utils/base64";

/** One part of the message. */
export interface MhtmlPart {
  /** `Content-Location`, as written: an absolute URL or a name relative to the first part. */
  readonly location?: string;
  readonly contentType: string;
  readonly body: Uint8Array;
}

/** The message's parts, in order; `undefined` when `bytes` is not a multipart MIME message with a boundary. */
export function readMhtml(bytes: Uint8Array): MhtmlPart[] | undefined {
  const text = asciiView(bytes);
  const end = mimeHeaderEnd(text);
  const headers = parseHeaders(text.slice(0, end));
  const boundary = /boundary\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(
    headers.get("content-type") ?? ""
  );
  if (boundary === null) {
    return undefined;
  }
  const delimiter = `--${boundary[1] ?? boundary[2]}`;
  const parts: MhtmlPart[] = [];
  const pieces = text.slice(end).split(delimiter);
  // What precedes the first delimiter is the preamble; a piece starting `--` is the close delimiter's epilogue.
  for (const piece of pieces.slice(1)) {
    if (piece.startsWith("--")) {
      break;
    }
    const body = piece.replace(/^[ \t]*\r?\n/, "");
    const split = mimeHeaderEnd(body);
    const partHeaders = parseHeaders(body.slice(0, split));
    const content = body.slice(split).replace(/\r?\n$/, "");
    const encoding = (partHeaders.get("content-transfer-encoding") ?? "").trim().toLowerCase();
    const location = partHeaders.get("content-location")?.trim();
    parts.push({
      ...(location === undefined ? {} : { location }),
      contentType: (partHeaders.get("content-type") ?? "text/plain").trim(),
      body:
        encoding === "quoted-printable"
          ? decodeQuotedPrintable(content)
          : encoding === "base64"
            ? (decodeBase64(content.replace(/\s+/g, "")) ?? new Uint8Array(0))
            : bytesOf(content)
    });
  }
  return parts;
}

/** The part a link in `from` names, resolved against `from`'s location as a browser would. */
export function findPart(
  parts: readonly MhtmlPart[],
  from: MhtmlPart,
  href: string
): MhtmlPart | undefined {
  const target = resolveLocation(from.location, href);
  return parts.find(part => part.location !== undefined && sameLocation(part.location, target));
}

function resolveLocation(base: string | undefined, href: string): string {
  if (/^[a-z][a-z0-9+.-]*:/i.test(href) || base === undefined) {
    return href;
  }
  const slash = base.lastIndexOf("/");
  return slash < 0 ? href : base.slice(0, slash + 1) + href;
}

function sameLocation(a: string, b: string): boolean {
  const normal = (value: string): string => {
    try {
      return decodeURI(value).replaceAll("\\", "/").toLowerCase();
    } catch {
      return value.replaceAll("\\", "/").toLowerCase();
    }
  };
  return normal(a) === normal(b);
}

/** Header fields by lower-cased name, folded continuation lines joined. */
function parseHeaders(block: string): Map<string, string> {
  const headers = new Map<string, string>();
  for (const line of block.replace(/\r?\n[ \t]+/g, " ").split(/\r?\n/)) {
    const colon = line.indexOf(":");
    if (colon > 0) {
      headers.set(line.slice(0, colon).trim().toLowerCase(), line.slice(colon + 1).trim());
    }
  }
  return headers;
}

function bytesOf(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length);
  for (let index = 0; index < text.length; index++) {
    bytes[index] = text.charCodeAt(index) & 0xff;
  }
  return bytes;
}

function decodeQuotedPrintable(text: string): Uint8Array {
  const out: number[] = [];
  const body = text.replace(/=\r?\n/g, "");
  for (let index = 0; index < body.length; index++) {
    const code = body.charCodeAt(index);
    if (code === 0x3d && /^[0-9A-Fa-f]{2}$/.test(body.slice(index + 1, index + 3))) {
      out.push(parseInt(body.slice(index + 1, index + 3), 16));
      index += 2;
    } else {
      out.push(code & 0xff);
    }
  }
  return Uint8Array.from(out);
}
