/**
 * The code pages a `.xls` names, each decoded as Windows decodes it.
 *
 * Two places in a `.xls` store text as 8-bit bytes in a code page the file names: a property set's `VT_LPSTR` values
 * (`\u0005SummaryInformation`, whose code page is its property 1) and every string of a BIFF5 workbook (its `CodePage`
 * record). BIFF8 strings are UTF-16 and need none of this.
 *
 * A page with a WHATWG encoding is read with `TextDecoder`, corrected where the platform's decoder reads a code
 * otherwise than the Windows page does: Shift_JIS's control bytes and the bytes Windows-932 adds, the ETEN extensions of
 * Windows-950, the Unified Hangul Code of Windows-949. The DOS pages and four Mac ones, which have no WHATWG encoding,
 * are read through tables (`code-page-tables.ts`), and Johab through its arithmetic (`korean.ts`). Each was checked
 * against Python's codec for the page over every code. A code page this reader does not know is read as
 * Windows-1252 and said to be: guessing a closer encoding would only move the damage.
 */

import {
  LOWER_HALF_CHANGES,
  SINGLE_BYTE_PAGES,
  WINDOWS_950_CHANGES
} from "@excel/xls/biff/code-page-tables";
import { decodeJohab, decodeWindows949 } from "@excel/xls/biff/korean";
import { getTextDecoder } from "@utils/binary";

const CODE_PAGE_LABELS: ReadonlyMap<number, string> = new Map([
  // US-ASCII, a subset of Windows-1252.
  [367, "windows-1252"],
  [866, "ibm866"],
  [874, "windows-874"],
  [936, "gbk"],
  [1200, "utf-16le"],
  [1250, "windows-1250"],
  [1251, "windows-1251"],
  [1252, "windows-1252"],
  [1253, "windows-1253"],
  [1254, "windows-1254"],
  [1255, "windows-1255"],
  [1256, "windows-1256"],
  [1257, "windows-1257"],
  [1258, "windows-1258"],
  [10000, "macintosh"],
  [10007, "x-mac-cyrillic"],
  [20866, "koi8-r"],
  [21866, "koi8-u"],
  [65001, "utf-8"],
  // BIFF's own numbers for the two pages it predates Windows code pages for ([MS-XLS] 2.4.52, `cv`).
  [0x8000, "macintosh"],
  [0x8001, "windows-1252"]
]);

/** The encoding text in an unknown or undecodable code page is read in. */
export const FALLBACK_ENCODING = "windows-1252";

/** Text in one code page, decoded. */
export interface CodePageText {
  /** The code page the file named. */
  readonly codePage: number;
  /** The encoding the text is decoded with — {@link FALLBACK_ENCODING} when the code page has none. */
  readonly encoding: string;
  /** Whether `encoding` is the code page's own, rather than the fallback. */
  readonly exact: boolean;
  decode(bytes: Uint8Array): string;
}

type Decode = (bytes: Uint8Array) => string;

/** A page's decoder and the name it is reported by, or `undefined` for a page this reader does not know. */
function pageDecoder(codePage: number): { encoding: string; decode: Decode } | undefined {
  switch (codePage) {
    case 932:
      return { encoding: "windows-932", decode: decodeWindows932 };
    case 949:
      return { encoding: "windows-949", decode: decodeWindows949 };
    case 950:
      return { encoding: "windows-950", decode: decodeWindows950 };
    case 1361:
      return { encoding: "johab", decode: decodeJohab };
    default:
      break;
  }
  const table = SINGLE_BYTE_PAGES.get(codePage);
  if (table !== undefined) {
    const lower = LOWER_HALF_CHANGES.get(codePage);
    return {
      encoding: `cp${codePage}`,
      decode: bytes => {
        let text = "";
        for (const byte of bytes) {
          text +=
            byte < 0x80 ? (lower?.get(byte) ?? String.fromCharCode(byte)) : table[byte - 0x80];
        }
        return text;
      }
    };
  }
  const label = CODE_PAGE_LABELS.get(codePage);
  if (label === undefined) {
    return undefined;
  }
  let decoder: TextDecoder;
  try {
    decoder = getTextDecoder(label);
  } catch {
    // The runtime was built without the encoding.
    return undefined;
  }
  return { encoding: label, decode: bytes => decoder.decode(bytes) };
}

/**
 * How text in `codePage` is decoded. A code page this reader does not know, or whose `TextDecoder` the runtime was
 * built without, is decoded as {@link FALLBACK_ENCODING}, with `exact` false.
 */
export function codePageText(codePage: number): CodePageText {
  const own = pageDecoder(codePage);
  if (own !== undefined) {
    return { codePage, encoding: own.encoding, exact: true, decode: own.decode };
  }
  const fallback = getTextDecoder(FALLBACK_ENCODING);
  return {
    codePage,
    encoding: FALLBACK_ENCODING,
    exact: false,
    decode: bytes => fallback.decode(bytes)
  };
}

/**
 * Text in a double-byte page through `decoder`, with the codes `own` gives a character of its own taken from it
 * instead. `isLead` says which bytes start a two-byte code.
 */
function decodeCorrected(
  bytes: Uint8Array,
  decoder: TextDecoder,
  isLead: (byte: number) => boolean,
  own: (code: number) => string | undefined
): string {
  let text = "";
  let run = 0;
  for (let index = 0; index < bytes.length; index++) {
    const lead = bytes[index]!;
    const pair = isLead(lead) && index + 1 < bytes.length;
    const code = pair ? (lead << 8) | bytes[index + 1]! : lead;
    const character = own(pair ? code : lead | 0x10000);
    if (character !== undefined) {
      text += decoder.decode(bytes.subarray(run, index)) + character;
      run = index + (pair ? 2 : 1);
    }
    if (pair) {
      index++;
    }
  }
  return text + decoder.decode(bytes.subarray(run));
}

/**
 * Windows-932's single bytes the `shift_jis` decoder reads otherwise: the controls 1A, 1C and 7F, which Node's decoder
 * rotates, and the four bytes Windows maps to characters of its own (80 to U+0080, A0 and FD–FF into the private use
 * area). Keyed by `0x10000 | byte`.
 */
const WINDOWS_932_SINGLE: ReadonlyMap<number, string> = new Map([
  [0x1001a, "\u001a"],
  [0x1001c, "\u001c"],
  [0x1007f, "\u007f"],
  [0x10080, "\u0080"],
  [0x100a0, "\uf8f0"],
  [0x100fd, "\uf8f1"],
  [0x100fe, "\uf8f2"],
  [0x100ff, "\uf8f3"]
]);

function decodeWindows932(bytes: Uint8Array): string {
  return decodeCorrected(
    bytes,
    getTextDecoder("shift_jis"),
    byte => (byte >= 0x81 && byte <= 0x9f) || (byte >= 0xe0 && byte <= 0xfc),
    code => WINDOWS_932_SINGLE.get(code)
  );
}

let windows950: ReadonlyMap<number, string> | undefined;

function decodeWindows950(bytes: Uint8Array): string {
  if (windows950 === undefined) {
    const built = new Map<number, string>();
    for (const [code, character, length] of WINDOWS_950_CHANGES) {
      for (let offset = 0; offset < length; offset++) {
        built.set(code + offset, String.fromCharCode(character + offset));
      }
    }
    windows950 = built;
  }
  const changes = windows950;
  return decodeCorrected(
    bytes,
    getTextDecoder("big5"),
    byte => byte >= 0x81 && byte <= 0xfe,
    code => changes.get(code)
  );
}

/** Each code page's characters back to its bytes, built on first use from its decoder. */
const encodeTables = new Map<number, ReadonlyMap<string, readonly number[]>>();

function encodeTable(codePage: number, decode: Decode): ReadonlyMap<string, readonly number[]> {
  let table = encodeTables.get(codePage);
  if (table === undefined) {
    const built = new Map<string, readonly number[]>();
    const add = (bytes: number[]): boolean => {
      const text = decode(Uint8Array.from(bytes));
      if (text.length !== 1 || text === "\ufffd") {
        return false;
      }
      if (!built.has(text)) {
        built.set(text, bytes);
      }
      return true;
    };
    for (let lead = 0; lead < 256; lead++) {
      // A byte that is no character alone leads a double-byte one in the CJK pages.
      if (!add([lead]) && lead >= 0x81) {
        for (let trail = 0x40; trail < 0xff; trail++) {
          add([lead, trail]);
        }
      }
    }
    table = built;
    encodeTables.set(codePage, table);
  }
  return table;
}

/** Every code page {@link codePageText} decodes on its own, but UTF-8 and UTF-16. */
function knownCodePages(): number[] {
  return [
    ...new Set([...CODE_PAGE_LABELS.keys(), ...SINGLE_BYTE_PAGES.keys(), 932, 949, 950, 1361])
  ].filter(codePage => codePage !== 1200 && codePage !== 65001);
}

/**
 * `text` in each code page this module decodes that can represent all of it, as bytes; one entry per distinct result.
 * Used where a file keeps a digest of text it encoded in a code page it does not say before the digest is checked.
 */
export function encodingsOf(text: string): number[][] {
  const seen = new Set<string>();
  const result: number[][] = [];
  for (const codePage of knownCodePages()) {
    const page = pageDecoder(codePage);
    if (page === undefined) {
      continue;
    }
    const table = encodeTable(codePage, page.decode);
    const bytes: number[] = [];
    let encodable = true;
    for (const character of text) {
      const encoded = table.get(character);
      if (encoded === undefined) {
        encodable = false;
        break;
      }
      bytes.push(...encoded);
    }
    const key = bytes.join(",");
    if (encodable && !seen.has(key)) {
      seen.add(key);
      result.push(bytes);
    }
  }
  return result;
}
