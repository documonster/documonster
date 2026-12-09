/**
 * The Korean code pages: Windows-949 (Unified Hangul Code) and Johab (1361, KS X 1001:1998 annex 3).
 *
 * Windows-949 is WHATWG's `euc-kr`, but Node's decoder of that name is EUC-KR proper: it reads neither the Unified
 * Hangul Code extension (8,822 syllables at 8141–C652) nor the two characters KS X 1001:1998 added, the euro sign at
 * A2E6 and the registered sign at A2E7. Those are decoded here, so the page reads the same on every platform; checked
 * against Python's `cp949` over every two-byte code.
 *
 * Johab, the one double-byte page a `.xls` may name that has no WHATWG encoding, needs no table: a Hangul syllable or
 * letter is three five-bit letter indexes in a 16-bit code, and a symbol or Hanja is KS X 1001's row and cell
 * rearranged, which Windows-949 spells directly. Checked against Python's `johab` codec over every two-byte code.
 */

import { getTextDecoder } from "@utils/binary";

/** Johab's initial-consonant codes 2–20 → the 19 initial consonants, in Unicode's order. */
const INITIAL = [-1, -1, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18];
/** Its vowel codes, which skip 8–9, 16–17 and 24–25 → the 21 vowels. */
const MEDIAL = [
  -1, -1, -1, 0, 1, 2, 3, 4, -1, -1, 5, 6, 7, 8, 9, 10, -1, -1, 11, 12, 13, 14, 15, 16, -1, -1, 17,
  18, 19, 20
];
/** Its final-consonant codes, which skip 18 → none (0) and the 27 finals (1–27). */
const FINAL = [
  -1, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, -1, 17, 18, 19, 20, 21, 22, 23, 24,
  25, 26, 27
];

/** The compatibility letters (U+3131…) a lone initial, vowel or final stands for. */
const INITIAL_LETTERS = [
  0x3131, 0x3132, 0x3134, 0x3137, 0x3138, 0x3139, 0x3141, 0x3142, 0x3143, 0x3145, 0x3146, 0x3147,
  0x3148, 0x3149, 0x314a, 0x314b, 0x314c, 0x314d, 0x314e
];
const FINAL_LETTERS = [
  0, 0x3131, 0x3132, 0x3133, 0x3134, 0x3135, 0x3136, 0x3137, 0x3139, 0x313a, 0x313b, 0x313c, 0x313d,
  0x313e, 0x313f, 0x3140, 0x3141, 0x3142, 0x3144, 0x3145, 0x3146, 0x3147, 0x3148, 0x314a, 0x314b,
  0x314c, 0x314d, 0x314e
];

/** KS X 1001:1998's additions, which Windows-949 has and Node's `euc-kr` decoder does not. */
const KSX_1998: ReadonlyMap<number, string> = new Map([
  [0xa2e6, "\u20ac"],
  [0xa2e7, "\u00ae"]
]);

/**
 * The Hangul syllables KS X 1001 has no code for, in Unicode's order: Unified Hangul Code numbers them from 8141 on,
 * which is the extension Node's `euc-kr` decoder does not read. Built on first use, from the 2,350 the decoder does.
 */
let extendedSyllables: number[] | undefined;

function extendedSyllable(ordinal: number): string {
  if (extendedSyllables === undefined) {
    const decoder = getTextDecoder("euc-kr");
    const standard = new Set<number>();
    for (let lead = 0xb0; lead <= 0xc8; lead++) {
      for (let trail = 0xa1; trail <= 0xfe; trail++) {
        standard.add(decoder.decode(Uint8Array.of(lead, trail)).charCodeAt(0));
      }
    }
    extendedSyllables = [];
    for (let code = 0xac00; code <= 0xd7a3; code++) {
      if (!standard.has(code)) {
        extendedSyllables.push(code);
      }
    }
  }
  const code = extendedSyllables[ordinal];
  return code === undefined ? "\ufffd" : String.fromCharCode(code);
}

/**
 * The position of an extension code among the extension's syllables, or `undefined` if it is not one: leads 81–A0
 * take trails 41–5A, 61–7A and 81–FE; leads A1–C6, whose upper trails are KS X 1001's, only those up to A0.
 */
function extensionOrdinal(lead: number, trail: number): number | undefined {
  const column =
    trail >= 0x41 && trail <= 0x5a
      ? trail - 0x41
      : trail >= 0x61 && trail <= 0x7a
        ? trail - 0x61 + 26
        : trail >= 0x81 && trail <= 0xfe
          ? trail - 0x81 + 52
          : -1;
  if (column < 0 || lead < 0x81 || lead > 0xc6) {
    return undefined;
  }
  if (lead <= 0xa0) {
    return (lead - 0x81) * 178 + column;
  }
  return column < 84 ? 32 * 178 + (lead - 0xa1) * 84 + column : undefined;
}

/** The text of `bytes` in Windows-949. */
export function decodeWindows949(bytes: Uint8Array): string {
  const euckr = getTextDecoder("euc-kr");
  let text = "";
  let run = 0;
  for (let index = 0; index < bytes.length; index++) {
    const lead = bytes[index]!;
    if (lead < 0x81 || lead === 0xff || index + 1 >= bytes.length) {
      continue;
    }
    const trail = bytes[index + 1]!;
    const ordinal = extensionOrdinal(lead, trail);
    const added =
      ordinal !== undefined ? extendedSyllable(ordinal) : KSX_1998.get((lead << 8) | trail);
    if (added !== undefined) {
      text += euckr.decode(bytes.subarray(run, index)) + added;
      run = index + 2;
    }
    index++;
  }
  return text + euckr.decode(bytes.subarray(run));
}

/** The text of `bytes` in Johab; a code that is not a character is U+FFFD. */
export function decodeJohab(bytes: Uint8Array): string {
  let text = "";
  for (let index = 0; index < bytes.length; index++) {
    const lead = bytes[index]!;
    if (lead < 0x80) {
      text += String.fromCharCode(lead);
      continue;
    }
    const trail = bytes[index + 1];
    if (trail === undefined) {
      text += "\ufffd";
      continue;
    }
    index++;
    if (lead >= 0x84 && lead <= 0xd3) {
      text += hangul((lead << 8) | trail);
    } else {
      const ksx = symbol(lead, trail);
      text +=
        ksx === undefined
          ? "\ufffd"
          : decodeWindows949(Uint8Array.of(ksx[0] | 0x80, ksx[1] | 0x80));
    }
  }
  return text;
}

function hangul(code: number): string {
  const initial = INITIAL[(code >> 10) & 0x1f] ?? -1;
  const medial = MEDIAL[(code >> 5) & 0x1f] ?? -1;
  const final = FINAL[code & 0x1f] ?? -1;
  const initialFill = ((code >> 10) & 0x1f) === 1;
  const medialFill = ((code >> 5) & 0x1f) === 2;
  if (initial >= 0 && medial >= 0 && final >= 0) {
    return String.fromCharCode(0xac00 + (initial * 21 + medial) * 28 + final);
  }
  // A lone letter: two of the three fields are fills.
  if (initial >= 0 && medialFill && final === 0) {
    return String.fromCharCode(INITIAL_LETTERS[initial]!);
  }
  if (initialFill && medial >= 0 && final === 0) {
    return String.fromCharCode(0x314f + medial);
  }
  if (initialFill && medialFill && final > 0) {
    return String.fromCharCode(FINAL_LETTERS[final]!);
  }
  // All three fills: the code's space, the ideographic one.
  if (initialFill && medialFill && final === 0) {
    return "\u3000";
  }
  return "\ufffd";
}

/** A symbol's or Hanja's KS X 1001 row and cell (each 0x21–0x7E), or `undefined` outside them. */
function symbol(lead: number, trail: number): [number, number] | undefined {
  if (
    lead < 0xd9 ||
    lead === 0xdf ||
    lead > 0xf9 ||
    trail < 0x31 ||
    (trail > 0x7e && trail < 0x91) ||
    trail === 0xff
  ) {
    return undefined;
  }
  const row = lead < 0xe0 ? 2 * (lead - 0xd9) : 2 * lead - 0x197;
  const cell = trail < 0x91 ? trail - 0x31 : trail - 0x43;
  const ksx: [number, number] = [
    row + (cell < 0x5e ? 0 : 1) + 0x21,
    (cell < 0x5e ? cell : cell - 0x5e) + 0x21
  ];
  // KS X 1001's row 4 is the Hangul letters, which Johab codes in its Hangul area instead.
  return ksx[0] === 0x24 && ksx[1] <= 0x53 ? undefined : ksx;
}
