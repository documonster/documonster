/**
 * The `Hyperlink Object` ([MS-OSHARED] 2.3.7.1), read: what an `HLink` record carries after its range, and what a
 * picture's `pihlShape` property carries after the CLSID.
 */

import { FILE_MONIKER, HyperlinkFlag, URL_MONIKER } from "@excel/xls/biff/hyperlink";
import type { BiffCursor } from "@excel/xls/biff/reader";
import { uint8ArrayEquals } from "@utils/binary";

/** Trailing NUL terminators, which a hyperlink's strings and paths carry. */
// oxlint-disable-next-line no-control-regex -- the terminator is the character being matched.
const TRAILING_NULS = /\u0000+$/;

/** A link's destination: the moniker's URL or path, the location string, the display string. */
export interface XlsHyperlinkObject {
  readonly target?: string;
  readonly location?: string;
  readonly display?: string;
}

/**
 * A `Hyperlink Object` after its CLSID ([MS-OSHARED] 2.3.7.1) — what an `HLink` carries after its range, and a
 * picture's `pihlShape` property after the CLSID: the moniker's URL or path, the location string, the display.
 */
export function readHyperlinkObject(cursor: BiffCursor): XlsHyperlinkObject | undefined {
  cursor.u32();
  const flags = cursor.u32();
  const hyperlinkString = (): string => {
    const length = cursor.u32();
    const text = cursor.chars(length, true);
    return text.replace(TRAILING_NULS, "");
  };
  let display: string | undefined;
  if ((flags & HyperlinkFlag.HasDisplayName) !== 0) {
    display = hyperlinkString();
  }
  if ((flags & HyperlinkFlag.HasFrameName) !== 0) {
    hyperlinkString();
  }
  let target: string | undefined;
  if ((flags & HyperlinkFlag.HasMoniker) !== 0) {
    if ((flags & HyperlinkFlag.MonikerSavedAsStr) !== 0) {
      target = hyperlinkString();
    } else {
      const clsid = cursor.bytes(16);
      if (uint8ArrayEquals(clsid, URL_MONIKER)) {
        const size = cursor.u32();
        const bytes = cursor.bytes(size);
        let text = "";
        for (let index = 0; index + 1 < bytes.length; index += 2) {
          const code = bytes[index] | (bytes[index + 1] << 8);
          if (code === 0) {
            break;
          }
          text += String.fromCharCode(code);
        }
        target = text;
      } else if (uint8ArrayEquals(clsid, FILE_MONIKER)) {
        const up = cursor.u16();
        const ansiLength = cursor.u32();
        const ansi = cursor.bytes(ansiLength);
        cursor.skip(24);
        const unicodeSize = cursor.u32();
        let path: string;
        if (unicodeSize > 0) {
          const byteCount = cursor.u32();
          cursor.u16();
          path = cursor.chars(byteCount / 2, true);
        } else {
          path = String.fromCharCode(...ansi).replace(TRAILING_NULS, "");
        }
        // The moniker keeps only the `..` count; the separator follows the rest of the path, so a Windows
        // `..\rel\doc.xls` comes back as written rather than as `../rel\doc.xls`.
        target = `${(path.includes("\\") && !path.includes("/") ? "..\\" : "../").repeat(up)}${path}`;
      } else {
        return undefined;
      }
    }
  }
  let location: string | undefined;
  if ((flags & HyperlinkFlag.HasLocationStr) !== 0) {
    location = hyperlinkString();
  }
  if (target === "") {
    target = undefined;
  }
  if (location === "") {
    location = undefined;
  }
  if (target === undefined && location === undefined) {
    return undefined;
  }
  return {
    ...(target === undefined ? {} : { target }),
    ...(location === undefined ? {} : { location }),
    ...(display === undefined ? {} : { display })
  };
}
