/**
 * A workbook's links to other workbooks in an `.xls`: for each, a `SupBook` naming the file and its sheets, then an
 * `XCT` and its `CRN` records for each sheet the workbook keeps values of ([MS-XLS] 2.4.271, 2.4.351, 2.4.65) — the
 * records Excel 16 writes for a workbook whose formulas read others (`excel-external-links.xls`), which the reader
 * reads back as the same links.
 *
 * A formula into one names it by its ordinal (`[1]Sheet1!A1`); the formula encoder finds the link's supporting-link
 * index and sheets through the `PtgContext` the writer builds from these links, and adds the `ExternSheet` entries it
 * needs.
 */

import type { ExternalLinkModel } from "@excel/core/workbook-model";
import { decodeCell } from "@excel/utils/address";
import { BiffId } from "@excel/xls/biff/record-ids";
import {
  xlUnicodeString,
  xlUnicodeStringNoCch,
  type BiffStreamBuilder
} from "@excel/xls/biff/writer";
import { BIFF8_MAX_COLUMNS, BIFF8_MAX_ROWS } from "@excel/xls/formula/ptg-encode";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** `BErr` codes ([MS-XLS] 2.5.10) of the error values a cached cell may hold. */
const ERROR_CODES: ReadonlyMap<string, number> = new Map([
  ["#NULL!", 0x00],
  ["#DIV/0!", 0x07],
  ["#VALUE!", 0x0f],
  ["#REF!", 0x17],
  ["#NAME?", 0x1d],
  ["#NUM!", 0x24],
  ["#N/A", 0x2a],
  ["#GETTING_DATA", 0x2b]
]);

/** A `SupBook`'s path has a 16-bit count but, like every BIFF8 path, Excel stores at most 255 characters of it. */
const MAX_PATH = 255;

/**
 * A link's relationship target as the path a `SupBook` stores: Excel's encoded `VirtualPath` ([MS-XLS] 2.5.277) — a
 * `\u0001`, then a drive (`\u0001` and its letter, or `@` for a UNC share), a parent directory (`\u0004`) or a
 * separator (`\u0003`) as control characters, the rest literal. The inverse of the reader's `decodeVirtualPath` and of
 * `externalLinkTarget`, which turned the path into the target.
 */
export function virtualPath(target: string): string {
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(target) && !/^file:\/\//i.test(target)) {
    // A URL is a raw part: `\u0005`, its length, the text.
    return `\u0001\u0005${String.fromCharCode(target.length)}${target}`;
  }
  let path = target.replace(/^file:\/\/\/?/i, "");
  try {
    path = decodeURI(path);
  } catch {
    // A target that is not valid percent-encoding is a path as it is.
  }
  path = path.replaceAll("/", "\\");
  let encoded = "\u0001";
  const drive = /^([a-z]):\\/i.exec(path);
  if (drive !== null) {
    encoded += `\u0001${drive[1]!}`;
    path = path.slice(3);
  } else if (path.startsWith("\\\\")) {
    encoded += "\u0001@";
    path = path.slice(2);
  } else if (path.startsWith("\\")) {
    encoded += "\u0002";
    path = path.slice(1);
  }
  const parts = path.split("\\");
  return (
    encoded +
    parts
      .map(part => (part === ".." ? "\u0004" : part))
      .join("\u0003")
      .replaceAll("\u0004\u0003", "\u0004")
  );
}

/** The `SupBook`, `XCT` and `CRN` records of each link, in order; what a link holds that BIFF8 cannot is reported. */
export function writeExternalLinks(
  stream: BiffStreamBuilder,
  links: readonly ExternalLinkModel[],
  lose: (item: string) => void
): void {
  for (const link of links) {
    const path = virtualPath(link.target);
    if (path.length > MAX_PATH) {
      lose(`external workbook link [${link.index}] (its path is longer than an .xls holds)`);
    }
    stream.appendContinued(
      BiffId.SupBook,
      concatUint8Arrays([
        new BinaryWriter()
          .writeUint16(link.sheetNames.length)
          .writeUint16(Math.min(path.length, MAX_PATH))
          .toUint8Array(),
        xlUnicodeStringNoCch(path.slice(0, MAX_PATH)),
        ...link.sheetNames.map(name => xlUnicodeString(name))
      ])
    );
    link.sheetNames.forEach((sheet, index) => {
      const cells = Object.entries(link.cachedValues?.[sheet] ?? {});
      const records: Uint8Array[] = [];
      for (const [address, value] of cells) {
        const { r, c } = decodeCell(address);
        if (r >= BIFF8_MAX_ROWS || c >= BIFF8_MAX_COLUMNS) {
          lose(
            `external workbook link [${link.index}]: ${sheet}!${address} (beyond the edge of an .xls sheet)`
          );
          continue;
        }
        records.push(crn(r, c, value));
      }
      if (records.length === 0) {
        return;
      }
      stream.append(
        BiffId.XCT,
        new BinaryWriter().writeUint16(records.length).writeUint16(index).toUint8Array()
      );
      for (const record of records) {
        stream.append(BiffId.CRN, record);
      }
    });
  }
}

/** One cached cell as a `CRN`: its column twice, its row, and the value as a `SerAr` ([MS-XLS] 2.5.192). */
function crn(row: number, column: number, value: string | number | boolean | null): Uint8Array {
  const head = new BinaryWriter().writeUint8(column).writeUint8(column).writeUint16(row);
  if (typeof value === "number") {
    head.writeUint8(0x01).writeFloat64(value);
  } else if (typeof value === "boolean") {
    head
      .writeUint8(0x04)
      .writeUint8(value ? 1 : 0)
      .writeZeros(7);
  } else if (typeof value === "string" && ERROR_CODES.has(value)) {
    // An error value: the model keeps it as its literal, as the XLSX reader reads `t="e"`.
    head.writeUint8(0x10).writeUint8(ERROR_CODES.get(value)!).writeZeros(7);
  } else if (typeof value === "string") {
    return concatUint8Arrays([head.writeUint8(0x02).toUint8Array(), xlUnicodeString(value)]);
  } else {
    head.writeUint8(0x00).writeZeros(8);
  }
  return head.toUint8Array();
}
