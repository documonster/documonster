import { unpackZipSync } from "@archive/zip-one-shot";
import { iterateBiffRecords } from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";

/** `FrtHeader` ([MS-XLS] 2.5.135): the twelve bytes a future record starts with. */
const FRT_HEADER_LENGTH = 12;

/**
 * An `.xls` Workbook stream as a writer wrote it, record by record, without what depends on the runtime's DEFLATE.
 *
 * A `Theme` record carries the theme as a ZIP package, and its compressed bytes are the runtime's: Bun's zlib and
 * Node's deflate the same text differently. So the package is compared by its entries, inflated — as the XLSX and XLSB
 * comparisons compare a package's parts — and the stream positions its compressed length moves are left out:
 * `BoundSheet8.lbPlyPos`, and an `Index`'s `ibXF` and `rgibRw`. Every other byte is compared as written.
 */
export function xlsStreamContent(stream: Uint8Array): string[] {
  const hex = (bytes: Uint8Array): string =>
    Array.from(bytes, byte => byte.toString(16).padStart(2, "0")).join("");
  const lines: string[] = [];
  let theme: Uint8Array[] | undefined;
  const flushTheme = (): void => {
    if (theme === undefined) {
      return;
    }
    const data = new Uint8Array(theme.reduce((total, part) => total + part.length, 0));
    let at = 0;
    for (const part of theme) {
      data.set(part, at);
      at += part.length;
    }
    const version = hex(data.subarray(0, 4));
    const entries = [...unpackZipSync(data.subarray(4))].map(
      ([path, entry]) => `${path}=${hex(entry.data)}`
    );
    lines.push(`Theme ${version} ${entries.join(" ")}`);
    theme = undefined;
  };
  for (const record of iterateBiffRecords(stream, "Workbook")) {
    const payload = new Uint8Array(record.fragments.flatMap(fragment => [...fragment]));
    if (record.id === BiffId.Theme) {
      flushTheme();
      theme = [payload.subarray(FRT_HEADER_LENGTH)];
      continue;
    }
    if (record.id === BiffId.ContinueFrt && theme !== undefined) {
      theme.push(payload.subarray(FRT_HEADER_LENGTH));
      continue;
    }
    flushTheme();
    if (record.id === BiffId.BoundSheet8) {
      // `lbPlyPos`: where the sheet's substream starts.
      payload.fill(0, 0, 4);
    } else if (record.id === BiffId.Index) {
      // `ibXF` and `rgibRw`: positions of the sheet's `DefColWidth` and `DBCell` records.
      payload.fill(0, 12);
    }
    lines.push(`${record.id.toString(16)} ${hex(payload)}`);
  }
  flushTheme();
  return lines;
}
