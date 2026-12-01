/**
 * Recognising a legacy `.xls` workbook — BIFF8 (or BIFF5) records in an OLE compound file ([MS-CFB]) — without
 * reading its streams.
 *
 * Kept apart from the reader, as `xlsb/detect.ts` is, so that deciding which reader to load costs a directory walk
 * and nothing more: the header, the FAT and the directory, read by the compound-file reader's own
 * `readCfbDirectory` with its bounds and cycle checks. No stream is assembled.
 */

import { readCfbDirectory, rootStreamNames } from "@archive/cfb/directory";
import { isCfb } from "@archive/cfb/signature";

/**
 * Whether `bytes` are a legacy Excel workbook: a compound file whose root holds a `Workbook` stream (BIFF8) or a
 * `Book` stream (BIFF5), and which is not an encrypted OOXML package — that is a compound file too, holding
 * `EncryptionInfo` and `EncryptedPackage` at its root, and its package is an XLSX or XLSB.
 *
 * Never throws: a damaged container is "not recognised", and the reader that is then chosen reports it.
 */
export function isXlsWorkbook(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) {
    return false;
  }
  let names: Set<string>;
  try {
    names = rootStreamNames(readCfbDirectory(bytes));
  } catch {
    return false;
  }
  if (names.has("encryptioninfo") && names.has("encryptedpackage")) {
    return false;
  }
  return names.has("workbook") || names.has("book");
}
