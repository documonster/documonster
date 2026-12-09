/**
 * An XLSB external link part (`xl/externalLinks/externalLink{N}.bin`, MS-XLSB 2.1.7.20): the workbook it links to, by a
 * relationship of the part's own; that workbook's sheet names; and the values kept of its cells, a table a sheet.
 *
 * ```
 * BrtBeginSupBook (sbt 0: an external workbook; the relationship id; no name)
 * BrtSupTabs (the sheet names)
 * per sheet with cached cells:
 *   BrtExternTableStart (the sheet's index, flags)
 *   per row: BrtExternRowHdr (the row), then a BrtExternCell* per cell (its column and value)
 *   BrtExternTableEnd
 * BrtEndSupBook
 * ```
 *
 * The layout is Excel 16's, read off the parts it writes when it saves a workbook whose formulas read others as XLSB.
 */

import type { ExternalLinkCachedSheet } from "@excel/core/workbook-model";
import { decodeCell, encodeCell } from "@excel/utils/address";
import {
  encodeBiffRecords,
  encodeWideString,
  iterateInterpretableRecords,
  readWideString,
  XlsbReader
} from "@excel/xlsb/binary";
import { errorCodeOf, errorTextOf } from "@excel/xlsb/error-values";
import { recordSpec, requireRecordSpec } from "@excel/xlsb/spec/records";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** What an external link part says. */
export interface XlsbExternalLinkPart {
  /** The part's relationship that names the linked workbook. */
  readonly relationshipId?: string;
  readonly sheetNames: readonly string[];
  /** Cached cells by sheet name, then by address. */
  readonly cachedValues: Record<string, ExternalLinkCachedSheet>;
}

/** Read an external link part. */
export function readExternalLinkPart(bytes: Uint8Array, part: string): XlsbExternalLinkPart {
  let relationshipId: string | undefined;
  let sheetNames: string[] = [];
  const cachedValues: Record<string, ExternalLinkCachedSheet> = {};
  let sheet: ExternalLinkCachedSheet | undefined;
  let row = 0;
  for (const record of iterateInterpretableRecords(bytes, part)) {
    const name = recordSpec(record.id)?.name;
    const reader = new XlsbReader(record.payload, 0, part);
    try {
      switch (name) {
        case "BrtBeginSupBook":
          // `sbt` 0 is an external workbook, named by the relationship id that follows.
          if (reader.readUint16() === 0) {
            relationshipId = readWideString(reader, part);
          }
          break;
        case "BrtSupTabs": {
          const count = reader.readUint32();
          sheetNames = [];
          for (let index = 0; index < count && reader.remaining > 0; index++) {
            sheetNames.push(readWideString(reader, part));
          }
          break;
        }
        case "BrtExternTableStart": {
          const title = sheetNames[reader.readUint32()];
          sheet = title === undefined ? undefined : (cachedValues[title] ??= {});
          break;
        }
        case "BrtExternTableEnd":
          sheet = undefined;
          break;
        case "BrtExternRowHdr":
          row = reader.readUint32();
          break;
        case "BrtExternCellReal":
        case "BrtExternCellBool":
        case "BrtExternCellError":
        case "BrtExternCellString":
        case "BrtExternCellBlank": {
          if (sheet === undefined) {
            break;
          }
          const address = encodeCell({ r: row, c: reader.readUint32() });
          sheet[address] =
            name === "BrtExternCellReal"
              ? reader.readFloat64()
              : name === "BrtExternCellBool"
                ? reader.readUint8() !== 0
                : name === "BrtExternCellError"
                  ? (errorTextOf(reader.readUint8()) ?? "#N/A")
                  : name === "BrtExternCellString"
                    ? readWideString(reader, part)
                    : null;
          break;
        }
        default:
          break;
      }
    } catch {
      // A damaged record leaves what was read before it.
    }
  }
  return { ...(relationshipId === undefined ? {} : { relationshipId }), sheetNames, cachedValues };
}

/** An external link part for a link with `sheetNames` and `cachedValues`, its workbook named by `relationshipId`. */
export function encodeExternalLinkPart(
  relationshipId: string,
  sheetNames: readonly string[],
  cachedValues: Readonly<Record<string, ExternalLinkCachedSheet>> | undefined
): Uint8Array {
  const record = (name: string, payload?: Uint8Array): { id: number; payload?: Uint8Array } => ({
    id: requireRecordSpec(name).id,
    ...(payload === undefined ? {} : { payload })
  });
  const records = [
    record(
      "BrtBeginSupBook",
      concatUint8Arrays([
        new BinaryWriter().writeUint16(0).toUint8Array(),
        encodeWideString(relationshipId),
        // No name: an external workbook's `BrtBeginSupBook` carries a null second string.
        new BinaryWriter().writeUint32(0xffffffff).toUint8Array()
      ])
    ),
    record(
      "BrtSupTabs",
      concatUint8Arrays([
        new BinaryWriter().writeUint32(sheetNames.length).toUint8Array(),
        ...sheetNames.map(name => encodeWideString(name))
      ])
    )
  ];
  sheetNames.forEach((sheetName, index) => {
    const cells = Object.entries(cachedValues?.[sheetName] ?? {}).map(([address, value]) => ({
      ...decodeCell(address),
      value
    }));
    if (cells.length === 0) {
      return;
    }
    cells.sort((left, right) => left.r - right.r || left.c - right.c);
    records.push(
      record(
        "BrtExternTableStart",
        new BinaryWriter().writeUint32(index).writeUint8(0).toUint8Array()
      )
    );
    let row = -1;
    for (const cell of cells) {
      if (cell.r !== row) {
        row = cell.r;
        records.push(record("BrtExternRowHdr", new BinaryWriter().writeUint32(row).toUint8Array()));
      }
      const column = new BinaryWriter().writeUint32(cell.c);
      const value = cell.value;
      if (typeof value === "number") {
        records.push(record("BrtExternCellReal", column.writeFloat64(value).toUint8Array()));
      } else if (typeof value === "boolean") {
        records.push(record("BrtExternCellBool", column.writeUint8(value ? 1 : 0).toUint8Array()));
      } else if (
        typeof value === "string" &&
        errorCodeOf(value) !== undefined &&
        value.startsWith("#")
      ) {
        // An error value: the model keeps it as its literal, as the XLSX reader reads `t="e"`.
        records.push(
          record("BrtExternCellError", column.writeUint8(errorCodeOf(value)!).toUint8Array())
        );
      } else if (typeof value === "string") {
        records.push(
          record(
            "BrtExternCellString",
            concatUint8Arrays([column.toUint8Array(), encodeWideString(value)])
          )
        );
      } else {
        records.push(record("BrtExternCellBlank", column.toUint8Array()));
      }
    }
    records.push(record("BrtExternTableEnd"));
  });
  records.push(record("BrtEndSupBook"));
  return encodeBiffRecords(records);
}
