/**
 * The two OLE property-set streams an `.xls` carries its document properties in ([MS-OLEPS] 2.21):
 * `\u0005SummaryInformation` (title, subject, author, keywords, comments, last author, created, saved) and
 * `\u0005DocumentSummaryInformation` (category, manager, company).
 *
 * Strings are written as Excel for Windows writes them: code page 1252 declared, each string a `VT_LPSTR` in it. A
 * string 1252 cannot represent is a `VT_LPWSTR` (UTF-16LE whatever the code page), which Excel reads on both
 * platforms. Code page 1200 with `VT_LPSTR` strings — legal, and what this wrote first — is read as garbage by Excel
 * for Mac.
 */
import type { WorkbookModel } from "@excel/core/workbook-model";
import { guidBytes } from "@excel/xls/biff/guid";
import {
  dateToFileTime,
  DOCUMENT_SUMMARY_FIELDS,
  DOCUMENT_SUMMARY_FMTID,
  FILETIME_EPOCH_OFFSET,
  isDateField,
  LAST_FILETIME,
  PID_CODEPAGE,
  PIDSI_APPNAME,
  SUMMARY_FIELDS,
  SUMMARY_FMTID,
  VT_FILETIME,
  VT_I2,
  VT_LPSTR,
  VT_LPWSTR,
  type XlsDocumentProperties
} from "@excel/xls/biff/property-set";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** Windows Latin 1, the code page Excel for Windows declares and writes its `VT_LPSTR` strings in. */
const CODE_PAGE_1252 = 1252;

/** Unicode → windows-1252 byte, for the 27 characters 0x80–0x9F maps elsewhere than Latin 1. */
let windows1252: Map<number, number> | undefined;

/** `text` in windows-1252, or `undefined` when a character has no byte there. */
function encode1252(text: string): Uint8Array | undefined {
  if (windows1252 === undefined) {
    windows1252 = new Map();
    const decoder = new TextDecoder("windows-1252");
    for (let byte = 0x80; byte < 0xa0; byte++) {
      const char = decoder.decode(Uint8Array.of(byte));
      if (char !== "\ufffd") {
        windows1252.set(char.charCodeAt(0), byte);
      }
    }
  }
  const bytes = new Uint8Array(text.length);
  for (let index = 0; index < text.length; index++) {
    const code = text.charCodeAt(index);
    const byte = code < 0x80 || (code >= 0xa0 && code <= 0xff) ? code : windows1252.get(code);
    if (byte === undefined) {
      return undefined;
    }
    bytes[index] = byte;
  }
  return bytes;
}

type PropertyValue =
  | { readonly type: typeof VT_I2; readonly value: number }
  | { readonly type: typeof VT_LPSTR; readonly value: string }
  | { readonly type: typeof VT_FILETIME; readonly value: Date };

/** The streams to add to the compound file; `lose` hears of a property a `FILETIME` cannot hold. */
export function propertySetStreams(
  model: WorkbookModel,
  lose: (what: string) => void
): readonly { readonly name: string; readonly data: Uint8Array }[] {
  const text = (value: string | undefined): string | undefined =>
    typeof value === "string" && value !== "" ? value : undefined;
  const date = (value: Date | undefined, name: string): Date | undefined => {
    if (!(value instanceof Date) || !Number.isFinite(value.getTime())) {
      return undefined;
    }
    // A `FILETIME` counts 100-ns ticks from 1601-01-01 in a signed 64-bit value.
    if (value.getTime() < -FILETIME_EPOCH_OFFSET || value.getTime() > LAST_FILETIME) {
      lose(
        `document property ${name} (${value.toISOString()}), outside the 1601–30828 a property date holds`
      );
      return undefined;
    }
    return value;
  };
  const properties = (
    fields: ReadonlyMap<number, keyof XlsDocumentProperties>
  ): (readonly [number, string | Date | undefined, number])[] =>
    [...fields].map(([id, field]) =>
      isDateField(field)
        ? [id, date(model[field], field), VT_FILETIME]
        : [id, text(model[field]), VT_LPSTR]
    );
  const summary = defined([
    ...properties(SUMMARY_FIELDS),
    [PIDSI_APPNAME, "documonster", VT_LPSTR]
  ]);
  const documentSummary = defined(properties(DOCUMENT_SUMMARY_FIELDS));
  return [
    { name: "\u0005SummaryInformation", data: propertySet(SUMMARY_FMTID, summary) },
    ...(documentSummary.length === 0
      ? []
      : [
          {
            name: "\u0005DocumentSummaryInformation",
            data: propertySet(DOCUMENT_SUMMARY_FMTID, documentSummary)
          }
        ])
  ];
}

function defined(
  entries: readonly (readonly [number, string | Date | undefined, number])[]
): readonly (readonly [number, PropertyValue])[] {
  const found: (readonly [number, PropertyValue])[] = [];
  for (const [id, value, type] of entries) {
    if (value !== undefined) {
      found.push([id, { type, value } as PropertyValue]);
    }
  }
  return found;
}

/** A property-set stream holding one property set — the header, then the set with its code-page property. */
function propertySet(
  fmtid: string,
  properties: readonly (readonly [number, PropertyValue])[]
): Uint8Array {
  const all: (readonly [number, PropertyValue])[] = [
    [PID_CODEPAGE, { type: VT_I2, value: CODE_PAGE_1252 }],
    ...properties
  ];
  const values = all.map(([, value]) => encodeValue(value));
  const tableSize = 8 + all.length * 8;
  const table = new BinaryWriter();
  let offset = tableSize;
  all.forEach(([id], index) => {
    table.writeUint32(id).writeUint32(offset);
    offset += values[index]!.length;
  });
  const set = concatUint8Arrays([
    new BinaryWriter().writeUint32(offset).writeUint32(all.length).toUint8Array(),
    table.toUint8Array(),
    ...values
  ]);
  const header = new BinaryWriter()
    .writeUint16(0xfffe) // byte order
    .writeUint16(0) // version
    .writeUint32(0x00020006) // system identifier: Windows, OS version 6.2
    .writeZeros(16) // CLSID
    .writeUint32(1)
    .writeBytes(guidBytes(fmtid))
    .writeUint32(48);
  return concatUint8Arrays([header.toUint8Array(), set]);
}

function encodeValue(property: PropertyValue): Uint8Array {
  const writer = new BinaryWriter().writeUint16(property.type).writeUint16(0);
  switch (property.type) {
    case VT_I2:
      writer.writeUint16(property.value).writeUint16(0);
      break;
    case VT_LPSTR: {
      const bytes = encode1252(property.value);
      if (bytes !== undefined) {
        // The size counts bytes, the terminating NUL included, and the value is padded to four.
        const size = bytes.length + 1;
        writer.writeUint32(size).writeBytes(bytes).writeUint8(0);
        writer.writeZeros((4 - (size % 4)) % 4);
        break;
      }
      // Not representable in the declared code page: a `VT_LPWSTR`, whose size counts characters.
      const wide = new BinaryWriter().writeUint16(VT_LPWSTR).writeUint16(0);
      const size = property.value.length + 1;
      wide.writeUint32(size);
      for (let index = 0; index < property.value.length; index++) {
        wide.writeUint16(property.value.charCodeAt(index));
      }
      wide.writeUint16(0);
      wide.writeZeros((4 - ((size * 2) % 4)) % 4);
      return wide.toUint8Array();
    }
    case VT_FILETIME: {
      const { low, high } = dateToFileTime(property.value);
      writer.writeUint32(low).writeUint32(high);
      break;
    }
  }
  return writer.toUint8Array();
}
