/**
 * Document properties from the two OLE property-set streams of a `.xls` ([MS-OLEPS] 2.21, 2.23):
 * `\u0005SummaryInformation` and `\u0005DocumentSummaryInformation`.
 *
 * A property set names its code page (property 1), and every `VT_LPSTR` in it is in that code page — 1200 for
 * UTF-16LE, else an ANSI page the platform's `TextDecoder` knows by its `windows-` / legacy name. A property of a type
 * this reader does not need is skipped; a stream that is not a property set reads as having no properties.
 */

import {
  DOCUMENT_SUMMARY_FIELDS,
  fileTimeToDate,
  isDateField,
  PID_CODEPAGE,
  SUMMARY_FIELDS,
  VT_FILETIME,
  VT_I2,
  VT_LPSTR,
  VT_LPWSTR,
  type XlsDocumentProperties
} from "@excel/xls/biff/property-set";

/** Code pages a property set may name, as the WHATWG encoding labels `TextDecoder` takes. */
const CODE_PAGE_LABELS: ReadonlyMap<number, string> = new Map([
  [65001, "utf-8"],
  [874, "windows-874"],
  [932, "shift_jis"],
  [936, "gbk"],
  [949, "euc-kr"],
  [950, "big5"],
  [1250, "windows-1250"],
  [1251, "windows-1251"],
  [1252, "windows-1252"],
  [1253, "windows-1253"],
  [1254, "windows-1254"],
  [1255, "windows-1255"],
  [1256, "windows-1256"],
  [1257, "windows-1257"],
  [1258, "windows-1258"],
  [10000, "macintosh"]
]);

/** The properties of both streams, either of which may be absent. */
export function readDocumentProperties(
  summary: Uint8Array | undefined,
  documentSummary: Uint8Array | undefined
): XlsDocumentProperties {
  return {
    ...(summary === undefined ? {} : readPropertySet(summary, SUMMARY_FIELDS)),
    ...(documentSummary === undefined
      ? {}
      : readPropertySet(documentSummary, DOCUMENT_SUMMARY_FIELDS))
  };
}

/** The first property set of a stream, keeping the properties `fields` names. */
function readPropertySet(
  stream: Uint8Array,
  fields: ReadonlyMap<number, keyof XlsDocumentProperties>
): XlsDocumentProperties {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  if (stream.length < 48 || view.getUint16(0, true) !== 0xfffe) {
    return {};
  }
  const setOffset = view.getUint32(44, true);
  if (setOffset + 8 > stream.length) {
    return {};
  }
  const count = view.getUint32(setOffset + 4, true);
  const entries: [number, number][] = [];
  for (let index = 0; index < count; index++) {
    const at = setOffset + 8 + index * 8;
    if (at + 8 > stream.length) {
      break;
    }
    entries.push([view.getUint32(at, true), setOffset + view.getUint32(at + 4, true)]);
  }
  let codePage = 1252;
  for (const [id, at] of entries) {
    if (id === PID_CODEPAGE && at + 6 <= stream.length && view.getUint16(at, true) === VT_I2) {
      codePage = view.getUint16(at + 4, true);
    }
  }
  const properties: XlsDocumentProperties = {};
  for (const [id, at] of entries) {
    const field = fields.get(id);
    if (field === undefined || at + 8 > stream.length) {
      continue;
    }
    const value = readValue(stream, view, at, codePage);
    if (value === undefined) {
      continue;
    }
    if (isDateField(field)) {
      if (value instanceof Date) {
        properties[field] = value;
      }
    } else if (typeof value === "string" && value !== "") {
      properties[field] = value;
    }
  }
  return properties;
}

function readValue(
  stream: Uint8Array,
  view: DataView,
  at: number,
  codePage: number
): string | Date | undefined {
  const type = view.getUint16(at, true);
  const body = at + 4;
  if (type === VT_FILETIME) {
    const low = view.getUint32(body, true);
    const high = view.getUint32(body + 4, true);
    if (low === 0 && high === 0) {
      return undefined;
    }
    return fileTimeToDate(low, high);
  }
  if (type === VT_LPSTR || type === VT_LPWSTR) {
    const size = view.getUint32(body, true);
    const length = type === VT_LPWSTR ? size * 2 : size;
    const bytes = stream.subarray(body + 4, Math.min(stream.length, body + 4 + length));
    const label =
      type === VT_LPWSTR || codePage === 1200
        ? "utf-16le"
        : (CODE_PAGE_LABELS.get(codePage) ?? "windows-1252");
    const text = new TextDecoder(label).decode(bytes);
    let end = text.length;
    while (end > 0 && text.charCodeAt(end - 1) === 0) {
      end--;
    }
    return text.slice(0, end);
  }
  return undefined;
}
