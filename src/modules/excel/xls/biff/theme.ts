/**
 * The workbook's theme, as BIFF8 carries it: a `Theme` record ([MS-XLS] 2.4.326) holding the theme as a small OPC
 * package — the same `theme1.xml` an XLSX holds, behind a `themeManager.xml` — continued in `ContinueFrt` records
 * (2.4.59) when it is longer than one record.
 *
 * Excel 97–2003 skips the record and paints every colour from the palette. Excel 2007 and later read it, and resolve
 * the theme colours an `XFExt` or a conditional format's `DXFN12` names against it; without it they resolve them
 * against their own current default theme, so a theme colour shows as a different colour. The package is laid out as
 * Excel writes it.
 */
import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { BiffId, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** `FrtHeader` (2.5.135): the record type, `grbitFrt`, and eight reserved bytes. */
const FRT_HEADER_LENGTH = 12;

/** `dwThemeVersion` for a theme given in full, rather than named as one of Office's built-in ones. */
const CUSTOM_THEME = 0;

const THEME_PATH = "theme/theme/theme1.xml";

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function frtHeader(id: number): Uint8Array {
  return new BinaryWriter().writeUint16(id).writeUint16(0).writeZeros(8).toUint8Array();
}

/** The theme package Excel writes into a `Theme` record, around `themeXml`. */
function themePackage(themeXml: string): Uint8Array {
  return packZipSync(
    new Map<string, string>([
      [
        "[Content_Types].xml",
        `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/theme/theme/themeManager.xml" ContentType="application/vnd.openxmlformats-officedocument.themeManager+xml"/>' +
          '<Override PartName="/theme/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
          "</Types>"
      ],
      [
        "_rels/.rels",
        `${XML_DECLARATION}<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" ` +
          `Type="${OFFICE_RELATIONSHIPS}/officeDocument" Target="theme/theme/themeManager.xml"/></Relationships>`
      ],
      [
        "theme/theme/themeManager.xml",
        `${XML_DECLARATION}<a:themeManager xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>`
      ],
      [THEME_PATH, themeXml],
      [
        "theme/theme/_rels/themeManager.xml.rels",
        `${XML_DECLARATION}<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" ` +
          `Type="${OFFICE_RELATIONSHIPS}/theme" Target="theme1.xml"/></Relationships>`
      ]
    ]),
    // In this order and dated 1980-01-01, as Excel writes it: the same workbook gives the same bytes on every save.
    { reproducible: true, noSort: true }
  );
}

/** The `Theme` record and the `ContinueFrt` records after it, as `[id, payload]`, for a workbook's theme. */
export function themeRecords(themeXml: string): (readonly [number, Uint8Array])[] {
  const data = concatUint8Arrays([
    new BinaryWriter().writeUint32(CUSTOM_THEME).toUint8Array(),
    themePackage(themeXml)
  ]);
  const room = MAX_RECORD_DATA - FRT_HEADER_LENGTH;
  const records: (readonly [number, Uint8Array])[] = [];
  for (let at = 0; at < data.length; at += room) {
    const id = at === 0 ? BiffId.Theme : BiffId.ContinueFrt;
    records.push([id, concatUint8Arrays([frtHeader(id), data.subarray(at, at + room)])]);
  }
  return records;
}

/** What a `Theme` record holds: the theme, or why it holds none this reader can use. */
export type XlsTheme =
  | { readonly kind: "theme"; readonly xml: string }
  /** One of Office's built-in themes, named by its `dwThemeVersion` rather than carried. */
  | { readonly kind: "builtIn"; readonly version: number }
  | { readonly kind: "unreadable"; readonly reason: string };

/** The theme from a `Theme` record's payload and its `ContinueFrt`s', in order. */
export function readTheme(payloads: readonly Uint8Array[]): XlsTheme {
  const data = concatUint8Arrays(payloads.map(payload => payload.subarray(FRT_HEADER_LENGTH)));
  if (data.length < 4) {
    return { kind: "unreadable", reason: "the record is too short" };
  }
  const version = new DataView(data.buffer, data.byteOffset).getUint32(0, true);
  if (version !== CUSTOM_THEME) {
    return { kind: "builtIn", version };
  }
  let entries: ReturnType<typeof unpackZipSync>;
  try {
    entries = unpackZipSync(data.subarray(4));
  } catch (error) {
    return { kind: "unreadable", reason: `its package is not a ZIP (${(error as Error).message})` };
  }
  const entry = entries.get(THEME_PATH);
  return entry === undefined
    ? { kind: "unreadable", reason: `its package has no ${THEME_PATH}` }
    : { kind: "theme", xml: new TextDecoder().decode(entry.data) };
}
