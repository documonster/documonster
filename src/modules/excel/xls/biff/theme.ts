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
import { isArchiveError } from "@archive/core/errors";
import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { builtInThemeXml } from "@excel/utils/built-in-themes";
import { partText } from "@excel/utils/part-decoder";
import { BiffId, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { relationshipsPathFor, resolveRelationshipTarget } from "@excel/xlsx/opaque-parts";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { parseXml } from "@xml/dom";
import { isXmlError } from "@xml/errors";
import type { XmlElement } from "@xml/types";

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

/**
 * The `Theme` record and the `ContinueFrt` records after it, as `[id, payload]`, for a workbook's theme: `themeXml`,
 * named as the built-in theme `version` when it is one, as Excel names it — the package still follows.
 */
export function themeRecords(
  themeXml: string,
  version: number = CUSTOM_THEME
): (readonly [number, Uint8Array])[] {
  const data = concatUint8Arrays([
    new BinaryWriter().writeUint32(version).toUint8Array(),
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
  | {
      readonly kind: "theme";
      readonly xml: string;
      /** The `dwThemeVersion` of the built-in theme the record names, when it names one. */
      readonly builtInVersion?: number;
    }
  /** Neither a built-in theme nor a package: the workbook's theme is the application's, as without the record. */
  | { readonly kind: "none" }
  | { readonly kind: "unreadable"; readonly reason: string };

const THEME_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.theme+xml";

/**
 * The theme from a `Theme` record's payload and its `ContinueFrt`s', in order, as Excel for Mac 16.115.3 reads it:
 *
 * - a `dwThemeVersion` naming a built-in theme ({@link builtInThemeXml}) is that theme, whatever package follows it;
 * - any other version, 0 included, is the package's theme: the part the package's `officeDocument` relationship
 *   relates to as its `theme`, wherever it is, declared with the theme content type. A package that does not reach one
 *   that way — no relationships, or a theme part declared as plain XML — shows Excel's own default theme, as one
 *   missing a theme does;
 * - a record with no package after a version it does not know is no theme either.
 */
export function readTheme(payloads: readonly Uint8Array[]): XlsTheme {
  const data = concatUint8Arrays(payloads.map(payload => payload.subarray(FRT_HEADER_LENGTH)));
  if (data.length < 4) {
    return { kind: "unreadable", reason: "the record is too short" };
  }
  const version = new DataView(data.buffer, data.byteOffset).getUint32(0, true);
  const builtIn = builtInThemeXml(version);
  if (builtIn !== undefined) {
    return { kind: "theme", xml: builtIn, builtInVersion: version };
  }
  if (data.length === 4) {
    return { kind: "none" };
  }
  let entries: ReturnType<typeof unpackZipSync>;
  try {
    entries = unpackZipSync(data.subarray(4));
  } catch (error) {
    if (!isArchiveError(error)) {
      throw error;
    }
    return { kind: "unreadable", reason: `its package is not a ZIP (${error.message})` };
  }
  const parts = new Map([...entries].map(([path, entry]) => [path.toLowerCase(), entry.data]));
  try {
    return packageTheme(parts);
  } catch (error) {
    if (!isXmlError(error)) {
      throw error;
    }
    return { kind: "unreadable", reason: `its package cannot be read (${error.message})` };
  }
}

/** The theme part a package's relationships reach, in `parts` keyed by lowercase path. */
function packageTheme(parts: ReadonlyMap<string, Uint8Array>): XlsTheme {
  const manager = relatedPart(parts, "", "officeDocument");
  const theme = manager === undefined ? undefined : relatedPart(parts, manager, "theme");
  if (theme === undefined) {
    return { kind: "unreadable", reason: "its package relates to no theme part" };
  }
  const contentType = partContentType(parts, theme);
  return contentType === THEME_CONTENT_TYPE
    ? { kind: "theme", xml: partText(parts.get(theme)!) }
    : {
        kind: "unreadable",
        reason: `its theme part ${theme} is declared as ${contentType ?? "no content type"}`
      };
}

/** The part (lowercase, as `parts` is keyed) `source`'s first relationship of `type` targets, when it is there. */
function relatedPart(
  parts: ReadonlyMap<string, Uint8Array>,
  source: string,
  type: string
): string | undefined {
  const rels = parts.get(relationshipsPathFor(source).toLowerCase());
  const suffix = `/relationships/${type}`;
  for (const relationship of rels === undefined ? [] : rootElements(rels, "Relationship")) {
    const { Type: relType, Target: target, TargetMode: mode } = relationship.attributes;
    const path =
      relType?.endsWith(suffix) && target !== undefined
        ? resolveRelationshipTarget(source, target, mode)?.toLowerCase()
        : undefined;
    if (path !== undefined && parts.has(path)) {
      return path;
    }
  }
  return undefined;
}

/** The content type `[Content_Types].xml` declares for `path`: its `Override`, or its extension's `Default`. */
function partContentType(parts: ReadonlyMap<string, Uint8Array>, path: string): string | undefined {
  const types = parts.get("[content_types].xml");
  const declarations = types === undefined ? [] : rootElements(types);
  const name = `/${path}`;
  const extension = path.slice(path.lastIndexOf(".") + 1);
  const declaration =
    declarations.find(
      element =>
        localName(element) === "Override" && element.attributes.PartName?.toLowerCase() === name
    ) ??
    declarations.find(
      element =>
        localName(element) === "Default" &&
        element.attributes.Extension?.toLowerCase() === extension
    );
  return declaration?.attributes.ContentType;
}

/** The root's child elements of the XML part `bytes`, those named `local` when it is given. */
function rootElements(bytes: Uint8Array, local?: string): XmlElement[] {
  return parseXml(partText(bytes), { xmlns: true }).root.children.filter(
    (child): child is XmlElement =>
      child.type === "element" && (local === undefined || localName(child) === local)
  );
}

function localName(element: XmlElement): string {
  return element.local ?? element.name;
}
