/**
 * Hyperlinks: one `HLink` record per link — a linked cell, or the range a sheet-level link covers ([MS-XLS] 2.4.140), carrying a `Hyperlink Object` ([MS-OSHARED]
 * 2.3.7.1), and an `HLinkTooltip` after it when the link has a screen tip ([MS-XLS] 2.4.141).
 *
 * A link within the workbook is a location string and no moniker. An external target's form decides the moniker: one
 * with a scheme (`https:`, `mailto:`, `file:`) is a URL moniker, and anything else is a path, written as a file moniker
 * — Excel's own choice for a relative link such as `other.xls` or `../docs/a.pdf`. A place inside an external target
 * (`SheetHyperlink.location` beside its `target`) is the location string beside the moniker, as XLSX's `location`
 * attribute and XLSB's location field are beside the relationship; the target itself goes into the moniker as it is,
 * so a URL's own `#fragment` stays part of the URL.
 */
import { internalLinkLocation } from "@excel/core/hyperlink";
import type { WorksheetModel } from "@excel/core/worksheet";
import { encodeCell } from "@excel/utils/address";
import { FILE_MONIKER, HLINK_CLSID, HyperlinkFlag, URL_MONIKER } from "@excel/xls/biff/hyperlink";
import { MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { BIFF8_MAX_COLUMNS, BIFF8_MAX_ROWS } from "@excel/xls/formula/ptg-encode";
import type { HyperlinkLike } from "@excel/xlsb/write/model-adapter";
import { hyperlinksFromModel } from "@excel/xlsb/write/model-adapter";
import { BinaryWriter, concatUint8Arrays, stringToUtf16Le } from "@utils/binary";

/** The longest link target Excel follows, and the longest screen tip `HLinkTooltip` holds ([MS-XLS] 2.4.141). */
const MAX_TARGET = 2079;
const MAX_TOOLTIP = 255;

/** One written link: the `HLink` payload and, when it has a screen tip, the `HLinkTooltip` payload. */
export interface EncodedHyperlink {
  readonly link: Uint8Array;
  readonly tooltip?: Uint8Array;
}

/** Every link of `worksheet` inside the BIFF8 grid, encoded; `lose` hears of one past it. */
export function encodeHyperlinks(
  worksheet: WorksheetModel,
  lose: (what: string) => void
): EncodedHyperlink[] {
  const out: EncodedHyperlink[] = [];
  // The cells a sheet links from, gathered as the XLSB writer gathers them — a streamed sheet's retained links
  // included, which a walk of `rows` alone missed.
  for (const source of hyperlinksFromModel(worksheet)) {
    const { row: rowIndex, column, target } = source;
    const area: LinkArea = {
      row: rowIndex,
      column,
      lastRow: source.lastRow ?? rowIndex,
      lastColumn: source.lastColumn ?? column
    };
    const address =
      area.lastRow === rowIndex && area.lastColumn === column
        ? encodeCell({ r: rowIndex, c: column })
        : `${encodeCell({ r: rowIndex, c: column })}:${encodeCell({ r: area.lastRow, c: area.lastColumn })}`;
    if (area.lastRow >= BIFF8_MAX_ROWS || area.lastColumn >= BIFF8_MAX_COLUMNS) {
      lose(`${address}: hyperlink beyond the edge of an .xls sheet`);
      continue;
    }
    // A target cut short would lead somewhere else, so a long one is dropped rather than cut.
    if (target.length > MAX_TARGET) {
      lose(`${address}: hyperlink target longer than ${MAX_TARGET} characters`);
      continue;
    }
    // A link a text cell carries is shown under its text; a sheet-level link states a display only when it has one —
    // Excel shows the cell's value either way, and naming the URL would be read back as a display it never had.
    const link = hlink(area, destinationOf(source), source.display ?? source.text);
    // `HLink` takes no `Continue`.
    if (link.length > MAX_RECORD_DATA) {
      lose(`${address}: hyperlink (its text and target are more than an .xls record holds)`);
      continue;
    }
    let tooltip = source.tooltip;
    if (tooltip !== undefined && tooltip.length > MAX_TOOLTIP) {
      lose(`${address}: hyperlink screen tip longer than ${MAX_TOOLTIP} characters, cut to fit`);
      tooltip = tooltip.slice(0, MAX_TOOLTIP);
    }
    out.push({
      link,
      ...(tooltip === undefined ? {} : { tooltip: hlinkTooltip(area, tooltip) })
    });
  }
  return out;
}

/** A link's two parts: the external resource the moniker names, and the place — in it, or in this workbook. */
export interface LinkDestination {
  readonly resource?: string;
  readonly location?: string;
}

function destinationOf(source: HyperlinkLike): LinkDestination {
  if (source.relationshipTarget !== undefined) {
    return { resource: source.relationshipTarget, location: source.externalLocation };
  }
  const location = source.location ?? internalLinkLocation(source.target);
  return location === undefined ? { resource: source.target } : { location };
}

function hlink(
  area: LinkArea,
  destination: LinkDestination,
  display: string | undefined
): Uint8Array {
  return concatUint8Arrays([ref8(area), hyperlinkObject(destination, display)]);
}

/**
 * A `Hyperlink Object` with its CLSID ([MS-OSHARED] 2.3.7.1): what an `HLink` carries after its range, and a picture's
 * `pihlShape` property whole.
 */
export function hyperlinkObject(
  { resource, location }: LinkDestination,
  display: string | undefined
): Uint8Array {
  let flags =
    display === undefined ? 0 : HyperlinkFlag.HasDisplayName | HyperlinkFlag.SiteGaveDisplayName;
  const parts: Uint8Array[] = display === undefined ? [] : [hyperlinkString(display)];
  if (resource !== undefined) {
    flags |= HyperlinkFlag.HasMoniker;
    if (/^[a-z][a-z0-9+.-]*:/i.test(resource) && !/^[a-z]:[\\/]/i.test(resource)) {
      flags |= HyperlinkFlag.IsAbsolute;
      parts.push(URL_MONIKER, urlMoniker(resource));
    } else {
      if (/^([a-z]:[\\/]|[\\/]{2})/i.test(resource)) {
        flags |= HyperlinkFlag.IsAbsolute;
      }
      parts.push(FILE_MONIKER, fileMoniker(resource));
    }
  }
  if (location !== undefined) {
    flags |= HyperlinkFlag.HasLocationStr;
    parts.push(hyperlinkString(location));
  }
  return concatUint8Arrays([
    HLINK_CLSID,
    new BinaryWriter().writeUint32(2).writeUint32(flags).toUint8Array(),
    ...parts
  ]);
}

function hlinkTooltip(area: LinkArea, tooltip: string): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter().writeUint16(0x0800).toUint8Array(),
    ref8(area),
    stringToUtf16Le(`${tooltip}\0`)
  ]);
}

/** `HyperlinkString`: a character count including the terminating NUL, then the UTF-16 text and the NUL. */
function hyperlinkString(text: string): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter().writeUint32(text.length + 1).toUint8Array(),
    stringToUtf16Le(`${text}\0`)
  ]);
}

/** `URLMoniker`: the byte length, then the NUL-terminated UTF-16 URL ([MS-OSHARED] 2.3.7.6). */
function urlMoniker(url: string): Uint8Array {
  const text = stringToUtf16Le(`${url}\0`);
  return concatUint8Arrays([new BinaryWriter().writeUint32(text.length).toUint8Array(), text]);
}

/**
 * `FileMoniker` ([MS-OSHARED] 2.3.7.8): the `..` count, the path in 8-bit form, the fixed `0xFFFF 0xDEAD` and
 * reserved bytes, then the path again in UTF-16 when it is not plain ASCII.
 */
function fileMoniker(path: string): Uint8Array {
  let up = 0;
  let rest = path;
  while (rest.startsWith("../") || rest.startsWith("..\\")) {
    up++;
    rest = rest.slice(3);
  }
  const ascii = [...rest].every(char => char.charCodeAt(0) < 0x80);
  const ansi = new Uint8Array(rest.length + 1);
  for (let index = 0; index < rest.length; index++) {
    ansi[index] = ascii ? rest.charCodeAt(index) : 0x3f;
  }
  const writer = new BinaryWriter()
    .writeUint16(up)
    .writeUint32(ansi.length)
    .writeBytes(ansi)
    .writeUint16(0xffff)
    .writeUint16(0xdead)
    .writeZeros(20);
  if (ascii) {
    writer.writeUint32(0);
  } else {
    const unicode = stringToUtf16Le(rest);
    writer
      .writeUint32(unicode.length + 6)
      .writeUint32(unicode.length)
      .writeUint16(3)
      .writeBytes(unicode);
  }
  return writer.toUint8Array();
}

/** A `Ref8U`: the first and last row, then the first and last column, zero-based. */
interface LinkArea {
  readonly row: number;
  readonly column: number;
  readonly lastRow: number;
  readonly lastColumn: number;
}

function ref8(area: LinkArea): Uint8Array {
  return new BinaryWriter()
    .writeUint16(area.row)
    .writeUint16(area.lastRow)
    .writeUint16(area.column)
    .writeUint16(area.lastColumn)
    .toUint8Array();
}
