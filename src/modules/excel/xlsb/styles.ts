/**
 * BIFF12 styles: number formats, fonts, fills, and the cell-format table that indexes them.
 *
 * Number formats came first, and the ordering was deliberate rather than incidental. A cell's
 * `iFmt` is what turns `42663` into `2016-10-07` and `0.155` into `15.5%`, so without it a reader
 * produces numerically correct output that is *wrong on screen* — the one kind of fidelity loss a
 * user notices immediately. Fonts and fills change how a workbook looks; a missing number format
 * changes what it appears to say.
 *
 * **Borders are absent, and that is a finding rather than an omission.** All nine Excel-authored reference
 * workbooks contain exactly one `BrtBorder`, byte-identical across every file: the default
 * "no borders" entry. A corpus with one sample of a 51-byte structure establishes that the
 * structure is 51 bytes and nothing else — no edge, no style, no colour is ever exercised — so
 * there is nothing here to read off. See `font.ts` and `fill.ts` for what a corpus that *does*
 * vary makes establishable.
 *
 * ## The layout came from Excel's own output
 *
 * `BrtXF` is sixteen bytes, and the fields below were read off a real `styles.bin` rather than
 * guessed. The workbook that produced it has a date cell, and its third cell format carries
 * `iFmt = 14` — the built-in short date — which is what identified the field's offset:
 *
 * ```text
 * 00 00 | 0e 00 | 00 00 | 00 00 | 00 00 | 00 00 | 10 10 | 01 00
 * parent  iFmt    iFont   iFill   iBorder  …flags…
 * ```
 *
 * The built-in format strings are the ones `xlsx/defaultnumformats.ts` already carries. Reusing
 * them matters beyond saving a table: a reader that disagreed with the XLSX path about what
 * format 15 means would make the same file display differently depending on which container it
 * arrived in.
 */

import type { Alignment, Borders, Color, Fill, Font, Protection, Style } from "@excel/types";
import { INHERITED_FACETS, inheritedNumberFormat } from "@excel/utils/inherited-format";
import { numFmtCode } from "@excel/utils/num-fmt-code";
import {
  FIRST_CUSTOM_NUM_FMT_ID,
  isBuiltInNumFmtId,
  assignNumFmtId,
  writtenNumFmtId
} from "@excel/utils/num-fmt-id";
import type { ColorResolver, StyleSheetColors } from "@excel/utils/workbook-colors";
import {
  ATTRIBUTE_MASK,
  encodeAlignmentAndProtection,
  readAlignment,
  readProtection,
  readXfFlags
} from "@excel/xlsb/alignment";
import {
  encodeBiffRecords,
  encodeWideString,
  iterateInterpretableRecords,
  readWideString,
  type BiffRecord,
  XlsbReader
} from "@excel/xlsb/binary";
import { encodeBorder, readBorder } from "@excel/xlsb/border";
import { COLOR_SIZE, encodeColor, readColor } from "@excel/xlsb/color";
import { encodeDxf, readDxf } from "@excel/xlsb/dxf";
import { MANDATORY_FILL_PATTERNS, encodeFill, mandatoryFill, readFill } from "@excel/xlsb/fill";
import { defaultFont, encodeFont, readFont, unmodelledFlagsOf } from "@excel/xlsb/font";
import { requireRecordSpec, recordSpec } from "@excel/xlsb/spec/records";
import type { StyleFacets, XfFlags } from "@excel/xlsb/write/types";
import {
  builtinNumberFormat,
  builtinNumberFormatId,
  SHORT_DATE_NUM_FMT_ID
} from "@excel/xlsx/defaultnumformats";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { excelNameKey } from "@utils/name-key";
import { defaultIndexedColor, rgbOfHex } from "@utils/theme-colors";

/**
 * First format id available for a custom format.
 *
 * Ids below this are reserved for the built-ins, so a writer that started numbering at zero
 * would silently redefine `General`.
 */
const FIRST_CUSTOM_FORMAT_ID = 164;

/**
 * Byte offsets within a `BrtXF` payload.
 *
 * Established from the corpus by correlation: `issue127.xlsb` declares three fonts and its six
 * `BrtXF` records read `iFont` = 0, 1, 1, 2, 2, 0 at offset 4; `issues.xlsb` declares three and
 * reads 0, 0, 0, 0, 1, 2. Every value is in range for the font count of its own file and varies
 * exactly where the fonts do, which a wrong offset would not do twice.
 */
const XF_FORMAT_OFFSET = 2;
const XF_FONT_OFFSET = 4;
const XF_FILL_OFFSET = 6;
/** `ixBorder`, immediately after `ixFill`. */
const XF_BORDER_OFFSET = 8;

/** What a styles part says about the formatting a cell can reference. */
export interface StyleTable {
  /**
   * Format string for each cell-format index, or `undefined` where the format is `General`.
   *
   * Indexed the way a cell's `iStyleRef` indexes it, so a reader can go straight from a cell to
   * a format string without holding the intermediate tables.
   */
  readonly numberFormats: readonly (string | undefined)[];
  /**
   * The built-in number-format id of each cell-format index whose id has no format code — see `num-fmt-id.ts` —
   * or `undefined`. Where it is set, {@link numberFormats} is `undefined`.
   */
  readonly numberFormatIds: readonly (number | undefined)[];
  /**
   * The Normal style's format — the first style XF — as what it sets beyond a cell with no format, or `undefined`.
   * Index 0 of the cell formats is the default cell format, read through the per-index tables like any other.
   */
  readonly normalFormat?: Partial<Style>;
  /**
   * The named cell style each cell format is based on (its `ixfParent`), by cell-format index — `undefined` for one
   * based on the Normal style.
   */
  readonly styleNames: readonly (string | undefined)[];
  /** Each named style's format as what it sets beyond a cell with no format, by name. */
  readonly namedFormats: ReadonlyMap<string, Partial<Style>>;
  /**
   * Differential formats by `dxfId`, which is what a conditional-formatting rule refers to.
   *
   * Read because the rule survived a round trip and its *format* did not: `dxfId` indexed a table nothing
   * parsed, so the next write found a rule with no `style` and wrote "no format". The rule then fired and
   * displayed nothing — harder to notice than a missing rule, because Excel still lists it.
   */
  readonly dxfs: readonly (Partial<Style> | undefined)[];
  /**
   * A number-format id as its format code: the part's own `BrtFmt`, else the built-in code — for a differential format
   * read outside this part, as a `BrtBeginCFRule14` holds its own.
   */
  readonly formatById?: (id: number) => string | undefined;
  /** Font for each cell-format index, or `undefined` where the entry is the default font. */
  readonly fonts: readonly (Partial<Font> | undefined)[];
  /** Fill for each cell-format index, or `undefined` where the entry is the default (no) fill. */
  readonly fills: readonly (Fill | undefined)[];
  /** One per cell-format index; `undefined` where the format uses the default, no border. */
  readonly borders: readonly (Partial<Borders> | undefined)[];
  /** Named cell styles, with their formatting resolved through the style-XF collection. */
  readonly namedStyles: readonly NamedStyleLike[];
  /** Alignment for each cell-format index, or `undefined` where the entry is Excel's default. */
  readonly alignments: readonly (Partial<Alignment> | undefined)[];
  /** Protection for each cell-format index, or `undefined` where it is Excel's default (locked). */
  readonly protections: readonly (Partial<Protection> | undefined)[];
  /** Each cell format's `quotePrefix` and `pivotButton`, put on its style beside the facets. */
  readonly xfFlags: readonly (XfFlags | undefined)[];
  /**
   * Font attributes a `BrtFont` carried that this reader does not model, counted by field.
   *
   * `grbit` has bits whose meaning the reference corpus does not establish, and one workbook in
   * it sets one. Reporting the count is the alternative to silently dropping the bit.
   */
  readonly unmodelledFontFlags: number;
  /** Properties a `BrtDXF` carried that the model cannot hold, one entry per property, naming its `dxfId`. */
  readonly dxfUnread: readonly string[];
  /**
   * The formats naming a custom number format the part does not define, one line each — read as General, as the XLSX
   * reader reads them (`StylesXform.listDanglingNumFmts`).
   */
  readonly danglingFormats: readonly string[];
  /**
   * The font at index 0 — the one every cell that names no font inherits.
   *
   * Absent from `fonts`, which is indexed by *cell-format* and reports `undefined` wherever the entry is
   * this default, so there was no way to ask what the default *was*. Without it an XLSB read dropped the
   * workbook's font and the next write fell back to Calibri 11, restyling every unstyled cell in a file
   * whose author had chosen something else.
   */
  readonly defaultFont?: Partial<Font>;
  /**
   * The font collection as `BrtFont` order gives it — what an `ifnt` indexes.
   *
   * Distinct from {@link fonts}, which is indexed by *cell format*. A rich string's `StrRun` names its font
   * by position in this collection, so reading the runs needs this list and not that one; without it the runs
   * could be parsed and then not resolved to anything.
   */
  readonly fontTable: readonly (Partial<Font> | undefined)[];
  /** The `COLORPALETTE`: the workbook's palette and recently used colours, as the XLSX `<colors>` holds them. */
  readonly colors?: StyleSheetColors;
  /** Palette and recently used colour records too short to hold a colour, one line each. */
  readonly colorsUnread: readonly string[];
}

/**
 * Read `xl/styles.bin`.
 *
 * Only the number-format chain is followed: custom formats from `BrtFmt`, then each `BrtXF`'s
 * `iFmt`. `BrtXF` appears in two collections — cell formats and named-style formats — and only
 * the ones inside `BrtBeginCellXFs` are what a cell's `iStyleRef` indexes, so the scope is
 * tracked rather than every `BrtXF` being collected.
 */
export function readStyles(bytes: Uint8Array, part: string): StyleTable {
  const reader = createStylesReader(part);
  for (const record of iterateInterpretableRecords(bytes, part)) {
    reader.add(record);
  }
  return reader.finish();
}

/**
 * {@link readStyles} one record at a time, for a part read in pieces: `add` takes the part's interpretable records in
 * order — what `iterateInterpretableRecords` yields — and `finish` returns the table once they are all in.
 */
export function createStylesReader(part: string): {
  add(record: Pick<BiffRecord, "id" | "payload">): void;
  finish(): StyleTable;
} {
  const customFormats = new Map<number, string>();
  /** A format identifier as a format string: the part's own `BrtFmt`, else the reserved code. */
  const formatById = (id: number): string | undefined =>
    customFormats.get(id) ?? builtinNumberFormat(id);
  /** Differential formats, indexed the way a conditional-formatting rule's `dxfId` indexes them. */
  const dxfs: (Partial<Style> | undefined)[] = [];
  const fontTable: (Partial<Font> | undefined)[] = [];
  const fillTable: (Fill | undefined)[] = [];
  const borderTable: (Partial<Borders> | undefined)[] = [];
  /** Style XFs, which `BrtStyle.ixf` indexes. A different collection from the cell XFs. */
  const styleXfs: {
    numberFormat?: string;
    numberFormatId?: number;
    font?: Partial<Font>;
    fill?: Fill;
    border?: Partial<Borders>;
    alignment?: Partial<Alignment>;
    protection?: Partial<Protection>;
  }[] = [];
  const namedStyles: { name: string; ixf: number; builtinId?: number; hidden?: boolean }[] = [];
  /** Each style XF's format as what it sets beyond a cell with no format — the first is the Normal style's. */
  const styleXfFormats: (Partial<Style> | undefined)[] = [];
  /** Each cell format's `ixfParent`. */
  const cellParents: number[] = [];
  /**
   * The facets an XF holds beyond the defaults: each table's index 0 is the default, which a format does not need to
   * be told about, and `readAlignment` / `readProtection` already leave theirs out.
   */
  const ownFacets = (payload: Uint8Array) => {
    const iFont = new XlsbReader(payload, XF_FONT_OFFSET, part).readUint16();
    const iFill = new XlsbReader(payload, XF_FILL_OFFSET, part).readUint16();
    const iBorder =
      payload.length >= XF_BORDER_OFFSET + 2
        ? new XlsbReader(payload, XF_BORDER_OFFSET, part).readUint16()
        : 0;
    return {
      font: iFont === 0 ? undefined : fontTable[iFont],
      fill: iFill === 0 ? undefined : fillTable[iFill],
      border: iBorder === 0 ? undefined : borderTable[iBorder],
      alignment: readAlignment(payload),
      protection: readProtection(payload)
    };
  };
  /** A style XF's format, as what it sets beyond a cell with no format. */
  const styleXfFormat = (
    payload: Uint8Array,
    numberFormat: string | undefined,
    formatId: number
  ): Partial<Style> | undefined => {
    const style: Partial<Style> = {};
    if (numberFormat !== undefined && numberFormat !== "General") {
      style.numFmt = numberFormat;
    } else if (numberFormat === undefined && isBuiltInNumFmtId(formatId)) {
      assignNumFmtId(style, formatId);
    }
    for (const [facet, value] of Object.entries(ownFacets(payload))) {
      if (value !== undefined) {
        (style as Record<string, unknown>)[facet] = value;
      }
    }
    return Object.keys(style).length === 0 ? undefined : style;
  };
  let inStyleXfs = false;
  const numberFormats: (string | undefined)[] = [];
  const numberFormatIds: (number | undefined)[] = [];
  const fonts: (Partial<Font> | undefined)[] = [];
  const fills: (Fill | undefined)[] = [];
  const borders: (Partial<Borders> | undefined)[] = [];
  const alignments: (Partial<Alignment> | undefined)[] = [];
  const protections: (Partial<Protection> | undefined)[] = [];
  const xfFlags: (XfFlags | undefined)[] = [];
  let unmodelledFontFlags = 0;
  const dxfUnread: string[] = [];
  const danglingFormats: string[] = [];
  const noteDangling = (
    collection: string,
    index: number,
    id: number,
    format: string | undefined
  ): void => {
    if (format === undefined && id >= FIRST_CUSTOM_NUM_FMT_ID) {
      danglingFormats.push(
        `${collection}[${index}] names number format ${id}, which the styles part does not define: read as General`
      );
    }
  };
  let inCellXfs = false;
  let indexedColors: string[] | undefined;
  let mruColors: Partial<Color>[] | undefined;
  const colorsUnread: string[] = [];
  let mruRecords = 0;

  function add(record: Pick<BiffRecord, "id" | "payload">): void {
    const name = recordSpec(record.id)?.name;
    switch (name) {
      case "BrtFmt": {
        const reader = new XlsbReader(record.payload, 0, part);
        try {
          const id = reader.readUint16();
          customFormats.set(id, readWideString(reader, part));
        } catch {
          // A truncated format record costs that format, not the whole styles part.
        }
        break;
      }
      case "BrtDXF": {
        // Differential formats, in the order the `BrtBeginDXFs` collection declares them — which is what a
        // conditional-formatting rule's `dxfId` indexes. Pushed even when it reads as `undefined`, because a
        // gap would shift every id after it.
        const decoded = readDxf(record.payload, formatById);
        dxfs.push(decoded.style);
        for (const property of decoded.unread) {
          dxfUnread.push(`differential format ${dxfs.length - 1}: ${property}`);
        }
        break;
      }
      case "BrtFont": {
        const font = readFont(record.payload, part);
        unmodelledFontFlags += unmodelledFlagsOf(record.payload);
        fontTable.push(font);
        break;
      }
      case "BrtFill":
        fillTable.push(readFill(record.payload, part));
        break;
      case "BrtBorder":
        borderTable.push(readBorder(record.payload, part));
        break;
      case "BrtBeginCellStyleXFs":
        inStyleXfs = true;
        break;
      case "BrtEndCellStyleXFs":
        inStyleXfs = false;
        break;
      case "BrtStyle": {
        const named = readNamedStyle(record.payload, part);
        if (named !== undefined) {
          namedStyles.push(named);
        }
        break;
      }
      case "BrtBeginIndexedColors":
        indexedColors = [];
        break;
      case "BrtIndexedColor":
        // An entry's position is the index colours name it by, so one that cannot be read still takes its place —
        // as the default palette's entry there — or every entry after it would move to the index before.
        if (indexedColors !== undefined) {
          const index = indexedColors.length;
          if (record.payload.length >= 3) {
            const [red, green, blue] = record.payload;
            indexedColors.push(`FF${[red!, green!, blue!].map(byteHex).join("")}`);
          } else {
            indexedColors.push(`FF${defaultIndexedColor(index) ?? "000000"}`);
            colorsUnread.push(
              `palette entry ${index}, a record too short to hold a colour: read as the default palette's`
            );
          }
        }
        break;
      case "BrtBeginMRUColors":
        mruColors = [];
        break;
      case "BrtMRUColor":
        if (mruColors === undefined) {
          break;
        }
        mruRecords++;
        if (record.payload.length >= COLOR_SIZE) {
          mruColors.push(readColor(new XlsbReader(record.payload, 0, part)));
        } else {
          colorsUnread.push(
            `recently used colour ${mruRecords - 1}, a record too short to hold a colour`
          );
        }
        break;
      case "BrtBeginCellXFs":
        inCellXfs = true;
        break;
      case "BrtEndCellXFs":
        inCellXfs = false;
        break;
      case "BrtXF": {
        if (inStyleXfs) {
          // A style XF, which a `BrtStyle` points at by index. Collected separately from the cell XFs
          // because the two collections are indexed independently — reading them into one list is what
          // would make a named style resolve to whichever cell format happened to sit at that position.
          const formatId = new XlsbReader(record.payload, XF_FORMAT_OFFSET, part).readUint16();
          const numberFormat = formatById(formatId);
          noteDangling("cellStyleXfs", styleXfs.length, formatId, numberFormat);
          styleXfFormats.push(styleXfFormat(record.payload, numberFormat, formatId));
          styleXfs.push({
            // The built-in fallback, which the cell XFs below have always had and this did not: a named style
            // whose format is one of the reserved codes carries no `BrtFmt`, and read without the fallback it
            // came back with no format at all. Latent while this library's writer emitted a `BrtFmt` for every
            // format including the built-ins — a bug the writer was hiding rather than one it lacked.
            numberFormat,
            ...(numberFormat === undefined && isBuiltInNumFmtId(formatId)
              ? { numberFormatId: formatId }
              : {}),
            font: fontTable[new XlsbReader(record.payload, XF_FONT_OFFSET, part).readUint16()],
            fill: fillTable[new XlsbReader(record.payload, XF_FILL_OFFSET, part).readUint16()],
            border:
              record.payload.length >= XF_BORDER_OFFSET + 2
                ? borderTable[new XlsbReader(record.payload, XF_BORDER_OFFSET, part).readUint16()]
                : undefined,
            alignment: readAlignment(record.payload),
            protection: readProtection(record.payload)
          });
          break;
        }
        if (!inCellXfs) {
          break;
        }
        // `ixfParent`: the style XF the format is based on.
        cellParents.push(
          record.payload.length >= 2 ? new XlsbReader(record.payload, 0, part).readUint16() : 0
        );
        if (record.payload.length < XF_FILL_OFFSET + 2) {
          numberFormats.push(undefined);
          numberFormatIds.push(undefined);
          fonts.push(undefined);
          fills.push(undefined);
          borders.push(undefined);
          alignments.push(undefined);
          protections.push(undefined);
          xfFlags.push(undefined);
          break;
        }
        const id = new XlsbReader(record.payload, XF_FORMAT_OFFSET, part).readUint16();
        const format = formatById(id);
        noteDangling("cellXfs", numberFormats.length, id, format);
        // `General` is normalised to "no format". Reporting the string instead would be more
        // literal and worse: every caller would have to compare against a magic value to answer
        // the only question they have — is there a format to apply — and the round trip through
        // `CellFormatTable`, whose index 0 *is* "no format", would stop being symmetric.
        numberFormats.push(format === "General" ? undefined : format);
        numberFormatIds.push(format === undefined && isBuiltInNumFmtId(id) ? id : undefined);
        const own = ownFacets(record.payload);
        fonts.push(own.font);
        fills.push(own.fill);
        borders.push(own.border);
        alignments.push(own.alignment);
        protections.push(own.protection);
        xfFlags.push(readXfFlags(record.payload));
        break;
      }
      default:
        break;
    }
  }

  function finish(): StyleTable {
    return {
      numberFormats,
      numberFormatIds,
      normalFormat: styleXfFormats[0],
      ...namedStyleLinks(namedStyles, styleXfFormats, cellParents),
      dxfs,
      formatById,
      fonts,
      fills,
      borders,
      // Resolved here rather than in the loop: a `BrtStyle` may precede the `BrtXF` it points at, and the
      // whole style-XF collection is known only once the part has been walked.
      namedStyles: namedStyles.map(entry => {
        const xf = styleXfs[entry.ixf] ?? {};
        return {
          name: entry.name,
          ...(entry.builtinId === undefined || entry.builtinId === 0
            ? {}
            : { builtinId: entry.builtinId }),
          ...(entry.hidden === true ? { hidden: true } : {}),
          ...(xf.numberFormat === undefined || xf.numberFormat === "General"
            ? {}
            : { numFmt: xf.numberFormat }),
          ...(xf.numberFormatId === undefined ? {} : { numberFormatId: xf.numberFormatId }),
          ...(xf.font === undefined ? {} : { font: xf.font }),
          ...(xf.fill === undefined ? {} : { fill: xf.fill }),
          ...(xf.border === undefined ? {} : { border: xf.border }),
          ...(xf.alignment === undefined ? {} : { alignment: xf.alignment }),
          ...(xf.protection === undefined ? {} : { protection: xf.protection })
        };
      }),
      alignments,
      protections,
      xfFlags,
      unmodelledFontFlags,
      dxfUnread,
      danglingFormats,
      fontTable,
      ...(fontTable[0] === undefined ? {} : { defaultFont: fontTable[0] }),
      colorsUnread,
      ...(indexedColors?.length || mruColors?.length
        ? {
            colors: {
              ...(indexedColors?.length ? { indexed: indexedColors } : {}),
              ...(mruColors?.length ? { mru: mruColors } : {})
            }
          }
        : {})
    };
  }

  return { add, finish };
}

/**
 * Intern the five facets an owner carries, whichever kind of owner it is.
 *
 * Cells, rows and columns reference their format identically, so they interned it identically — three
 * copies of the same five-field object literal. This is the one place that list lives now.
 */
export function internStyle(
  table: CellFormatTable,
  owner: StyleFacets,
  options?: { readonly date?: boolean }
): number {
  return table.intern(
    {
      numberFormat: owner.numberFormat,
      numberFormatId: owner.numberFormatId,
      styleName: owner.styleName,
      font: owner.font,
      fill: owner.fill,
      border: owner.border,
      alignment: owner.alignment,
      protection: owner.protection,
      xfFlags: owner.xfFlags
    },
    options
  );
}

/** The formatting a single cell asks for. Any subset may be present. */
export interface InternedFormat {
  readonly numberFormat?: string | undefined;
  /** A built-in number-format id with no format code, written as it is; ignored beside a {@link numberFormat}. */
  readonly numberFormatId?: number | undefined;
  /** The named cell style the format is based on, which it takes what it leaves out from. */
  readonly styleName?: string | undefined;
  /**
   * The style XF the format is based on — 0, the Normal style, or a named style's — once interned. Written as the
   * cell XF's `ixfParent`.
   */
  readonly parent?: number | undefined;
  readonly font?: Partial<Font> | undefined;
  readonly fill?: Fill | undefined;
  readonly border?: Partial<Borders> | undefined;
  readonly alignment?: Partial<Alignment> | undefined;
  readonly protection?: Partial<Protection> | undefined;
  /** `quotePrefix` and `pivotButton`: `f123Prefix` and `fSxButton`. */
  readonly xfFlags?: XfFlags | undefined;
}

/**
 * Cell formats being accumulated while worksheets are written.
 *
 * A cell references formatting by index, so the table has to exist before the worksheets that
 * point into it — but its contents are only known once every cell has been visited. Interning as
 * the cells are written and serialising afterwards is what resolves that, and it is why index 0 is
 * reserved: a cell with no format must be able to say so without an entry.
 *
 * Three tables are interned, not one, because that is how the format stores them: a `BrtXF` holds
 * *indices* into the number-format, font and fill tables, so two cells that share a font but
 * differ in number format share the font entry. Interning the triple as an opaque key instead
 * would duplicate the font, which for a workbook that bolds a column and formats half of it is
 * the difference between two font records and one per cell.
 */
export class CellFormatTable {
  /** One entry per cell-format index. Index 0 is the default everything. */
  private readonly xfs: InternedFormat[] = [{}];
  /** The facets of index 0 when {@link setDefaults} gave it some, which a format leaving one out has. */
  private defaultSets: InternedFormat | undefined;
  /**
   * The facets the Normal style sets when {@link setDefaults} gave it some: every cell format's parent, so a plain one
   * of those — or of {@link defaultSets} — is a facet of its own and not "no format".
   */
  private normalSets: InternedFormat | undefined;
  /** The named styles {@link setDefaults} was given, by `excelNameKey`: their style XF, and their facets. */
  private readonly namedSets = new Map<
    string,
    { readonly parent: number; readonly facets: InternedFormat }
  >();
  private readonly indexByKey = new Map<string, number>();

  /** Interned fonts and fills, in the order they will be written. Index 0 is the default. */
  private readonly fonts: (Partial<Font> | undefined)[] = [undefined];
  private readonly fontIndexByKey = new Map<string, number>();
  private readonly fills: (Fill | undefined)[] = [undefined];
  private readonly fillIndexByKey = new Map<string, number>();
  /** Interned borders. Index 0 is the default — no border — which every corpus workbook writes. */
  private readonly borders: (Partial<Borders> | undefined)[] = [undefined];
  private readonly borderIndexByKey = new Map<string, number>();

  /**
   * Index for a cell format, adding it if new. An empty format maps to 0. A date's format with no number format of its
   * own is a date format: the default's when that is one, as the XLSX writer gives it, else the short date 14 — without one, a
   * date opens as `45306`.
   */
  intern(format: InternedFormat, options?: { readonly date?: boolean }): number {
    const normalised = this.normalise(
      options?.date && format.numberFormat === undefined && format.numberFormatId === undefined
        ? { ...format, ...this.dateFormat(this.namedFor(format.styleName)?.facets) }
        : format
    );
    if (normalised === undefined) {
      return 0;
    }
    const { entry, key } = normalised;
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) {
      return existing;
    }
    const index = this.xfs.length;
    this.xfs.push(entry);
    this.indexByKey.set(key, index);
    this.internFacets(entry);
    return index;
  }

  /**
   * Take the formats a read found for index 0 — the format of a cell written with no format of its own, the default
   * cell format (see `StylesXform.getDefaultStyleModel`) — and for the Normal style, every cell format's parent. Only a
   * cell with no format of its own is index 0: one that states the same facets is a format of its own, as it reads,
   * and a plain facet either sets (General, no alignment) is not "no format". Before any format is interned.
   */
  setDefaults(
    cell: InternedFormat | undefined,
    normal: InternedFormat | undefined,
    /** The named styles, in the order their style XFs are written: the first is style XF 1. */
    named: readonly (InternedFormat & { readonly name: string })[] = []
  ): void {
    if (this.xfs.length > 1) {
      return;
    }
    this.normalSets = normal === undefined ? undefined : this.normalise(normal)?.entry;
    named.forEach((style, index) => {
      const key = excelNameKey(style.name);
      if (!this.namedSets.has(key)) {
        this.namedSets.set(key, { parent: index + 1, facets: this.normalise(style)?.entry ?? {} });
      }
    });
    const normalised = cell === undefined ? undefined : this.normalise(cell);
    if (normalised !== undefined) {
      this.xfs[0] = normalised.entry;
      this.internFacets(normalised.entry);
      this.defaultSets = normalised.entry;
    }
  }

  /** The number format a date takes when it has none of its own — see {@link intern}. */
  private dateFormat(
    named: InternedFormat | undefined
  ): Pick<InternedFormat, "numberFormat" | "numberFormatId"> {
    const inherited = named ?? this.defaultSets;
    const taken = inheritedNumberFormat(
      inherited && { code: inherited.numberFormat, builtInId: inherited.numberFormatId },
      true
    );
    return taken === undefined
      ? { numberFormatId: SHORT_DATE_NUM_FMT_ID }
      : { numberFormat: taken.code, numberFormatId: taken.builtInId };
  }

  /** The named style `name` names, among those {@link setDefaults} was given. */
  private namedFor(
    name: string | undefined
  ): { readonly parent: number; readonly facets: InternedFormat } | undefined {
    return name === undefined ? undefined : this.namedSets.get(excelNameKey(name));
  }

  /**
   * `format` as an entry of the table, or `undefined` for "no format" — index 0. A format takes what it leaves out from
   * the one it is based on: its named style's, else the default cell format's (`inherited-format.ts`, as the XLSX
   * writer does).
   */
  private normalise(format: InternedFormat): { entry: InternedFormat; key: string } | undefined {
    const named = this.namedFor(format.styleName);
    // What the format inherits, and what its parent style XF holds: a named style is a root format, so what it leaves
    // out is plain, where a format based on the Normal style has the default's.
    const inherited = named?.facets ?? this.defaultSets;
    const parentHolds = named?.facets ?? this.defaultSets ?? this.normalSets;
    const normal = named === undefined ? this.normalSets : undefined;
    const numberFormat =
      format.numberFormat === "General" &&
      parentHolds?.numberFormat === undefined &&
      parentHolds?.numberFormatId === undefined &&
      normal?.numberFormat === undefined &&
      normal?.numberFormatId === undefined
        ? undefined
        : (format.numberFormat ?? undefined);
    const numberFormatId =
      format.numberFormat === undefined ? (format.numberFormatId ?? undefined) : undefined;
    // An empty facet is "no format", unless what the format inherits sets that facet: then it is the plain one.
    const keepPlain = <K extends "font" | "border" | "alignment" | "protection">(
      facet: K
    ): InternedFormat[K] => {
      const value = format[facet];
      return value === undefined ||
        (isEmptyObject(value) &&
          parentHolds?.[facet] === undefined &&
          normal?.[facet] === undefined)
        ? undefined
        : value;
    };
    const entry: { -readonly [K in keyof InternedFormat]: InternedFormat[K] } = {
      numberFormat,
      numberFormatId,
      font: keepPlain("font"),
      fill: format.fill,
      border: keepPlain("border"),
      alignment: keepPlain("alignment"),
      protection: keepPlain("protection"),
      xfFlags: format.xfFlags
    };
    const own =
      entry.xfFlags !== undefined ||
      entry.numberFormat !== undefined ||
      entry.numberFormatId !== undefined ||
      INHERITED_FACETS.some(facet => entry[facet] !== undefined);
    if (!own && named === undefined) {
      return undefined;
    }
    if (inherited !== undefined) {
      if (entry.numberFormat === undefined && entry.numberFormatId === undefined) {
        const taken = inheritedNumberFormat(
          { code: inherited.numberFormat, builtInId: inherited.numberFormatId },
          false
        );
        entry.numberFormat = taken?.code;
        entry.numberFormatId = taken?.builtInId;
      }
      for (const facet of INHERITED_FACETS) {
        if (entry[facet] === undefined) {
          (entry as Record<string, unknown>)[facet] = inherited[facet];
        }
      }
    }
    if (named !== undefined) {
      entry.parent = named.parent;
    }
    return this.keyed(entry);
  }

  private keyed(entry: InternedFormat): { entry: InternedFormat; key: string } {
    const {
      numberFormat,
      numberFormatId,
      font,
      fill,
      border,
      alignment,
      protection,
      parent,
      xfFlags
    } = entry;
    // Keys are structural. `JSON.stringify` is stable enough here because every value comes from
    // the same builder in the same field order, and a key collision would only cost a duplicate
    // entry rather than a wrong one.
    const key = JSON.stringify([
      numberFormat ?? numberFormatId ?? null,
      font ?? null,
      fill ?? null,
      border ?? null,
      alignment ?? null,
      protection ?? null,
      parent ?? 0,
      xfFlags ?? null
    ]);
    return {
      entry: {
        numberFormat,
        numberFormatId,
        font,
        fill,
        border,
        alignment,
        protection,
        parent,
        xfFlags
      },
      key
    };
  }

  private internFacets({ font, fill, border }: InternedFormat): void {
    if (font !== undefined) {
      this.internInto(this.fonts, this.fontIndexByKey, font);
    }
    if (fill !== undefined) {
      this.internInto(this.fills, this.fillIndexByKey, fill);
    }
    if (border !== undefined) {
      this.internInto(this.borders, this.borderIndexByKey, border);
    }
  }

  /** True when nothing but the default format was used, so no styles part is needed. */
  get isEmpty(): boolean {
    return this.xfs.length === 1;
  }

  get entries(): readonly InternedFormat[] {
    return this.xfs;
  }

  /** Font table as it will be written. Index 0 is the default font. */
  get fontEntries(): readonly (Partial<Font> | undefined)[] {
    return this.fonts;
  }

  /** Fill table as it will be written, excluding the two mandatory entries that precede it. */
  get fillEntries(): readonly (Fill | undefined)[] {
    return this.fills;
  }

  /** Border table as it will be written. Index 0 is the default, no border. */
  get borderEntries(): readonly (Partial<Borders> | undefined)[] {
    return this.borders;
  }

  /** Index of an interned border within {@link borderEntries}. */
  borderIndex(border: Partial<Borders> | undefined): number {
    return border === undefined ? 0 : (this.borderIndexByKey.get(JSON.stringify(border)) ?? 0);
  }

  /** Index of an interned font within {@link fontEntries}. */
  fontIndex(font: Partial<Font> | undefined): number {
    return font === undefined ? 0 : (this.fontIndexByKey.get(JSON.stringify(font)) ?? 0);
  }

  /**
   * Index of an interned fill, offset past the two mandatory entries.
   *
   * Excel writes `none` and `gray125` first in every workbook, and a cell fill therefore cannot
   * be index 0 or 1. Folding the offset in here rather than at each call site is what keeps the
   * two tables from drifting apart.
   */
  fillIndex(fill: Fill | undefined): number {
    if (fill === undefined) {
      return 0;
    }
    const index = this.fillIndexByKey.get(JSON.stringify(fill));
    return index === undefined || index === 0 ? 0 : index - 1 + MANDATORY_FILL_PATTERNS.length;
  }

  private internInto<T>(table: (T | undefined)[], keys: Map<string, number>, value: T): number {
    const key = JSON.stringify(value);
    const existing = keys.get(key);
    if (existing !== undefined) {
      return existing;
    }
    const index = table.length;
    keys.set(key, index);
    table.push(value);
    return index;
  }

  /**
   * Intern a font on its own and return its `ifnt`.
   *
   * Rich text needs this: a `StrRun` names its font by index into the same `BrtFont` collection the cell
   * formats index, so a run's font has to be in *that* table and not a second one. Without it a rich string
   * could only refer to fonts some cell happened to use, which is why rich text was reported as unwritable
   * rather than approximated.
   *
   * An empty or absent font is index 0, the default — which is what a run with no formatting of its own means.
   */
  internFont(font: Partial<Font> | undefined): number {
    return font === undefined || isEmptyObject(font)
      ? 0
      : this.internInto(this.fonts, this.fontIndexByKey, font);
  }
}

/**
 * Serialise `xl/styles.bin`.
 *
 * Every collection is emitted even when empty, because Excel requires the containers to be
 * present and in this order — fonts, fills, borders, then the format tables that index them.
 * The counts on the `Begin` records are what the validator checks against the entries that
 * follow.
 */
export interface WriteStylesOptions {
  /** What a theme or palette colour shows, cached beside it in every `BrtColor` — see `xlsb/color.ts`. */
  readonly resolveColor: ColorResolver;
  /** The workbook's default font, written as font 0. */
  readonly defaultFont?: Partial<Font>;
  readonly namedStyles?: readonly NamedStyleLike[];
  readonly dxfs?: readonly Partial<Style>[];
  /** The Normal style's format, when it is not the plain one; its facets must already be in `table`. */
  readonly normal?: InternedFormat;
  /** The workbook's palette and recently used colours, as read. */
  readonly colors?: StyleSheetColors;
}

export function writeStyles(table: CellFormatTable, options: WriteStylesOptions): Uint8Array {
  const {
    resolveColor,
    defaultFont: bookDefaultFont,
    namedStyles = [],
    dxfs = [],
    normal,
    colors
  } = options;
  const records: { id: number; payload?: Uint8Array }[] = [];
  const record = (name: string, payload?: Uint8Array): void => {
    records.push({ id: requireRecordSpec(name).id, payload });
  };
  const count = (value: number): Uint8Array => new BinaryWriter().writeUint32(value).toUint8Array();

  record("BrtBeginStyleSheet");

  // Custom formats, numbered from the first id the built-ins leave free.
  const custom = [...table.entries.entries()].filter(
    (entry): entry is [number, InternedFormat & { numberFormat: string }] =>
      entry[1].numberFormat !== undefined
  );
  const formatIdByIndex = new Map<number, number>();
  const idByFormat = new Map<string, number>();
  // A built-in id kept because it has no code is its own identifier, and needs no `BrtFmt`.
  table.entries.forEach((entry, index) => {
    if (entry.numberFormatId !== undefined) {
      formatIdByIndex.set(index, entry.numberFormatId);
    }
  });
  for (const [index, entry] of custom) {
    // Two cells with the same format string but different fonts are two XFs and one `BrtFmt`.
    // A built-in code resolves to its reserved identifier and contributes no `BrtFmt`.
    const builtIn = builtinNumberFormatId(entry.numberFormat);
    if (builtIn !== undefined) {
      formatIdByIndex.set(index, builtIn);
      continue;
    }
    let id = idByFormat.get(entry.numberFormat);
    if (id === undefined) {
      id = FIRST_CUSTOM_FORMAT_ID + idByFormat.size;
      idByFormat.set(entry.numberFormat, id);
    }
    formatIdByIndex.set(index, id);
  }
  // A named style's format has to reach the same table, or its style XF points at an id no `BrtFmt`
  // declares — which is a format Excel resolves to `General`, silently. A differential format's `ifmt` is
  // bound by the same rule.
  const declare = (code: string | undefined): void => {
    if (
      code !== undefined &&
      code !== "General" &&
      builtinNumberFormatId(code) === undefined &&
      !idByFormat.has(code)
    ) {
      idByFormat.set(code, FIRST_CUSTOM_FORMAT_ID + idByFormat.size);
    }
  };
  for (const named of namedStyles) {
    declare(named.numFmt);
  }
  for (const dxf of dxfs) {
    declare(numFmtCode(dxf.numFmt));
  }
  const formatIdOf = (code: string): number =>
    code === "General" ? 0 : (builtinNumberFormatId(code) ?? idByFormat.get(code) ?? 0);
  const formatIdOfFacets = (facets: InternedFormat | undefined): number =>
    facets?.numberFormat !== undefined
      ? formatIdOf(facets.numberFormat)
      : (facets?.numberFormatId ?? 0);
  // Omitted when there is nothing in it. Excel writes no `BrtBeginFmts` at all for a workbook with only
  // built-in number formats — verified across eight styles parts it produced — while this wrote an empty
  // collection. The same distinction as `BrtBeginColInfos`, which is noted in the record table for the same
  // reason: whether a collection-begin record appears when empty is per record and cannot be generalised.
  const hasFormats = idByFormat.size > 0;
  if (hasFormats) {
    record("BrtBeginFmts", count(idByFormat.size));
  }
  for (const [format, id] of idByFormat) {
    record(
      "BrtFmt",
      concatUint8Arrays([
        new BinaryWriter().writeUint16(id).toUint8Array(),
        encodeWideString(format)
      ])
    );
  }
  if (hasFormats) {
    record("BrtEndFmts");
  }

  // Excel expects these collections to exist. A workbook with no explicit font still has one,
  // and a reader that indexes into an absent table has nothing to index into.
  const fonts = table.fontEntries;
  record("BrtBeginFonts", count(fonts.length));
  record("BrtFont", defaultFont(bookDefaultFont, resolveColor));
  for (const font of fonts.slice(1)) {
    record("BrtFont", encodeFont(font ?? {}, resolveColor));
  }
  record("BrtEndFonts");

  const fills = table.fillEntries;
  record("BrtBeginFills", count(MANDATORY_FILL_PATTERNS.length + fills.length - 1));
  for (const pattern of MANDATORY_FILL_PATTERNS) {
    record("BrtFill", mandatoryFill(pattern));
  }
  for (const fill of fills.slice(1)) {
    record("BrtFill", encodeFill(fill, resolveColor));
  }
  record("BrtEndFills");

  // The default — 51 zero bytes — then one per interned border. Index 0 has to be the default because a
  // cell format with no border points at it, which is what every corpus workbook does.
  const borders = table.borderEntries;
  record("BrtBeginBorders", count(borders.length));
  for (const border of borders) {
    record("BrtBorder", encodeBorder(border, resolveColor));
  }
  record("BrtEndBorders");

  // The style XFs a named style points at. One, for `Normal`.
  // One style XF per named style, plus `Normal` at index 0. `BrtStyle.ixf` indexes *this* collection —
  // not the cell XFs — so the two have to be written together and in the same order.
  //
  // The facets each style asks for are interned into the same font, fill and border tables the cells
  // use, which is why this runs after them: a named style that bolds its text shares the bold font
  // record with any cell that does, rather than adding a second.
  record("BrtBeginCellStyleXFs", count(1 + namedStyles.length));
  // Every cell format's parent, so what each says it overrides is measured against it.
  const normalIndices = {
    formatId: formatIdOfFacets(normal),
    fontIndex: table.fontIndex(normal?.font),
    fillIndex: table.fillIndex(normal?.fill),
    borderIndex: table.borderIndex(normal?.border)
  };
  record(
    "BrtXF",
    cellFormat({
      parent: 0xffff,
      ...normalIndices,
      alignment: normal?.alignment,
      protection: normal?.protection
    })
  );
  // Each style XF's indices, by its position: what a cell XF based on it is measured against (`cellFormat`).
  const styleXfIndices = [
    normalIndices,
    ...namedStyles.map(named => ({
      // Built-in first, then this part's own `BrtFmt` table — the same resolution the cell formats use.
      // Looking only in `idByFormat` left a named style whose format is a reserved code pointing at
      // identifier 0, which is `General`: the style kept its font and lost its number format.
      formatId:
        named.numFmt === undefined
          ? (writtenNumFmtId(named) ?? 0)
          : (builtinNumberFormatId(named.numFmt) ?? idByFormat.get(named.numFmt) ?? 0),
      fontIndex: table.fontIndex(named.font),
      fillIndex: table.fillIndex(named.fill),
      borderIndex: table.borderIndex(named.border)
    }))
  ];
  namedStyles.forEach((named, index) => {
    record(
      "BrtXF",
      cellFormat({
        // **`0xFFFF` — a style XF has no parent.** `ixfParent` is an index into *this* collection, and this wrote
        // 0 on the reasoning that a named style inherits from `Normal`. That reasoning is about the style
        // hierarchy, not about this field: a `BrtXF` in `BrtBeginCellStyleXFs` is a *root* format, and 0xFFFF is
        // how the record says so. Excel writes 0xFFFF for every one of them.
        //
        // The cost was the whole styles part. Forty-eight of forty-nine style XFs claimed style XF 0 as their
        // parent, and Excel answered `Removed Records: Style from /xl/styles.bin part (Styles)` — it discarded
        // every named style in the workbook. Note *which* records it named: the fault was in the XFs and the
        // symptom was in the Styles that index them, which is why reading the message literally led nowhere for
        // several rounds.
        //
        // A cell XF is the opposite case: it genuinely inherits from a style XF — 0, `Normal`, or the named style
        // it names (`InternedFormat.parent`).
        parent: 0xffff,
        ...styleXfIndices[index + 1]!,
        alignment: named.alignment,
        protection: named.protection
      })
    );
  });
  record("BrtEndCellStyleXFs");

  record("BrtBeginCellXFs", count(table.entries.length));
  table.entries.forEach((entry, index) => {
    record(
      "BrtXF",
      cellFormat({
        parent: entry.parent ?? 0,
        formatId: formatIdByIndex.get(index) ?? 0,
        parentIndices: styleXfIndices[entry.parent ?? 0] ?? normalIndices,
        fontIndex: table.fontIndex(entry.font),
        fillIndex: table.fillIndex(entry.fill),
        borderIndex: table.borderIndex(entry.border),
        alignment: entry.alignment,
        protection: entry.protection,
        xfFlags: entry.xfFlags
      })
    );
  });
  record("BrtEndCellXFs");

  record("BrtBeginStyles", count(1 + namedStyles.length));
  record("BrtStyle", normalStyle());
  namedStyles.forEach((named, index) => {
    record("BrtStyle", namedStyle(named, index + 1));
  });
  record("BrtEndStyles");

  // The differential formats a conditional-formatting rule's `dxfId` indexes. **After the styles, and always**
  // — both of which this had wrong. It wrote them before `BrtBeginStyles`, with a comment asserting that is
  // where the grammar puts them, and omitted the collection when empty. Excel puts
  // `Styles → DXFs → TableStyles` and writes `BrtBeginDXFs` with a count of zero when there are none, in every
  // styles part it produced.
  // **Encoded before the count is written**, because the declared count has to match the records that follow.
  // An empty `BrtDXF` — "a differential format that changes nothing" — makes Excel discard the whole collection,
  // so one is never written. On the workbook path this skips nothing: `collectDxfs` gives a style an index only
  // if it encodes, precisely because skipping one *here* would shift every later `dxfId` onto its neighbour.
  const encodedDxfs = dxfs
    .map(style => encodeDxf(style, formatIdOf).payload)
    .filter((payload): payload is Uint8Array => payload !== undefined);
  record("BrtBeginDXFs", count(encodedDxfs.length));
  for (const payload of encodedDxfs) {
    record("BrtDXF", payload);
  }
  record("BrtEndDXFs");

  // The default table and PivotTable style names. Excel writes this collection unconditionally; nothing here
  // wrote it at all, and a `BrtTableStyleClient` in a PivotTable view names a style this is where you declare.
  record("BrtBeginTableStyles", tableStyles());
  record("BrtEndTableStyles");

  writeColorPalette(record, colors, resolveColor);

  record("BrtEndStyleSheet");
  return encodeBiffRecords(records);
}

function byteHex(value: number): string {
  return value.toString(16).padStart(2, "0").toUpperCase();
}

/** Most recently used colours `MRUCOLORS` holds ([MS-XLSB] 2.1.7.50: `1*10BrtMRUColor`). */
const MAX_MRU_COLORS = 10;

/**
 * The `COLORPALETTE` of {@link writeStyles}, as Excel writes it: a palette of exactly 64 `BrtIndexedColor` — the
 * grammar allows no other count, so one read with fewer is completed from the default palette, which is what the
 * missing entries meant — then up to ten recently used colours. Nothing for a workbook with neither.
 */
function writeColorPalette(
  record: (name: string, payload?: Uint8Array) => void,
  colors: StyleSheetColors | undefined,
  resolveColor: ColorResolver
): void {
  const indexed = colors?.indexed ?? [];
  const mru = (colors?.mru ?? []).slice(0, MAX_MRU_COLORS);
  if (indexed.length === 0 && mru.length === 0) {
    return;
  }
  record("BrtBeginColorPalette");
  if (indexed.length > 0) {
    record("BrtBeginIndexedColors");
    for (let index = 0; index < PALETTE_SIZE; index++) {
      const read = indexed[index];
      const rgb = (read === undefined ? undefined : rgbOfHex(read)) ?? defaultIndexedColor(index)!;
      const value = Number.parseInt(rgb, 16);
      record(
        "BrtIndexedColor",
        new Uint8Array([(value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff, 0xff])
      );
    }
    record("BrtEndIndexedColors");
  }
  if (mru.length > 0) {
    record("BrtBeginMRUColors");
    for (const color of mru) {
      record("BrtMRUColor", encodeColor(color, resolveColor));
    }
    record("BrtEndMRUColors");
  }
  record("BrtEndColorPalette");
}

/** The entries of `BrtBeginIndexedColors`: indexes 0–63. */
const PALETTE_SIZE = 64;

/**
 * A `BrtXF`: sixteen bytes.
 *
 * The fields left at zero are alignment, protection, rotation, indentation and the border index —
 * every one of them a default, which is honest about what is being written rather than filling
 * them with plausible-looking values. `0x1010` in the flag word is what Excel writes there in
 * every cell format across the reference corpus.
 *
 * Exported for `scripts/generate-themed-xlsb.ts`, which builds its fixture's formats with it so they are the ones
 * this writer produces.
 */
export function cellFormat(options: {
  parent: number;
  formatId: number;
  fontIndex: number;
  fillIndex: number;
  borderIndex?: number;
  alignment?: Partial<Alignment> | undefined;
  protection?: Partial<Protection> | undefined;
  xfFlags?: XfFlags | undefined;
  /**
   * The parent's own indices, for a cell format: a facet held differently from it is one the format overrides, even
   * at index 0 — General, the first font — as [MS-OI29500] §18.8.45 has `cellXfs` say. Absent for a root format.
   */
  parentIndices?: {
    readonly formatId: number;
    readonly fontIndex: number;
    readonly fillIndex: number;
    readonly borderIndex: number;
  };
}): Uint8Array {
  // `xfGrbitAtr` says which attributes this format overrides rather than inheriting from its
  // parent. Excel sets it, and it is not decorative: in `issues.xlsb` bit 0 appears on exactly
  // the formats with a number format and bit 1 on exactly those with a font, which is how the
  // field was identified. Writing zero here while setting the fields it describes would produce a
  // format whose own mask contradicts it.
  let overrides = 0;
  const parent = options.parentIndices;
  const borderIndex = options.borderIndex ?? 0;
  if (options.formatId !== 0 || (parent !== undefined && options.formatId !== parent.formatId)) {
    overrides |= ATTRIBUTE_MASK.numberFormat;
  }
  if (options.fontIndex !== 0 || (parent !== undefined && options.fontIndex !== parent.fontIndex)) {
    overrides |= ATTRIBUTE_MASK.font;
  }
  if (options.fillIndex !== 0 || (parent !== undefined && options.fillIndex !== parent.fillIndex)) {
    overrides |= ATTRIBUTE_MASK.fill;
  }
  if (borderIndex !== 0 || (parent !== undefined && borderIndex !== parent.borderIndex)) {
    overrides |= ATTRIBUTE_MASK.border;
  }
  if (options.alignment !== undefined) {
    overrides |= ATTRIBUTE_MASK.alignment;
  }
  if (options.protection !== undefined) {
    overrides |= ATTRIBUTE_MASK.protection;
  }

  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(options.parent)
      .writeUint16(options.formatId)
      .writeUint16(options.fontIndex)
      .writeUint16(options.fillIndex)
      // `ixBorder`. This was a hard zero — "the one table whose layout the corpus does not establish" —
      // which is why a border a caller asked for vanished. MS-XLSB 2.4.314 establishes it.
      .writeUint16(options.borderIndex ?? 0)
      .toUint8Array(),
    encodeAlignmentAndProtection(options.alignment, options.protection, overrides, options.xfFlags)
  ]);
}

function isEmptyObject(value: object | undefined): boolean {
  return value === undefined || Object.keys(value).length === 0;
}

/** The `Normal` named style every workbook has. */
/**
 * A named cell style: `BrtStyle` — MS-XLSB 2.4.809.
 *
 * ```text
 * ixf          u32   index into the BrtBeginCellStyleXFs collection
 * grbitObj1    u16   StyleFlags
 * iStyBuiltIn  u8    nonzero for a built-in style
 * iLevel       u8    only read when iStyBuiltIn is 1 or 2
 * stName       CellStyleName
 * ```
 *
 * **`iLevel` is 0 unless the style is an outline style, and `0xFF` costs the whole collection.** The comment
 * here used to claim `0xFF` was "what Excel writes"; Excel writes `0`, verified against a workbook it repaired:
 * `BrtStyle` came back as `00 00 00 00 01 00 00 00 …` for `Normal` and `01 00 00 00 01 00 08 00 …` for
 * `Hyperlink`, both with a zero in this byte. The field is an outline *level*, so `0xFF` is not "not
 * applicable" — it is level 255, and Excel answered `Removed Records: Style from /xl/styles.bin`, discarding
 * every named style in the workbook.
 *
 * Only `iStyBuiltIn` 1 and 2 — `RowLevel_n` and `ColLevel_n` — read this field at all, so a level is written
 * only for those and every other style gets 0.
 *
 * **The same defect lived in two encoders and was fixed in one.** `cellStyleRecord` further down had its `0xFF`
 * corrected earlier in the same session; this one kept it, and this is the one the built-in styles go through.
 * Two writers for one record is why a fix can look complete and change nothing.
 */
function namedStyle(named: NamedStyleLike, xfIndex: number): Uint8Array {
  const builtin = named.builtinId ?? 0;
  // `fBuiltIn` MUST be 1 whenever `iStyBuiltIn` is nonzero — the specification makes that a MUST, so the
  // two are derived from one value rather than set independently.
  let flags = builtin === 0 ? 0 : STYLE_FLAG_BUILT_IN;
  flags |= named.hidden === true ? STYLE_FLAG_HIDDEN : 0;
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint32(xfIndex)
      .writeUint16(flags)
      .writeUint8(builtin)
      // The outline level, meaningful only for `RowLevel_n` (1) and `ColLevel_n` (2).
      .writeUint8(builtin === 1 || builtin === 2 ? (named.outlineLevel ?? 0) : 0)
      .toUint8Array(),
    encodeWideString(named.name)
  ]);
}

/**
 * Which named style each cell format is based on, and each named style's format. A cell format's `ixfParent` indexes
 * the style XFs a `BrtStyle` names; the Normal style (built-in 0) is every format's base and names none.
 */
function namedStyleLinks(
  namedStyles: readonly { name: string; ixf: number; builtinId?: number }[],
  styleXfFormats: readonly (Partial<Style> | undefined)[],
  cellParents: readonly number[]
): Pick<StyleTable, "styleNames" | "namedFormats"> {
  const nameByXf = new Map<number, string>();
  const namedFormats = new Map<string, Partial<Style>>();
  for (const named of namedStyles) {
    if (named.builtinId === 0 || nameByXf.has(named.ixf)) {
      continue;
    }
    nameByXf.set(named.ixf, named.name);
    namedFormats.set(excelNameKey(named.name), styleXfFormats[named.ixf] ?? {});
  }
  return { styleNames: cellParents.map(parent => nameByXf.get(parent)), namedFormats };
}

/** Read a `BrtStyle`. Returns the name and the style-XF index it points at. */
function readNamedStyle(
  payload: Uint8Array,
  part: string
): { name: string; ixf: number; builtinId?: number; hidden?: boolean } | undefined {
  try {
    const reader = new XlsbReader(payload, 0, part);
    const ixf = reader.readUint32();
    const flags = reader.readUint16();
    const builtinId = reader.readUint8();
    reader.readUint8(); // iLevel
    const name = readWideString(reader, part);
    if (name === "" || name === "Normal") {
      // `Normal` is the default every workbook carries and not a style a caller defined.
      return undefined;
    }
    return {
      name,
      ixf,
      ...(builtinId === 0 ? {} : { builtinId }),
      ...((flags & STYLE_FLAG_HIDDEN) !== 0 ? { hidden: true } : {})
    };
  } catch {
    return undefined;
  }
}

/** `StyleFlags.fBuiltIn`. */
const STYLE_FLAG_BUILT_IN = 0x01;
/** `StyleFlags.fHidden` — hidden from Excel's Cell Styles gallery. */
const STYLE_FLAG_HIDDEN = 0x02;

/** A named cell style, as the model holds it. */
export interface NamedStyleLike {
  readonly name: string;
  readonly font?: Partial<Font>;
  readonly fill?: Fill;
  readonly border?: Partial<Borders>;
  readonly alignment?: Partial<Alignment>;
  readonly protection?: Partial<Protection>;
  readonly numFmt?: string;
  /** On a read, a built-in number-format id with no code — see `num-fmt-id.ts`. */
  readonly numberFormatId?: number;
  readonly builtinId?: number;
  readonly hidden?: boolean;
  /**
   * The outline level a `RowLevel_n`/`ColLevel_n` built-in style applies to.
   *
   * Only those two built-ins read it; every other style writes 0. Modelled because the field exists and a
   * workbook using outline styles has a level to carry — not because anything sets it yet.
   */
  readonly outlineLevel?: number;
}

function normalStyle(): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter()
      .writeUint32(0) // ixf
      .writeUint16(1) // grbitObj
      .writeUint8(0) // iStyBuiltIn
      // `iLevel` — the outline level a `RowLevel_n`/`ColLevel_n` built-in style applies to. `Normal` has none,
      // and Excel writes 0. This wrote `0xff`, reading the field as "not applicable"; the field is an outline
      // level, and 255 is not one.
      .writeUint8(0) // iLevel
      .toUint8Array(),
    encodeWideString("Normal")
  ]);
}

/**
 * `BrtBeginTableStyles` — the count of custom table styles, then the two default style names.
 *
 * Zero custom styles: nothing here defines one. The names are the defaults Excel writes, and the PivotTable
 * one is what `BrtTableStyleClient` in a pivot view refers to.
 */
function tableStyles(): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter().writeUint32(0).toUint8Array(),
    encodeWideString(DEFAULT_TABLE_STYLE),
    encodeWideString(DEFAULT_PIVOT_STYLE)
  ]);
}

const DEFAULT_TABLE_STYLE = "TableStyleMedium2";
const DEFAULT_PIVOT_STYLE = "PivotStyleLight16";
