/**
 * WorkbookReader - Browser Streaming Workbook Reader
 *
 * This module contains the full shared implementation for the streaming
 * workbook reader and a browser-compatible `WorkbookReader` that buffers
 * waiting worksheets in memory.
 *
 * Node.js uses `workbook-reader.ts`, which extends the same base implementation
 * with filesystem-specific features (filename input + temp-file buffering).
 */

import { ArchiveFileTooLargeError } from "@archive/core/errors";
import type { RandomAccessReader } from "@archive/io/random-access";
import { createParse } from "@archive/unzip/stream";
import type { ZipEntry } from "@archive/unzip/stream";
import { themeXmlColors } from "@excel/chart/render/workbook-theme";
import { keptAttributesOf, type KeptAttributes } from "@excel/core/kept-attributes";
import { ExcelFileError, ExcelPackageError, ExcelStreamStateError } from "@excel/errors";
import type { Hyperlink } from "@excel/stream/hyperlink-reader";
import { HyperlinkReader } from "@excel/stream/hyperlink-reader";
import { WorksheetReader } from "@excel/stream/worksheet-reader";
import type { WorksheetReaderWorkbook } from "@excel/stream/worksheet-reader";
import { streamBiffRecordBatches } from "@excel/stream/xlsb-record-stream";
import type { StreamedRecord } from "@excel/stream/xlsb-record-stream";
import { XlsbWorksheetReader } from "@excel/stream/xlsb-worksheet-stream-reader";
import type {
  Color,
  Style,
  WorksheetState,
  Font,
  WorkbookProperties,
  RichText,
  CellRichTextValue
} from "@excel/types";
import { checkSchema } from "@excel/utils/arguments";
import { statedBuiltInThemeColors } from "@excel/utils/built-in-theme-colors";
import {
  compoundFileChecked,
  CompoundFileSniffer,
  containerLimitError,
  withContainerErrors
} from "@excel/utils/container-errors";
import { isExcelPartName, mainContainerOf } from "@excel/utils/conventional-part-names";
import { xlsxPartError } from "@excel/utils/file-content-errors";
import { iterateStream as iterateRawStream } from "@excel/utils/iterate-stream";
import type { IterableStreamLike } from "@excel/utils/iterate-stream";
import {
  canonicalPartName,
  getWorksheetNoFromWorksheetPath,
  getWorksheetNoFromWorksheetRelsPath,
  OOXML_PATHS
} from "@excel/utils/ooxml-paths";
import { packagePartNames } from "@excel/utils/package-part-names";
import { createPartDecoder } from "@excel/utils/part-decoder";
import type { SharedStringValue } from "@excel/utils/shared-strings";
import type { ColorResolver, StyleSheetColors } from "@excel/utils/workbook-colors";
import { colorResolver } from "@excel/utils/workbook-colors";
import { createInterpretableRecordFilter } from "@excel/xlsb/binary";
import { isRelationshipsPart, ownerOfRelationshipsPart } from "@excel/xlsx/opaque-parts";
import { RelType } from "@excel/xlsx/rel-type";
import { WorkbookXform } from "@excel/xlsx/xform/book/workbook-xform";
import { ContentTypesXform } from "@excel/xlsx/xform/core/content-types-xform";
import { MetadataXform } from "@excel/xlsx/xform/core/metadata-xform";
import { RelationshipsXform } from "@excel/xlsx/xform/core/relationships-xform";
import { createPrefixNormalizer, scanningChunks } from "@excel/xlsx/xform/namespace-prefixes";
import { parseXformStream } from "@excel/xlsx/xform/parse-xform";
import { StylesXform } from "@excel/xlsx/xform/style/styles-xform";
import { Readable, Transform, Streams } from "@stream";
import { EventEmitter } from "@utils/event-emitter";
import { s } from "@utils/schema";
import type { SchemaMatches } from "@utils/schema";
import { decodeOoxmlEscape } from "@utils/utils";
import { createYieldBudget, PACED_SLICE_LENGTH, paceChunks, runStepsPaced } from "@utils/yield";
import { SaxParser, saxStream } from "@xml/sax";
import type { XmlSaxTag } from "@xml/types";

/**
 * The binary package's fixed part paths — the `.bin` counterparts of `OOXML_PATHS`.
 *
 * Compared with the entry's part name (`canonicalPartName`), which spells `xl/SharedStrings.bin` and
 * `xl/sharedstrings.bin` as this table does. A first version had this table in lower case and compared it with the
 * name as the package spelt it, so the shared-string part was never parsed: every string cell streamed as the empty
 * string, because the index resolved against an empty table.
 */
const XLSB_PATHS = {
  workbook: "xl/workbook.bin",
  sharedStrings: "xl/sharedStrings.bin",
  styles: "xl/styles.bin"
} as const;

/**
 * A binary worksheet's number, or `undefined` when the path is not one.
 *
 * Separate from `getWorksheetNoFromWorksheetPath` because that one matches `.xml`; sharing it would mean a regex with
 * an alternation that reads as though either extension were equivalent, and they reach different decoders.
 */
function getXlsbWorksheetNo(path: string): number | undefined {
  const match = /^xl\/worksheets\/sheet(\d+)\.bin$/.exec(path);
  return match === null ? undefined : parseInt(match[1]!, 10);
}

/** What two part names are compared by: part names compare case-insensitively (OPC, ECMA-376 Part 2 §6.2.2.3). */
function partKey(name: string): string {
  return name.toLowerCase();
}

/** A part the streaming walk reads, by what it is; `sheetNo` is the number of the sheet hyperlinks belong to. */
type StreamedPartKind =
  | { readonly kind: "contentTypes" }
  | { readonly kind: "packageRels" }
  | { readonly kind: "workbookRels" }
  | { readonly kind: "workbook"; readonly container: "xlsx" | "xlsb" }
  | { readonly kind: "sharedStrings"; readonly container: "xlsx" | "xlsb" }
  | { readonly kind: "styles"; readonly container: "xlsx" | "xlsb" }
  | { readonly kind: "metadata" }
  | { readonly kind: "theme" }
  | { readonly kind: "worksheet"; readonly container: "xlsx" | "xlsb" }
  | { readonly kind: "hyperlinks"; readonly sheetNo: string };

/** The kind of a part named as Excel names it, or `undefined`. */
function streamedPartKindByName(name: string): StreamedPartKind | undefined {
  switch (name) {
    case OOXML_PATHS.contentTypes:
      return { kind: "contentTypes" };
    case OOXML_PATHS.rootRels:
      return { kind: "packageRels" };
    case OOXML_PATHS.xlWorkbookRels:
    case "xl/_rels/workbook.bin.rels":
      return { kind: "workbookRels" };
    case OOXML_PATHS.xlWorkbook:
      return { kind: "workbook", container: "xlsx" };
    case XLSB_PATHS.workbook:
      return { kind: "workbook", container: "xlsb" };
    case OOXML_PATHS.xlSharedStrings:
      return { kind: "sharedStrings", container: "xlsx" };
    case XLSB_PATHS.sharedStrings:
      return { kind: "sharedStrings", container: "xlsb" };
    case OOXML_PATHS.xlStyles:
      return { kind: "styles", container: "xlsx" };
    case XLSB_PATHS.styles:
      return { kind: "styles", container: "xlsb" };
    case OOXML_PATHS.xlMetadata:
      return { kind: "metadata" };
    default:
      break;
  }
  if (/^xl\/theme\/[^/]+\.xml$/.test(name)) {
    return { kind: "theme" };
  }
  if (getXlsbWorksheetNo(name) !== undefined) {
    return { kind: "worksheet", container: "xlsb" };
  }
  if (getWorksheetNoFromWorksheetPath(name) !== undefined) {
    return { kind: "worksheet", container: "xlsx" };
  }
  const hyperlinks = getWorksheetNoFromWorksheetRelsPath(name);
  return hyperlinks === undefined ? undefined : { kind: "hyperlinks", sheetNo: String(hyperlinks) };
}

/** The kind of a part by its declared content type — compared case-insensitively, as OPC compares them — or `undefined`. */
function streamedPartKindByContentType(contentType: string): StreamedPartKind | undefined {
  const main = mainContainerOf(contentType);
  if (main !== undefined) {
    return { kind: "workbook", container: main };
  }
  switch (contentType.toLowerCase()) {
    case "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml":
      return { kind: "worksheet", container: "xlsx" };
    case "application/vnd.ms-excel.worksheet":
      return { kind: "worksheet", container: "xlsb" };
    case "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedstrings+xml":
      return { kind: "sharedStrings", container: "xlsx" };
    case "application/vnd.ms-excel.sharedstrings":
      return { kind: "sharedStrings", container: "xlsb" };
    case "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml":
      return { kind: "styles", container: "xlsx" };
    case "application/vnd.ms-excel.styles":
      return { kind: "styles", container: "xlsb" };
    case "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetmetadata+xml":
      return { kind: "metadata" };
    case "application/vnd.openxmlformats-officedocument.theme+xml":
      return { kind: "theme" };
    default:
      return undefined;
  }
}

/** The kind of a part the workbook relates to as each type this reader reads, in a container. */
const RELATED_KIND = new Map<string, (container: "xlsx" | "xlsb") => StreamedPartKind | undefined>([
  [RelType.Worksheet, container => ({ kind: "worksheet", container })],
  [RelType.SharedStrings, container => ({ kind: "sharedStrings", container })],
  [RelType.Styles, container => ({ kind: "styles", container })],
  [RelType.Theme, () => ({ kind: "theme" })],
  // The binary metadata part is not read by a stream.
  [RelType.SheetMetadata, container => (container === "xlsx" ? { kind: "metadata" } : undefined)]
]);

/** The kinds of part whose reading can tell what a held part is. */
const TELLING_KINDS: ReadonlySet<StreamedPartKind["kind"]> = new Set([
  "contentTypes",
  "packageRels",
  "workbookRels",
  "workbook"
]);

/** The number a worksheet's own name gives it — `sheet3.xml` and `sheet3.bin` are 3 — or `undefined`. */
function ownSheetNo(part: string): number | undefined {
  return getWorksheetNoFromWorksheetPath(part) ?? getXlsbWorksheetNo(part);
}

/** What the workbook relates a part to it as: the relationship's id and type, and a worksheet's number. */
interface WorkbookRelatedPart {
  readonly id?: string;
  readonly type: string;
  readonly sheetNo?: string;
}

/** A part held until the walk can tell its kind, spooled where a waiting sheet is — under its part name. */
interface HeldEntry<TStored> {
  /** The entry's path as the package spells it. */
  readonly path: string;
  readonly stored: TStored;
}

/**
 * A held part as an entry of the package again, for the walk to read as it reads any: the stream of its spooled bytes
 * itself, so a failure reading them back reaches whatever reads the entry, and destroying the entry — a caller leaving
 * early — ends the read of the spool and releases it.
 */
function replayEntry(
  path: string,
  chunks: AsyncIterable<Uint8Array>,
  release: () => Promise<void>
): ZipEntry {
  const entry = Readable.from(chunks) as unknown as ZipEntry;
  Object.assign(entry, {
    path,
    type: "File",
    // Not read: the spool is not read back to be drained, but let go now. Destroying the entry ends a read of it that
    // began; one that never began holds nothing but the spool, released here. Nothing is left to hear a failure: the
    // release is awaited again, and reported, when the read ends.
    autodrain: () => {
      entry.on("error", ignoreErrorAfterReaderLeft).destroy();
      release().catch(ignoreErrorAfterReaderLeft);
    }
  });
  return entry;
}

/** `[Content_Types].xml`: the overrides by lower-case part name, the defaults by lower-case extension. */
export interface DeclaredContentTypes {
  readonly overrides: ReadonlyMap<string, string>;
  readonly defaults: Readonly<Record<string, string>>;
}

/** `[Content_Types].xml`'s declarations, from the part's bytes. */
async function readContentTypes(
  chunks: AsyncIterable<Uint8Array | string> | Iterable<Uint8Array | string>
): Promise<DeclaredContentTypes> {
  const parsed = await parseXformStream(new ContentTypesXform(), chunks);
  return {
    overrides: new Map(
      Object.entries(parsed?.overrides ?? {}).map(([name, type]) => [name.toLowerCase(), type])
    ),
    defaults: parsed?.defaults ?? {}
  };
}

// ============================================================================
// Types
// ============================================================================

export interface InternalWorksheetOptions {
  worksheets?: "emit" | "ignore" | "prep";
  sharedStrings?: "cache" | "emit" | "ignore";
  hyperlinks?: "cache" | "emit" | "ignore";
  /**
   * `"cache"` reads the style table, which is what tells a date from a number: with `"ignore"` (the default) a date
   * cell reads as its serial number (`43845`), and cells carry no number format. With `"cache"` each cell carries its
   * whole format, a worksheet is handed out only once the styles part and the theme it names have been read (Excel
   * writes both after the sheets), and `Workbook.resolveColor` resolves the reader's colours.
   */
  styles?: "cache" | "ignore";
  /** `"emit"` raises an `entry` event for each part of the package as it is reached; `"ignore"` (the default) does not. */
  entries?: "emit" | "ignore";
}

/**
 * A single shared-string rich-text value. Alias of the canonical
 * `CellRichTextValue` so streaming and in-memory readers agree on one model.
 */
export type SharedStringRichText = CellRichTextValue;

export type { SharedStringValue };

export interface WorkbookRelationship {
  Id: string;
  Target: string;
  Type?: string;
  TargetMode?: string;
}

export interface SheetMetadata {
  id: number;
  name: string;
  state?: WorksheetState;
  rId: string;
}

export interface WorkbookModel {
  sheets?: SheetMetadata[];
  properties?: Partial<WorkbookProperties>;
  views?: unknown[];
  definedNames?: unknown[];
}

export interface WorkbookPropertiesXform {
  model?: Partial<WorkbookProperties>;
}

export interface EntryPayload {
  type: "shared-strings" | "styles" | "workbook" | "worksheet" | "hyperlinks";
  id?: string;
}

export type ParseEventType = "shared-strings" | "worksheet" | "hyperlinks";

export interface SharedStringEvent {
  eventType: "shared-strings";
  value: { index: number; text: SharedStringValue };
}

export interface WorksheetReadyEvent<TWorksheetReader> {
  eventType: "worksheet";
  value: TWorksheetReader;
}

export interface HyperlinksEvent<THyperlinkReader> {
  eventType: "hyperlinks";
  value: THyperlinkReader;
}

export type ParseEvent<TWorksheetReader, THyperlinkReader> =
  | SharedStringEvent
  | WorksheetReadyEvent<TWorksheetReader>
  | HyperlinksEvent<THyperlinkReader>;

interface WaitingWorksheetEntry {
  eventType: "waiting-worksheet";
  /** The worksheet's part name (`canonicalPartName`), which is what the workbook's relationships bind a `<sheet>` to. */
  part: string;
  /** Which container's records the sheet holds — told by the walk, not by the part's extension. */
  isXlsb: boolean;
  entry: ZipEntry;
}

/**
 * What a spooled part is recorded as, on either platform: its part name, and whether it holds binary records — told
 * when it becomes a waiting sheet, for a part held before the walk could tell what it was.
 */
export interface StoredPart {
  part: string;
  isXlsb: boolean;
  /** Where in the package the part arrived, counted by the walk: what a waiting sheet is handed out in the order of. */
  arrival: number;
  /** Release the spool. Idempotent. */
  cleanup(): Promise<void>;
}

/** A sheet the walk held before it could tell it, which now waits for what it needs in the spool it is in. */
interface HeldWorksheetEntry<TStored> {
  eventType: "held-worksheet";
  stored: TStored;
}

/** What a streaming workbook reader accepts (all platforms). */
export type WorkbookReaderInput = Uint8Array | ArrayBuffer | Readable | ReadableStream<Uint8Array>;

export interface WorkbookReaderOptions {
  /** `"emit"` (the default) yields a reader for each worksheet; `"ignore"` skips every sheet. */
  worksheets?: "emit" | "ignore";
  /**
   * What to do with the shared-string table. `"cache"` (the default) keeps it, so cells read as their text; `"emit"`
   * raises a `shared-strings` event per string instead of keeping them; `"ignore"` skips the table.
   */
  sharedStrings?: "cache" | "emit" | "ignore";
  /**
   * What to do with each worksheet's hyperlink relationships.
   *
   * `"ignore"` (the default) skips them. `"cache"` reads them, so a worksheet reader's `hyperlinks` can be resolved
   * through `getHyperlinkTarget`. `"emit"` raises a `hyperlinks` event carrying a `HyperlinkReader`: `read()` reads it
   * after the listeners have run, and iterating the workbook reads it for you. A caller of `parse()` must `read()` it
   * before asking for the next event, as with a worksheet.
   */
  hyperlinks?: "cache" | "emit" | "ignore";
  /**
   * `"cache"` reads the style table, which is what tells a date from a number: with `"ignore"` (the default) a date
   * cell reads as its serial number (`43845`), and cells carry no number format. With `"cache"` each cell carries its
   * whole format, a worksheet is handed out only once the styles part and the theme it names have been read (Excel
   * writes both after the sheets), and `Workbook.resolveColor` resolves the reader's colours.
   */
  styles?: "cache" | "ignore";
  /** `"emit"` raises an `entry` event for each part of the package as it is reached; `"ignore"` (the default) does not. */
  entries?: "emit" | "ignore";
  /**
   * Maximum total bytes to buffer for worksheets that arrive before
   * workbook metadata / shared strings are ready.
   * Prevents memory exhaustion from malicious XLSX files with
   * adversarial ZIP entry ordering.
   * @default 256MB (268435456)
   */
  maxBufferedWorksheetBytes?: number;
  /**
   * Largest part, in bytes, the reader holds in memory: the workbook, styles,
   * shared strings, metadata and relationship parts it caches. Worksheets are
   * streamed and not subject to it. A streamed ZIP may not declare sizes up
   * front, so the bytes are counted as they inflate and the read fails with
   * `ExcelLimitExceededError` (`limit: "maxEntrySize"`) the moment a part exceeds it — the same per-part
   * bound the buffered reader applies.
   * @default 512 MiB (536870912)
   */
  maxEntrySize?: number;
  /**
   * Whether each part the reader reads is checked against the CRC-32 the package records for
   * it, failing the read on a mismatch with an `ExcelPackageError` (`reason: "damaged"`) whose
   * `cause` is the archive's `ZipCrc32MismatchError`. `[Content_Types].xml` and `_rels/.rels` are
   * always read, since they tell what the other parts are. A part it does not need — a drawing, or
   * a sheet with `worksheets: "ignore"` — is passed over without being inflated, so damage there
   * goes unseen; `Workbook.read` checks every part. Set `false` to read a damaged package as far as
   * it goes.
   * @default true
   */
  checkCrc32?: boolean;
  /**
   * The password of an encrypted workbook, as `Workbook.read` takes it. An encrypted workbook cannot be streamed —
   * its package is one encrypted stream — so it is read whole, decrypted (up to 2 GiB), and its package then read part
   * by part. Without a password it is an `ExcelEncryptedError`; with a wrong one an `ExcelDecryptionError`.
   */
  password?: string;
}

/**
 * `entry`'s bytes, failing with `ArchiveFileTooLargeError` as soon as more than
 * `limit` arrive — before a hostile part can be held in memory.
 */
function boundedPart(entry: ZipEntry, limit: number): Transform {
  let seen = 0;
  const bounded = new Transform({
    transform(
      chunk: Uint8Array | string,
      _encoding: unknown,
      callback: (err?: Error | null, data?: unknown) => void
    ) {
      seen += chunk.length;
      if (seen > limit) {
        callback(
          containerLimitError(
            new ArchiveFileTooLargeError(
              entry.path,
              `holds more than ${limit} bytes (maxEntrySize)`,
              {
                allowed: limit
              }
            )
          )
        );
        return;
      }
      callback(null, chunk);
    }
  });
  // The reader of `bounded` hears a failure through its own listener while it reads, and through `errored` if it starts
  // after the failure; once it has stopped reading, nobody is left to tell, and a forwarded error with no listener
  // would crash the process.
  bounded.on("error", ignoreErrorAfterReaderLeft);
  entry.on("error", (err: Error) => bounded.destroy(err));
  return entry.pipe(bounded);
}

function ignoreErrorAfterReaderLeft(): void {
  // See `boundedPart`
}

/**
 * Release a package the reader stopped walking — on an error, or because the caller left early.
 *
 * The archive cannot move past a part nobody reads, so leaving the part open would park the parser on it for good, and
 * with it the input: a file handle for a path, or the caller's own stream, paused behind a destination that will never
 * drain. A late failure of the part (its CRC-32 is checked only once all its bytes are through) is the parser's to
 * report, and it has been told the read is over.
 */
function abandonPackage(
  input: Readable,
  zip: ReturnType<typeof createParse>,
  entry: ZipEntry | undefined
): void {
  if (entry && !entry.destroyed) {
    entry.destroy();
  }
  input.unpipe(zip);
  input.destroy();
  zip.destroy();
}

/**
 * A part handed to a reader the caller drives.
 *
 * The caller is done with it when they ask for the next event, and its source is released then: a ZIP entry has to be
 * consumed before the archive can move to the next one, and a spooled sheet's file is deleted. Reading a part only
 * after moving past it never worked — the read stalled — so a reader whose part was released unread says so instead.
 */
interface HandedOutPart {
  readonly chunks: AsyncIterable<Uint8Array | string>;
  /**
   * Called when the caller asks for the next event. Says what is left: nothing, the whole part (never started), or
   * the rest of it (left early with a `break`).
   */
  finish(): "nothing" | "all" | "rest";
  /** Read and discard whatever is left, through the same iterator the reader used. */
  drain(): Promise<void>;
}

function handOut(source: AsyncIterable<Uint8Array | string>, what: string): HandedOutPart {
  let state: "unread" | "reading" | "done" | "left" | "skipped" = "unread";
  const iterator = source[Symbol.asyncIterator]();
  async function* chunks(): AsyncGenerator<Uint8Array | string> {
    if (state === "skipped") {
      throw new ExcelStreamStateError(
        `read ${what}`,
        "the workbook reader had already moved past it; read each part before asking for the next"
      );
    }
    state = "reading";
    try {
      // Not `yield* source`: a caller leaving early must not close the underlying iterator, because what it has not
      // read still has to be drained through it — see `drain`.
      for (let next = await iterator.next(); !next.done; next = await iterator.next()) {
        yield next.value;
      }
      state = "done";
    } finally {
      if (state !== "done") {
        state = "left";
      }
    }
  }
  return {
    chunks: chunks(),
    finish() {
      if (state === "unread") {
        state = "skipped";
        return "all";
      }
      return state === "left" ? "rest" : "nothing";
    },
    async drain() {
      while (!(await iterator.next()).done) {
        // discarded
      }
    }
  };
}

/** Let the archive move past a ZIP part the caller did not read to the end. */
async function releasePart(
  entry: ZipEntry,
  part: HandedOutPart,
  viaStream: boolean
): Promise<void> {
  const left = part.finish();
  if (left === "all" && !viaStream) {
    // Untouched: the unzipper can skip its compressed bytes without inflating them, as for any part not asked for.
    entry.autodrain();
  } else if (left !== "nothing") {
    // Partly read, or behind a stream that already holds some of it: read the rest through the reader's own iterator,
    // the path a full read takes, rather than switching the entry to a skip half-way.
    await part.drain();
  }
}

/** Constructor type for WorksheetReader/HyperlinkReader */
export interface ReaderConstructor<TReader, TWorkbook> {
  new (params: {
    workbook: TWorkbook;
    id: number;
    iterator: AsyncIterable<never>;
    options: InternalWorksheetOptions;
  }): TReader;
}

// ============================================================================
// Base Class
// ============================================================================

const readerOptionsSchema = s.object({
  worksheets: s.literal("emit", "ignore").optional(),
  sharedStrings: s.literal("cache", "emit", "ignore").optional(),
  hyperlinks: s.literal("cache", "emit", "ignore").optional(),
  styles: s.literal("cache", "ignore").optional(),
  entries: s.literal("emit", "ignore").optional(),
  // A guard that `NaN` or a negative number turned off, or made refuse every part.
  maxBufferedWorksheetBytes: s.number({ min: 0 }).optional(),
  maxEntrySize: s.number({ min: 0 }).optional(),
  checkCrc32: s.boolean().optional(),
  password: s.string().optional()
});
const _readerOptionsMatch: SchemaMatches<typeof readerOptionsSchema, WorkbookReaderOptions> = true;

/**
 * The reader's options with their defaults — `worksheets: "emit"`, `sharedStrings: "cache"`, and `"ignore"` for
 * `hyperlinks`, `styles` and `entries` — each checked against its choices. A misspelt choice was read as "ignore",
 * so `{ worksheets: "emitt" }` read no sheet and said nothing.
 */
function resolveReaderOptions(options: WorkbookReaderOptions): {
  password?: string;
  worksheets: "emit" | "ignore";
  sharedStrings: "cache" | "emit" | "ignore";
  hyperlinks: "cache" | "emit" | "ignore";
  styles: "cache" | "ignore";
  entries: "emit" | "ignore";
} {
  checkSchema("WorkbookReader", "options", readerOptionsSchema, options);
  return {
    ...options,
    worksheets: options.worksheets ?? "emit",
    sharedStrings: options.sharedStrings ?? "cache",
    hyperlinks: options.hyperlinks ?? "ignore",
    styles: options.styles ?? "ignore",
    entries: options.entries ?? "ignore"
  };
}

export abstract class WorkbookReaderBase<
  TInput,
  TWorksheetReader extends EventEmitter & {
    id?: number | string;
    name?: string;
    state?: WorksheetState;
    sheetNo?: number;
  },
  THyperlinkReader extends EventEmitter & {
    hyperlinks?: Record<string, Hyperlink>;
    read?: () => Promise<void>;
  },
  TWaitingWorksheet extends StoredPart = StoredPart
> extends EventEmitter {
  input: TInput;
  options: {
    password?: string;
    worksheets: "emit" | "ignore";
    sharedStrings: "cache" | "emit" | "ignore";
    hyperlinks: "cache" | "emit" | "ignore";
    styles: "cache" | "ignore";
    entries: "emit" | "ignore";
  };
  styles: StylesXform;
  stream?: Readable;
  sharedStrings?: SharedStringValue[];
  workbookRels?: WorkbookRelationship[];
  properties?: WorkbookPropertiesXform;
  model?: WorkbookModel;

  /** Whether xl/metadata.xml contains XLDAPR dynamic array metadata */
  hasDynamicArrayMetadata = false;
  /** Precise set of cm values (1-indexed) that map to XLDAPR metadataType */
  dynamicArrayCmIndices?: Set<number>;

  /** Maximum bytes to buffer for worksheets waiting on prerequisites. Default: 256 MB. */
  protected _maxBufferedBytes: number;
  protected _maxEntrySize: number;
  protected _checkCrc32: boolean | undefined;
  /** Running total of bytes buffered for waiting worksheets. */
  protected _totalBufferedBytes = 0;
  /** How many parts the walk has spooled — see {@link _spool}. */
  private _arrivals = 0;

  protected _hyperlinkReadersBySheetNo?: Record<string, THyperlinkReader>;

  /** What the workbook relates each part to it as, by the part's `partKey`, once its relationships are read. */
  protected _workbookRelByPart?: ReadonlyMap<string, WorkbookRelatedPart>;
  /** The package as an error names it: the file path the read was given, or `"<input>"`. */
  protected _source = "<input>";
  /** The package's part names, as the walk has met them. */
  protected _partNames = packagePartNames();
  /** `[Content_Types].xml`, once read: what tells a part's kind when its name is not the one Excel gives it. */
  protected _contentTypes?: DeclaredContentTypes;
  /** The workbook part: the one the package's relationships name, or its content type or its name says it is. */
  protected _workbookPartName?: string;
  /** Which container the workbook part is, once read. */
  protected _workbookContainer?: "xlsx" | "xlsb";
  /**
   * `_rels/.rels`, once read: the main part it names (`name`), the only part a main content type can make the workbook.
   */
  protected _packageMain?: { readonly name?: string };
  /** The binary workbook part, once read. Its presence is a prerequisite for decoding a binary sheet. */
  protected _xlsbWorkbook?: {
    readonly sheets?: readonly { name: string; state?: string; relId?: string }[];
    readonly date1904?: boolean;
    readonly workbookProperties?: KeptAttributes;
  };
  /** The binary shared-string table. `undefined` means "not seen yet", which is what defers a sheet. */
  protected _xlsbSharedStrings?: readonly string[];
  /** Number formats by style index, from `styles.bin`. */
  protected _xlsbNumberFormats?: readonly (string | undefined)[];
  /** Beside {@link _xlsbNumberFormats}: the built-in ids of the formats with no code, which a date may be. */
  protected _xlsbKeptFormatIds?: readonly (number | undefined)[];
  protected _sheetByRelId?: Record<string, SheetMetadata>;
  /**
   * The theme parts read, by lower-case path — with `styles: "cache"` only. The one the workbook relates to as its
   * theme is what its theme colours resolve against; see {@link _resolveColor}.
   */
  protected _themeParts = new Map<string, string>();
  /** Whether the styles part — XML or binary — has been read. */
  protected _stylesRead = false;
  /** `styles.bin`'s palette and recently used colours. */
  protected _xlsbColors?: StyleSheetColors;
  /** The style each cell format of `styles.bin` gives a cell, with `styles: "cache"`; by format index. */
  protected _xlsbCellStyle?: (styleIndex: number) => Partial<Style> | undefined;
  /** Whether every part of the package has been reached. */
  protected _entriesRead = false;
  /** {@link _resolveColor}'s resolver, once the parts it reads are in. */
  private _colors?: ColorResolver;
  /** The read's yield point, shared by every part so the budget counts the work of the whole read. */
  private _yieldPoint = createYieldBudget();

  /**
   * A part's chunks as a part reader is to consume them: in slices, with the event loop given a turn whenever the read
   * has worked for its budget — see `paceChunks`. Every part goes through here, so a read lets the event loop run
   * however its source delivers the data: a stored part of a workbook in memory, a sheet spooled in memory, a file.
   */
  protected _readPart(
    chunks: AsyncIterable<Uint8Array | string> | Iterable<Uint8Array | string>
  ): AsyncGenerator<Uint8Array | string> {
    return paceChunks(chunks, this._yieldPoint);
  }

  /**
   * Looks at the input's first bytes on its way to the ZIP parser — see `_parseEntries`.
   * @internal
   */
  protected _sniffer?: CompoundFileSniffer;

  /**
   * A part's (or the package's) chunks, with a damaged package — a part whose bytes do not match its CRC-32, input
   * that is not a ZIP package — reported as the buffered readers report it: an `ExcelPackageError` with the archive's
   * error as the cause.
   * @internal
   */
  protected _iterate<T = Uint8Array | string>(stream: IterableStreamLike<T>): AsyncGenerator<T> {
    return withContainerErrors(iterateRawStream(stream), () => this._sniffer?.leading);
  }

  getHyperlinkReader(sheetNo: number | string): THyperlinkReader | undefined {
    return this._hyperlinkReadersBySheetNo?.[String(sheetNo)];
  }

  getHyperlink(sheetNo: number | string, rId: string): Hyperlink | undefined {
    return this.getHyperlinkReader(sheetNo)?.hyperlinks?.[rId];
  }

  getHyperlinkTarget(sheetNo: number | string, rId: string): string | undefined {
    return this.getHyperlink(sheetNo, rId)?.target;
  }

  // Reader classes passed by subclass
  protected WorksheetReaderClass: ReaderConstructor<TWorksheetReader, WorksheetReaderWorkbook>;
  protected HyperlinkReaderClass: ReaderConstructor<THyperlinkReader, WorksheetReaderWorkbook>;

  constructor(
    input: TInput,
    options: WorkbookReaderOptions,
    WorksheetReaderClass: ReaderConstructor<TWorksheetReader, WorksheetReaderWorkbook>,
    HyperlinkReaderClass: ReaderConstructor<THyperlinkReader, WorksheetReaderWorkbook>
  ) {
    super();
    this.input = input;
    this.WorksheetReaderClass = WorksheetReaderClass;
    this.HyperlinkReaderClass = HyperlinkReaderClass;
    // Resolved first: it is what refuses an options value that is not an object, before anything reads a field of it.
    this.options = resolveReaderOptions(options);
    this._maxBufferedBytes = options.maxBufferedWorksheetBytes ?? 256 * 1024 * 1024;
    this._maxEntrySize = options.maxEntrySize ?? 512 * 1024 * 1024;
    this._checkCrc32 = options.checkCrc32;

    this.styles = new StylesXform();
    this.styles.init();
  }

  // Default implementation for the cross-platform input types
  protected _getStream(input: TInput): Readable {
    if (input instanceof Readable) {
      return input;
    }

    // A Web ReadableStream — a fetch() body, a File's stream(). The module's
    // adapter, not the class's `fromWeb`: it hands the lock back once the
    // workbook has been read or the reader is abandoned, where Node's keeps
    // it for good. It returns an instance of this entry's Readable.
    if (Streams.isReadableStream(input)) {
      return Streams.fromWebReadable(input as ReadableStream<Uint8Array>) as unknown as Readable;
    }

    let data: unknown = input;
    if (data instanceof ArrayBuffer) {
      data = new Uint8Array(data);
    }
    if (data instanceof Uint8Array) {
      return Readable.from([data]);
    }
    throw new ExcelFileError(String(input), "read", "Could not recognise input");
  }

  // Subclass implements storage strategy
  abstract _storeWaitingWorksheet(
    part: string,
    isXlsb: boolean,
    arrival: number,
    entry: ZipEntry
  ): Promise<TWaitingWorksheet>;
  /**
   * Wait until a part `_storeWaitingWorksheet` spooled is all spooled: a part past `maxBufferedWorksheetBytes`, or one
   * the package says is damaged, fails here.
   */
  abstract _storedWritten(stored: TWaitingWorksheet): Promise<void>;
  /**
   * The bytes of a spooled part, once {@link _storedWritten} has said it is all spooled — read back once, and released
   * when the read ends or is returned. A read left part-way is released by whoever holds the part (`cleanup`).
   */
  abstract _storedChunks(stored: TWaitingWorksheet): AsyncIterable<Uint8Array>;

  /** Spool a part as it arrives, numbered by its arrival. */
  private _spool(part: string, isXlsb: boolean, entry: ZipEntry): Promise<TWaitingWorksheet> {
    return this._storeWaitingWorksheet(part, isXlsb, this._arrivals++, entry);
  }

  /**
   * Read the sheets that waited for what they need, each from its spool, in the order they arrived in the package. A
   * sheet held until the walk could tell it was a sheet joins them after sheets that came after it, so they are put
   * back in that order first.
   */
  private async *_processWaitingWorksheets(
    waitingWorksheets: TWaitingWorksheet[]
  ): AsyncIterableIterator<WorksheetReadyEvent<TWorksheetReader>> {
    waitingWorksheets.sort((a, b) => a.arrival - b.arrival);
    for (const ws of waitingWorksheets) {
      // Spooling the sheet read its part through, so a damaged part fails here — reported as every reader does.
      await this._storedWritten(ws);
      const part = handOut(
        this._readPart(this._storedChunks(ws)),
        `worksheet ${this._sheetNoOf(ws.part) ?? ws.part}`
      );
      try {
        yield* ws.isXlsb
          ? this._parseXlsbWorksheet(part.chunks, ws.part)
          : this._parseWorksheet(part.chunks, ws.part);
      } finally {
        // The spool goes now, so a reader not yet read says so if it is read later rather than waiting forever.
        part.finish();
        await ws.cleanup();
      }
    }
  }

  /**
   * The input as the walk reads it, and its `[Content_Types].xml` when it can be read before the walk — see
   * {@link _contentTypesAhead}. One step, so an input that has to be opened is opened once, for both.
   */
  protected async _openInput(
    input: TInput
  ): Promise<{ readonly stream: Readable; readonly contentTypes?: DeclaredContentTypes }> {
    const contentTypes = await this._contentTypesAhead(input);
    return {
      stream: this._getStream(input),
      ...(contentTypes === undefined ? {} : { contentTypes })
    };
  }

  /**
   * `[Content_Types].xml`, read before the walk from an input that can be read anywhere — bytes here, a file too in
   * Node — so no part waits for it, wherever the package puts it. `undefined` for a stream, which only the walk can
   * read, and for input that is not a readable ZIP package: the walk reports what it is in its own terms.
   */
  protected async _contentTypesAhead(input: TInput): Promise<DeclaredContentTypes | undefined> {
    const bytes =
      input instanceof Uint8Array
        ? input
        : input instanceof ArrayBuffer
          ? new Uint8Array(input)
          : undefined;
    if (bytes === undefined) {
      return undefined;
    }
    // Loaded only for the input that reads ahead.
    const { createBufferReader } = await import("@archive/io/random-access");
    return this._contentTypesFrom(createBufferReader(bytes));
  }

  /**
   * `[Content_Types].xml`, from a package that can be read anywhere: found through the central directory, and only it
   * inflated. `undefined` for a package that cannot be read — what made it fail is met again by the walk, which
   * reports it as every reader does.
   */
  protected async _contentTypesFrom(
    reader: RandomAccessReader
  ): Promise<DeclaredContentTypes | undefined> {
    try {
      const { RemoteZipReader } = await import("@archive/unzip/remote-zip-reader");
      const zip = await RemoteZipReader.fromReader(reader, {
        maxEntrySize: this._maxEntrySize,
        ...(this._checkCrc32 === undefined ? {} : { checkCrc32: this._checkCrc32 })
      });
      const entry = zip
        .getEntries()
        .find(candidate => canonicalPartName(candidate.path) === OOXML_PATHS.contentTypes);
      return entry === undefined
        ? undefined
        : await readContentTypes([await zip.extractEntry(entry)]);
    } catch {
      return undefined;
    }
  }

  /** Release every stored part, and wait until each is gone. */
  protected async _cleanupWaitingWorksheets(waitingWorksheets: TWaitingWorksheet[]): Promise<void> {
    await Promise.all(waitingWorksheets.map(ws => ws.cleanup()));
  }

  // Unified implementations using passed-in classes
  private _createWorksheetReader(params: {
    id: number;
    iterator: AsyncIterable<unknown>;
    options: InternalWorksheetOptions;
  }): TWorksheetReader {
    return new this.WorksheetReaderClass({
      workbook: this,
      id: params.id,
      iterator: params.iterator as AsyncIterable<never>,
      options: params.options
    });
  }

  private _createHyperlinkReader(params: {
    id: number;
    iterator: AsyncIterable<unknown>;
    options: InternalWorksheetOptions;
  }): THyperlinkReader {
    return new this.HyperlinkReaderClass({
      workbook: this,
      id: params.id,
      iterator: params.iterator as AsyncIterable<never>,
      options: params.options
    });
  }

  async read(input?: TInput, options?: WorkbookReaderOptions): Promise<void> {
    try {
      for await (const { eventType, value } of this.parse(input, options)) {
        switch (eventType) {
          case "shared-strings":
            this.emit(eventType, value);
            break;
          case "worksheet":
            this.emit(eventType, value);
            await (value as TWorksheetReader & { read(): Promise<void> }).read();
            break;
          case "hyperlinks":
            // Read here as a worksheet is: the archive cannot move past the part until it has been consumed.
            this.emit(eventType, value);
            await (value as THyperlinkReader & { read(): Promise<void> }).read();
            break;
        }
      }
      this.emit("end");
      this.emit("finished");
    } catch (error) {
      this.emit("error", error);
    }
  }

  async *[Symbol.asyncIterator](): AsyncIterableIterator<TWorksheetReader> {
    for await (const { eventType, value } of this.parse()) {
      if (eventType === "worksheet") {
        yield value as TWorksheetReader;
      } else if (eventType === "hyperlinks") {
        // This iterator yields worksheets only, so nothing else can consume the part, and the archive cannot move
        // past it until something does.
        await (value as THyperlinkReader & { read(): Promise<void> }).read();
      }
    }
  }

  async *parse(
    input?: TInput,
    options?: WorkbookReaderOptions
  ): AsyncIterableIterator<ParseEvent<TWorksheetReader, THyperlinkReader>> {
    if (options) {
      // The defaults apply to what the call leaves out, as they do for the constructor's options: replacing them
      // wholesale left `worksheets` unset, and an unset `worksheets` reads no sheet.
      this.options = resolveReaderOptions(options);
    }
    this._beginRead(input || this.input);
    const opened = await this._openInput(input || this.input);
    this._contentTypes = opened.contentTypes;
    const stream = (this.stream = opened.stream);
    this._yieldPoint = createYieldBudget();
    const waitingWorksheets: TWaitingWorksheet[] = [];
    // The parts the walk held until it could tell them — see `_hold`; released however the read ends.
    const held: TWaitingWorksheet[] = [];

    try {
      for await (const event of this._parseEntries(stream, held)) {
        if (event.eventType === "waiting-worksheet") {
          const stored = await this._spool(event.part, event.isXlsb, event.entry);
          waitingWorksheets.push(stored);
        } else if (event.eventType === "held-worksheet") {
          // Spooled already, while the walk could not tell what it was: it waits as it is, and is not spooled again.
          waitingWorksheets.push(event.stored);
        } else {
          yield event as ParseEvent<TWorksheetReader, THyperlinkReader>;
        }
      }
      yield* this._processWaitingWorksheets(waitingWorksheets);
    } finally {
      // On every way out — the end, an error, or a consumer leaving early,
      // which returns the generator and runs no `catch` — so a sheet stored
      // but never replayed does not leave its spool behind.
      // A held part that became a waiting sheet is in both lists, and released once.
      await this._cleanupWaitingWorksheets([...new Set([...waitingWorksheets, ...held])]);
    }
  }

  /**
   * Forget what an earlier `parse()` read: every decision the walk makes — which part is the workbook, which a sheet,
   * what a sheet is numbered — rests on what it has read of this package, and a second read of another one was told
   * by the first one's relationships.
   */
  private _beginRead(input: TInput): void {
    this._source = typeof input === "string" ? input : "<input>";
    this.styles = new StylesXform();
    this.styles.init();
    this.sharedStrings = undefined;
    this.workbookRels = undefined;
    this.properties = undefined;
    this.model = undefined;
    this.hasDynamicArrayMetadata = false;
    this.dynamicArrayCmIndices = undefined;
    this._totalBufferedBytes = 0;
    this._arrivals = 0;
    this._hyperlinkReadersBySheetNo = undefined;
    this._workbookRelByPart = undefined;
    this._partNames = packagePartNames(this._source);
    this._contentTypes = undefined;
    this._workbookPartName = undefined;
    this._workbookContainer = undefined;
    this._packageMain = undefined;
    this._xlsbWorkbook = undefined;
    this._xlsbSharedStrings = undefined;
    this._xlsbNumberFormats = undefined;
    this._xlsbKeptFormatIds = undefined;
    this._sheetByRelId = undefined;
    this._themeParts = new Map();
    this._stylesRead = false;
    this._xlsbColors = undefined;
    this._xlsbCellStyle = undefined;
    this._entriesRead = false;
    this._colors = undefined;
  }

  private _emitEntry(payload: EntryPayload): void {
    if (this.options.entries === "emit") {
      this.emit("entry", payload);
    }
  }

  private async _parseRels(
    relsName: string,
    entry: IterableStreamLike<Uint8Array | string>
  ): Promise<void> {
    const xform = new RelationshipsXform();
    this.workbookRels = await parseXformStream(xform, this._readPart(this._iterate(entry)));
    this._workbookPartName ??= ownerOfRelationshipsPart(relsName);

    // Keyed by the part a target resolves to, as the buffered reader binds a `<sheet>`: OPC allows a relative
    // (`worksheets/sheet1.xml`), dotted (`./worksheets/sheet1.xml`) or absolute (`/xl/worksheets/sheet1.xml`) target,
    // and a sheet is looked up by the path it was read from rather than one rebuilt from its number. By `partKey`:
    // these are read before most of the parts they name, so a name only the entry spells — `DATA.xml` for `data.xml`
    // — cannot be respelt yet, and part names compare case-insensitively.
    const related = new Map<string, WorkbookRelatedPart>();
    for (const rel of this.workbookRels ?? []) {
      const part = this._workbookTarget(rel);
      if (part !== undefined) {
        related.set(partKey(part), { id: rel.Id || undefined, type: rel.Type ?? "" });
      }
    }
    // Each worksheet is read as the number in its name when it has Excel's (`sheet3.xml` → 3), else the next one none
    // of those uses.
    const sheets = [...related].filter(([, rel]) => rel.type === RelType.Worksheet);
    const used = new Set(sheets.map(([part]) => ownSheetNo(part)));
    let next = 0;
    for (const [part, rel] of sheets) {
      let number = ownSheetNo(part);
      if (number === undefined) {
        do {
          next++;
        } while (used.has(next));
        number = next;
      }
      related.set(part, { ...rel, sheetNo: String(number) });
    }
    this._workbookRelByPart = related;
  }

  private async _parseWorkbook(entry: IterableStreamLike<Uint8Array | string>): Promise<void> {
    this._emitEntry({ type: "workbook" });
    const workbook = new WorkbookXform();
    this.model = await parseXformStream(workbook, this._readPart(this._iterate(entry)));
    this.properties = workbook.map?.workbookPr as WorkbookPropertiesXform;

    // Build fast lookup for sheet metadata by relationship id.
    this._sheetByRelId = Object.create(null) as Record<string, SheetMetadata>;
    for (const sheet of this.model?.sheets ?? []) {
      this._sheetByRelId[sheet.rId] = sheet;
    }
  }

  private async *_parseSharedStrings(
    entry: IterableStreamLike<Uint8Array | string>
  ): AsyncIterableIterator<{ index: number; text: SharedStringValue }> {
    this._emitEntry({ type: "shared-strings" });
    switch (this.options.sharedStrings) {
      case "cache":
        this.sharedStrings = [];
        break;
      case "emit":
        break;
      default:
        return;
    }

    let text: string | null = null;
    let richText: RichText[] = [];
    let index = 0;
    let font: Partial<Font> | null = null;
    let inRichText = false;

    // For "cache" mode, use direct SAX callbacks (no event objects, no async generator overhead)
    if (this.options.sharedStrings === "cache") {
      const sharedStrings = this.sharedStrings!;
      const parser = new SaxParser({ position: false, invalidCharHandling: "skip" });
      // Prefixes normalised to the ones matched below — see `namespace-prefixes.ts`.
      const parserPrefixes = createPrefixNormalizer({ lazy: true });

      parser.on("opentag", (rawNode: XmlSaxTag) => {
        const node = parserPrefixes.open(rawNode);
        switch (node.name) {
          case "b":
            font = font || {};
            font.bold = true;
            break;
          case "charset":
            font = font || {};
            font.charset = parseInt(node.attributes.charset, 10);
            break;
          case "color":
            font = font || {};
            font.color = {};
            if (node.attributes.rgb) {
              font.color.argb = node.attributes.rgb;
            }
            if (node.attributes.val) {
              font.color.argb = node.attributes.val;
            }
            if (node.attributes.theme) {
              font.color.theme = parseInt(node.attributes.theme, 10);
            }
            break;
          case "family":
            font = font || {};
            font.family = parseInt(node.attributes.val, 10);
            break;
          case "i":
            font = font || {};
            font.italic = true;
            break;
          case "outline":
            font = font || {};
            font.outline = true;
            break;
          case "rFont":
            font = font || {};
            font.name = node.attributes.val;
            break;
          case "r":
            inRichText = true;
            break;
          case "si":
            font = null;
            richText = [];
            text = null;
            inRichText = false;
            break;
          case "sz":
            font = font || {};
            font.size = parseInt(node.attributes.val, 10);
            break;
          case "strike":
            font = font || {};
            font.strike = true;
            break;
          case "t":
            text = null;
            break;
          case "u":
            font = font || {};
            font.underline = true;
            break;
          case "vertAlign":
            font = font || {};
            font.vertAlign = node.attributes.val as "superscript" | "subscript";
            break;
        }
      });

      parser.on("text", (value: string) => {
        text = text ? text + value : value;
      });

      parser.on("closetag", (rawTag: XmlSaxTag) => {
        const closed = parserPrefixes.close(rawTag.name);
        const tag = closed === rawTag.name ? rawTag : { name: closed };
        switch (tag.name) {
          case "t":
            if (text != null && text.includes("_x")) {
              text = decodeOoxmlEscape(text);
            }
            break;
          case "r":
            if (inRichText) {
              richText.push(font ? { text: text ?? "", font } : { text: text ?? "" });
              font = null;
              text = null;
            }
            break;
          case "si":
            sharedStrings.push(richText.length ? { richText } : (text ?? ""));
            richText = [];
            font = null;
            text = null;
            inRichText = false;
            break;
        }
      });

      await saxStream(parser, scanningChunks(this._readPart(this._iterate(entry)), parserPrefixes));
      return;
    }

    // "emit" mode — must yield, so use direct SAX with per-chunk yield
    const emitParser = new SaxParser({ invalidCharHandling: "skip" });
    // Prefixes normalised to the ones matched below — see `namespace-prefixes.ts`.
    const emitParserPrefixes = createPrefixNormalizer({ lazy: true });
    const emitDecoder = createPartDecoder();
    let pendingEmits: Array<{ index: number; text: SharedStringValue }> = [];

    emitParser.on("opentag", (rawNode: XmlSaxTag) => {
      const node = emitParserPrefixes.open(rawNode);
      switch (node.name) {
        case "b":
          font = font || {};
          font.bold = true;
          break;
        case "charset":
          font = font || {};
          font.charset = parseInt(node.attributes.charset, 10);
          break;
        case "color":
          font = font || {};
          font.color = {};
          if (node.attributes.rgb) {
            font.color.argb = node.attributes.rgb;
          }
          if (node.attributes.val) {
            font.color.argb = node.attributes.val;
          }
          if (node.attributes.theme) {
            font.color.theme = parseInt(node.attributes.theme, 10);
          }
          break;
        case "family":
          font = font || {};
          font.family = parseInt(node.attributes.val, 10);
          break;
        case "i":
          font = font || {};
          font.italic = true;
          break;
        case "outline":
          font = font || {};
          font.outline = true;
          break;
        case "rFont":
          font = font || {};
          font.name = node.attributes.val;
          break;
        case "r":
          inRichText = true;
          break;
        case "si":
          font = null;
          richText = [];
          text = null;
          inRichText = false;
          break;
        case "sz":
          font = font || {};
          font.size = parseInt(node.attributes.val, 10);
          break;
        case "strike":
          font = font || {};
          font.strike = true;
          break;
        case "t":
          text = null;
          break;
        case "u":
          font = font || {};
          font.underline = true;
          break;
        case "vertAlign":
          font = font || {};
          font.vertAlign = node.attributes.val as "superscript" | "subscript";
          break;
      }
    });

    emitParser.on("text", (value: string) => {
      text = text ? text + value : value;
    });

    emitParser.on("closetag", (rawTag: XmlSaxTag) => {
      const closed = emitParserPrefixes.close(rawTag.name);
      const tag = closed === rawTag.name ? rawTag : { name: closed };
      switch (tag.name) {
        case "t":
          if (text != null && text.includes("_x")) {
            text = decodeOoxmlEscape(text);
          }
          break;
        case "r":
          if (inRichText) {
            richText.push(font ? { text: text ?? "", font } : { text: text ?? "" });
            font = null;
            text = null;
          }
          break;
        case "si":
          pendingEmits.push({
            index: index++,
            text: richText.length ? { richText } : (text ?? "")
          });
          richText = [];
          font = null;
          text = null;
          inRichText = false;
          break;
      }
    });

    for await (const chunk of this._readPart(this._iterate(entry))) {
      const chunkStr =
        typeof chunk === "string"
          ? chunk
          : emitDecoder.decode(chunk as Uint8Array, { stream: true });
      emitParserPrefixes.scan(chunkStr);
      emitParser.write(chunkStr);
      if (pendingEmits.length > 0) {
        for (const item of pendingEmits) {
          yield item;
        }
        pendingEmits = [];
      }
    }

    // Flush trailing bytes (catches truncated UTF-8)
    const emitTrailing = emitDecoder.decode();
    if (emitTrailing) {
      emitParserPrefixes.scan(emitTrailing);
      emitParser.write(emitTrailing);
    }

    emitParser.close();
    if (pendingEmits.length > 0) {
      for (const item of pendingEmits) {
        yield item;
      }
    }
  }

  private async _parseStyles(entry: IterableStreamLike<Uint8Array | string>): Promise<void> {
    this._emitEntry({ type: "styles" });
    if (this.options.styles === "cache") {
      this.styles = new StylesXform();
      await parseXformStream(this.styles, this._readPart(this._iterate(entry)));
      this._stylesRead = true;
    }
  }

  /** A theme part, kept as text: what the workbook's theme colours resolve against. */
  private async _parseTheme(
    path: string,
    entry: IterableStreamLike<Uint8Array | string>
  ): Promise<void> {
    const decoder = createPartDecoder();
    let text = "";
    for await (const chunk of this._readPart(this._iterate(entry))) {
      text += typeof chunk === "string" ? chunk : decoder.decode(chunk, { stream: true });
    }
    this._themeParts.set(partKey(path), text + decoder.decode());
  }

  /** The part a workbook relationship names, resolved from where the workbook part is — `undefined` for an external one. */
  private _workbookTarget(rel: WorkbookRelationship | undefined): string | undefined {
    return rel?.Target
      ? this._partNames.resolveTarget(
          this._workbookPartName ?? OOXML_PATHS.xlWorkbook,
          rel.Target,
          rel.TargetMode
        )
      : undefined;
  }

  /** The key (`partKey`) of the part the workbook relates to as `type`, or `undefined` when it relates to none. */
  private _workbookPart(type: string): string | undefined {
    const part = this._workbookTarget(
      this.workbookRels?.find(rel => rel.Type === type && rel.TargetMode !== "External")
    );
    return part === undefined ? undefined : partKey(part);
  }

  /** A part's declared content type, or `undefined` before `[Content_Types].xml` has been read. */
  private _contentTypeOf(name: string): string | undefined {
    const types = this._contentTypes;
    if (types === undefined) {
      return undefined;
    }
    return (
      types.overrides.get(partKey(name)) ??
      types.defaults[name.slice(name.lastIndexOf(".") + 1).toLowerCase()]
    );
  }

  /**
   * The number a worksheet part is read as: the one in its name when it has Excel's, else the one the workbook's
   * relationships give it — see {@link _parseRels}. `undefined` until they are read, and for a part they do not name.
   */
  private _sheetNoOf(name: string): string | undefined {
    const own = ownSheetNo(name);
    return own === undefined ? this._workbookRelByPart?.get(partKey(name))?.sheetNo : String(own);
  }

  /**
   * What the walk is to do with the part named `name`: its kind, `undefined` for a part it does not read, or
   * `"undecided"` for one whose kind it cannot tell yet.
   *
   * By name first, as Excel names the parts, and that is the whole story for a package Excel wrote. A part named
   * otherwise is told by its declared content type, which is what OPC says a part's format is — and a worksheet's
   * relationships, which carry its hyperlinks, by its owner. Only a part with a name Excel never gives waits until
   * `[Content_Types].xml` has been read — which a read of bytes or a file has done before the walk — and a sheet's
   * relationships until the workbook's say which sheet's they are. `final` asks for the answer once the walk is over,
   * when what cannot be told is not read.
   */
  private _kindOf(name: string, final: boolean): StreamedPartKind | "undecided" | undefined {
    const byName = streamedPartKindByName(name);
    if (byName?.kind === "hyperlinks") {
      if (this.options.hyperlinks === "ignore") {
        // Not read whatever it turns out to be: drained as it arrives, rather than held to be told.
        return byName;
      }
      // A sheet's relationships are its hyperlinks only if the sheet is the workbook's: a stale `sheet1.xml.rels` beside
      // a sheet nothing binds would give its links to whichever sheet is read as number 1.
      const owner = this._partNames.resolve(ownerOfRelationshipsPart(name) ?? "");
      if (this.workbookRels === undefined) {
        return final ? undefined : "undecided";
      }
      return this._workbookRelByPart?.get(partKey(owner))?.type === RelType.Worksheet
        ? byName
        : undefined;
    }
    if (byName !== undefined) {
      return byName;
    }
    if (isRelationshipsPart(name)) {
      const owner = this._partNames.resolve(ownerOfRelationshipsPart(name) ?? "");
      if (owner !== "" && partKey(owner) === partKey(this._workbookPartName ?? "")) {
        return { kind: "workbookRels" };
      }
      const ownerKind = owner === "" ? undefined : this._kindOf(owner, final);
      if (ownerKind === "undecided") {
        return ownerKind;
      }
      if (ownerKind?.kind === "workbook") {
        return { kind: "workbookRels" };
      }
      if (ownerKind?.kind === "worksheet" && ownerKind.container === "xlsx") {
        const sheetNo = this._sheetNoOf(owner);
        return sheetNo !== undefined
          ? { kind: "hyperlinks", sheetNo }
          : final
            ? undefined
            : "undecided";
      }
      return undefined;
    }
    const contentType = this._contentTypeOf(name);
    if (contentType !== undefined) {
      const byType = streamedPartKindByContentType(contentType);
      if (byType?.kind !== "workbook") {
        return byType;
      }
      // A main content type makes a part the workbook only if the package's relationships name it, as the buffered
      // reader finds it (`workbookPartOf`): Excel declares the binary one as the default for every `.bin`, so by type
      // alone each binary part the stream did not know by name was read as the workbook.
      if (this._packageMain !== undefined) {
        return partKey(name) === partKey(this._packageMain.name ?? "") ? byType : undefined;
      }
      return final ? undefined : "undecided";
    }
    // The relationships tell as surely: the package's name the workbook part, and the workbook's every other part this
    // reader reads. Once they are read, a part they do not name is not one of those, whatever it is called. Only the
    // workbook part's container needs its content type, which it is held for.
    if (partKey(name) === partKey(this._workbookPartName ?? "")) {
      return final ? undefined : "undecided";
    }
    if (this.workbookRels !== undefined) {
      const type = this._workbookRelByPart?.get(partKey(name))?.type;
      const related = type === undefined ? undefined : RELATED_KIND.get(type);
      if (related === undefined) {
        return undefined;
      }
      const container = this._workbookContainer;
      return container !== undefined ? related(container) : final ? undefined : "undecided";
    }
    // Before either is read, a part Excel names as a kind this reader does not read — a drawing, a chart, a macro
    // project, a medium — is not read, and need not wait to be told so.
    return final || this._contentTypes !== undefined || isExcelPartName(name)
      ? undefined
      : "undecided";
  }

  /**
   * Whether the workbook's formatting — its styles part and the theme it relates to — has been read, as a worksheet
   * needs it before its cells can be handed out with `styles: "cache"`. A package that has neither part is read once
   * its relationships say so; one whose relationships name a part it does not contain, once every part is reached.
   */
  protected _formattingRead(): boolean {
    if (this.options.styles !== "cache" || this._entriesRead) {
      return true;
    }
    if (this.workbookRels === undefined) {
      return false;
    }
    const theme = this._workbookPart(RelType.Theme);
    return (
      (this._stylesRead || this._workbookPart(RelType.Styles) === undefined) &&
      (theme === undefined || this._themeParts.has(theme))
    );
  }

  /**
   * `Workbook.resolveColor` on this reader: a colour against the workbook's own theme and palette, once the reader has
   * read them — which, with `styles: "cache"`, is before it hands out a worksheet.
   * @internal
   */
  _resolveColor(color: Partial<Color> | undefined): string | undefined {
    if (this.options.styles !== "cache") {
      throw new ExcelStreamStateError(
        "Workbook.resolveColor",
        'a streaming workbook reader reads the theme and palette with { styles: "cache" } only'
      );
    }
    if (!this._formattingRead()) {
      throw new ExcelStreamStateError(
        "Workbook.resolveColor",
        "the reader has not read the workbook's theme and styles yet; they are read before the first worksheet is " +
          "handed out"
      );
    }
    if (this._colors === undefined) {
      const theme = this._workbookPart(RelType.Theme);
      const themeXml = theme === undefined ? undefined : this._themeParts.get(theme);
      this._colors = colorResolver(
        // A built-in theme the workbook names wins over its part, as in Excel.
        statedBuiltInThemeColors(
          this._xlsbWorkbook?.workbookProperties ??
            keptAttributesOf(this.properties?.model, "workbookPr")
        ) ?? (themeXml === undefined ? undefined : themeXmlColors(themeXml)),
        this._xlsbColors ?? this.styles.model?.colors
      );
    }
    return this._colors(color);
  }

  private async _parseMetadata(entry: IterableStreamLike<Uint8Array | string>): Promise<void> {
    const xform = new MetadataXform();
    const result = await parseXformStream(xform, this._readPart(this._iterate(entry)));
    if (result) {
      this.hasDynamicArrayMetadata = !!result.hasDynamicArrays;
      this.dynamicArrayCmIndices = result.dynamicArrayCmIndices;
    }
  }

  /**
   * The binary workbook part: sheet names, ids, states and `date1904`.
   *
   * Every sheet after it needs all of it, so it is held whole once read — but read record by record as the others are:
   * it grows with the workbook's sheets and defined names, and is not always small.
   */
  protected async _parseXlsbWorkbook(
    entry: IterableStreamLike<Uint8Array | string>,
    part: string
  ): Promise<void> {
    this._emitEntry({ type: "workbook" });
    const { createWorkbookPartReader } = await import("@excel/xlsb/read/parts");
    const reader = createWorkbookPartReader(part);
    await this._readXlsbRecords(entry, part, record => reader.add(record));
    this._xlsbWorkbook = (await runStepsPaced(reader.finish(), this._yieldPoint)) as never;
  }

  /**
   * The shared-string table.
   *
   * Held in full, because a `BrtCellIsst` is an index into it and a cell cannot be resolved without the entry it
   * names. This is the one thing a streamed binary read is not bounded by, and it is bounded by *distinct strings*
   * rather than by cells — the same position the XML streaming reader is in.
   */
  protected async _parseXlsbSharedStrings(
    entry: IterableStreamLike<Uint8Array | string>,
    part: string
  ): Promise<void> {
    const { createSharedStringsReader } = await import("@excel/xlsb/read/parts");
    const reader = createSharedStringsReader(part);
    await this._readXlsbRecords(entry, part, record => reader.add(record));
    this._xlsbSharedStrings = reader.finish().texts;
  }

  /** The style table, for the number formats that turn a serial into a date. */
  protected async _parseXlsbStyles(
    entry: IterableStreamLike<Uint8Array | string>,
    part: string
  ): Promise<void> {
    // Load-bearing, despite rolldown reporting `INEFFECTIVE_DYNAMIC_IMPORT`: the streaming *writer*
    // imports this module statically (its `StreamedXlsbWorksheet` is built in a synchronous
    // constructor, so it has no choice), which is why the module cannot move into a chunk of its
    // own. It is still absent from a reader-only bundle — measured on
    // `console.log(Stream.WorkbookReader)` — and that is the consumer this protects.
    const { createStylesReader } = await import("@excel/xlsb/styles");
    const reader = createStylesReader(part);
    await this._readXlsbRecords(entry, part, record => reader.add(record));
    const table = reader.finish();
    this._xlsbNumberFormats = table.numberFormats;
    this._xlsbKeptFormatIds = table.numberFormatIds;
    this._xlsbColors = table.colors;
    this._stylesRead = true;
    if (this.options.styles === "cache") {
      // A cell's whole format, as the XML streaming reader gives an XLSX cell its own — once per format, shared by the
      // cells that name it, as the buffered reader shares it.
      const { styleWithNumberFormatId } = await import("@excel/xlsb/cell-styles");
      const byIndex = new Map<number, Partial<Style> | undefined>();
      this._xlsbCellStyle = index => {
        if (!byIndex.has(index)) {
          const style = styleWithNumberFormatId(table, index);
          byIndex.set(index, Object.keys(style).length === 0 ? undefined : style);
        }
        return byIndex.get(index);
      };
    }
  }

  /**
   * Hand a binary part's interpretable records to `add` as the part arrives.
   *
   * Record by record rather than collected and decoded in one call, as an XML part is read element by element: the
   * shared-string table grows with the workbook's distinct strings, the style table with its distinct formats and the
   * workbook part with its sheets and names, and a single call blocked the event loop for as long as each took — 100 ms
   * for 200,000 strings.
   */
  private async _readXlsbRecords(
    entry: IterableStreamLike<Uint8Array | string>,
    part: string,
    add: (record: StreamedRecord) => void
  ): Promise<void> {
    const interpretable = createInterpretableRecordFilter();
    const chunks = this._readPart(this._iterate(entry)) as AsyncIterable<Uint8Array>;
    for await (const batch of streamBiffRecordBatches(chunks, part)) {
      for (const record of batch) {
        if (interpretable(record.id)) {
          add(record);
        }
      }
    }
  }

  /**
   * A binary worksheet, as row events.
   *
   * Mirrors `_parseWorksheet` deliberately closely — the same emit, the same `sheetNo` preservation, the same event
   * shape — because a caller must not be able to tell which branch produced the reader it is handed.
   */
  protected *_parseXlsbWorksheet(
    iterator: AsyncIterable<unknown>,
    part: string
  ): IterableIterator<WorksheetReadyEvent<TWorksheetReader>> {
    // **By relationship, not by position.** `sheets[n - 1]` looks right and is wrong: a package numbers its worksheet
    // parts independently of the bundle, so a workbook with a chartsheet among its sheets has a hole in the worksheet
    // numbering and every sheet after it takes the previous one's name. The buffered reader carries the same warning
    // for the same file — `any_sheets.xlsb` is where it was found.
    const bound = this._worksheetBinding(part);
    const declared =
      bound === undefined
        ? undefined
        : this._xlsbWorkbook?.sheets?.find(sheet => sheet.relId === bound.relId);
    if (bound === undefined || declared === undefined) {
      // No `<sheet>` of the workbook's binds the part, so it is no sheet of the workbook — the buffered reader drops it
      // for the same reason, and Excel does not show it. Left unread, it is drained as any part not asked for is.
      return;
    }
    const { sheetNo } = bound;
    this._emitEntry({ type: "worksheet", id: sheetNo });
    const sheetNoNumber = parseInt(sheetNo, 10);
    const reader = new XlsbWorksheetReader({
      workbook: this as never,
      id: sheetNoNumber,
      iterator: iterator as AsyncIterable<never>,
      options: this.options as InternalWorksheetOptions
    });
    reader.xlsbContext = {
      sharedStrings: this._xlsbSharedStrings ?? [],
      ...(this._xlsbNumberFormats === undefined ? {} : { numberFormats: this._xlsbNumberFormats }),
      ...(this._xlsbKeptFormatIds === undefined
        ? {}
        : { numberFormatIds: this._xlsbKeptFormatIds }),
      ...(this._xlsbWorkbook?.date1904 === undefined
        ? {}
        : { date1904: this._xlsbWorkbook.date1904 }),
      ...(this._xlsbCellStyle === undefined ? {} : { cellStyle: this._xlsbCellStyle }),
      // As the package spells it, for an error to name what is in the file.
      part: this._partNames.declaredName(part)
    };
    (reader as { sheetNo?: number }).sheetNo = sheetNoNumber;
    reader.name = declared.name;
    if (declared.state !== undefined) {
      reader.state = declared.state as never;
    }
    yield { eventType: "worksheet", value: reader as unknown as TWorksheetReader };
  }

  protected *_parseWorksheet(
    iterator: AsyncIterable<unknown>,
    part: string
  ): IterableIterator<WorksheetReadyEvent<TWorksheetReader>> {
    const bound = this._worksheetBinding(part);
    const matchingSheet = bound === undefined ? undefined : this._sheetByRelId?.[bound.relId];
    if (bound === undefined || matchingSheet === undefined) {
      // No `<sheet>` of the workbook's binds the part, so it is no sheet of the workbook — the buffered reader drops it
      // for the same reason, and Excel does not show it. Left unread, it is drained as any part not asked for is.
      return;
    }
    const { sheetNo } = bound;
    this._emitEntry({ type: "worksheet", id: sheetNo });
    const sheetNoNumber = parseInt(sheetNo, 10);
    const worksheetReader = this._createWorksheetReader({
      id: sheetNoNumber,
      iterator,
      options: this.options as InternalWorksheetOptions
    });

    // The number the part is read as — see `_sheetNoOf`. `worksheetReader.id` is the workbook's own.
    (worksheetReader as { sheetNo?: number }).sheetNo = sheetNoNumber;
    // As the package spells it, for an error to name what is in the file.
    (worksheetReader as { part?: string }).part = this._partNames.declaredName(part);
    worksheetReader.id = matchingSheet.id;
    worksheetReader.name = matchingSheet.name;
    worksheetReader.state = matchingSheet.state;
    yield { eventType: "worksheet", value: worksheetReader };
  }

  /**
   * The relationship the workbook binds `part` to a `<sheet>` by, and the number the part is read as — `undefined`
   * unless the workbook relates to it as a worksheet: a part related as a chartsheet, or as anything else, is no
   * worksheet whatever its content type, as the buffered reader reads it.
   */
  private _worksheetBinding(
    part: string
  ): { readonly relId: string; readonly sheetNo: string } | undefined {
    const rel = this._workbookRelByPart?.get(partKey(part));
    const sheetNo = this._sheetNoOf(part);
    return rel?.type === RelType.Worksheet && rel.id !== undefined && sheetNo !== undefined
      ? { relId: rel.id, sheetNo }
      : undefined;
  }

  protected async *_parseHyperlinks(
    iterator: AsyncIterable<unknown>,
    sheetNo: string
  ): AsyncIterableIterator<HyperlinksEvent<THyperlinkReader>> {
    this._emitEntry({ type: "hyperlinks", id: sheetNo });
    const hyperlinksReader = this._createHyperlinkReader({
      id: parseInt(sheetNo, 10),
      iterator,
      options: this.options as InternalWorksheetOptions
    });

    if (this.options.hyperlinks === "cache") {
      if (!this._hyperlinkReadersBySheetNo) {
        this._hyperlinkReadersBySheetNo = Object.create(null) as Record<string, THyperlinkReader>;
      }
      this._hyperlinkReadersBySheetNo[sheetNo] = hyperlinksReader;

      const readFn = hyperlinksReader.read;
      if (typeof readFn === "function") {
        await readFn.call(hyperlinksReader);
      }
      return;
    }

    if (this.options.hyperlinks === "emit") {
      yield { eventType: "hyperlinks", value: hyperlinksReader };
    }
  }

  /** Read a part the walk has met as `kind` — or, with `undefined`, pass over it. */
  private async *_readEntry(
    entry: ZipEntry,
    name: string,
    kind: StreamedPartKind | undefined
  ): AsyncIterableIterator<ParseEvent<TWorksheetReader, THyperlinkReader> | WaitingWorksheetEntry> {
    if (kind === undefined || !this._reads(kind)) {
      entry.autodrain();
      return;
    }
    const bounded = (): Transform => boundedPart(entry, this._maxEntrySize);
    switch (kind.kind) {
      case "contentTypes":
        this._contentTypes = await readContentTypes(this._readPart(this._iterate(bounded())));
        return;
      case "packageRels": {
        // What the package's main part is called: the workbook's relationships resolve from it.
        const relationships = await parseXformStream(
          new RelationshipsXform(),
          this._readPart(this._iterate(bounded()))
        );
        const main = (relationships as WorkbookRelationship[] | undefined)?.find(
          rel => rel.Type === RelType.OfficeDocument
        );
        const mainName =
          main?.Target === undefined
            ? undefined
            : this._partNames.resolveTarget("", main.Target, main.TargetMode);
        this._packageMain = { name: mainName };
        this._workbookPartName ??= mainName;
        return;
      }
      case "workbookRels":
        await this._parseRels(name, bounded());
        return;
      case "workbook":
        this._workbookPartName = name;
        this._workbookContainer = kind.container;
        await (kind.container === "xlsb"
          ? this._parseXlsbWorkbook(bounded(), this._partNames.declaredName(name))
          : this._parseWorkbook(bounded()));
        return;
      case "sharedStrings":
        if (kind.container === "xlsb") {
          await this._parseXlsbSharedStrings(bounded(), this._partNames.declaredName(name));
          return;
        }
        for await (const item of this._parseSharedStrings(bounded())) {
          yield { eventType: "shared-strings", value: item };
        }
        return;
      case "styles":
        await (kind.container === "xlsb"
          ? this._parseXlsbStyles(bounded(), this._partNames.declaredName(name))
          : this._parseStyles(bounded()));
        return;
      case "metadata":
        await this._parseMetadata(bounded());
        return;
      case "theme":
        await this._parseTheme(name, bounded());
        return;
      case "worksheet": {
        // One that is handed out is drained once the caller moves past it — see `handOut`.
        if (!this._worksheetReady(kind.container)) {
          yield {
            eventType: "waiting-worksheet",
            part: name,
            isXlsb: kind.container === "xlsb",
            entry
          };
          return;
        }
        const part = handOut(
          this._readPart(this._iterate(entry)),
          `worksheet ${this._sheetNoOf(name) ?? name}`
        );
        yield* kind.container === "xlsb"
          ? this._parseXlsbWorksheet(part.chunks, name)
          : this._parseWorksheet(part.chunks, name);
        await releasePart(entry, part, false);
        return;
      }
      case "hyperlinks": {
        const part = handOut(
          this._readPart(this._iterate(bounded())),
          `the hyperlinks of sheet ${kind.sheetNo}`
        );
        yield* this._parseHyperlinks(part.chunks, kind.sheetNo);
        await releasePart(entry, part, true);
        return;
      }
    }
  }

  /**
   * Whether this read reads a part of `kind` at all, by its options: one it does not is drained as it arrives, and
   * released unread if it was held.
   */
  private _reads(kind: StreamedPartKind): boolean {
    switch (kind.kind) {
      case "contentTypes":
        // Read ahead, before the walk — see `_contentTypesAhead`.
        return this._contentTypes === undefined;
      case "theme":
        return this.options.styles === "cache";
      case "worksheet":
        return this.options.worksheets === "emit";
      case "hyperlinks":
        return this.options.hyperlinks !== "ignore";
      default:
        return true;
    }
  }

  /**
   * Whether a worksheet of `container` can be read as it arrives, or has to wait. The same prerequisites for both
   * containers. A binary cell record holds an index into the shared-string table rather than a string, so a sheet that
   * arrives first has to be spooled and come back later; an XML sheet waits for the shared strings only when they are
   * cached. Both wait for the workbook's relationships and its part, which are what bind the sheet to its `<sheet>` —
   * its name and state; a sheet read before them streamed as `SheetN`. With `styles: "cache"` the formatting too: Excel
   * writes the styles part after the sheets, and a sheet read first handed out every cell with no style — dates as
   * serial numbers.
   */
  private _worksheetReady(container: "xlsx" | "xlsb"): boolean {
    return container === "xlsb"
      ? !!this.workbookRels &&
          this._xlsbSharedStrings !== undefined &&
          !!this._xlsbWorkbook &&
          this._formattingRead()
      : !!this.workbookRels &&
          !!this.model &&
          (this.options.sharedStrings !== "cache" || !!this.sharedStrings) &&
          this._formattingRead();
  }

  /**
   * Keep a part the walk cannot tell the kind of yet, to read once it can — spooled as a sheet that arrives before
   * what it needs is: to a file in Node, in memory in a browser, within `maxBufferedWorksheetBytes`. Two kinds of part
   * come here, both from a stream read: one named as Excel never names a part, whose content types come after it (a
   * read of bytes or a file reads them first — `_contentTypesAhead`); and, with hyperlinks read, a sheet's
   * relationships ahead of the workbook's, which say whether the sheet is the workbook's.
   */
  private async _hold(
    entry: ZipEntry,
    name: string,
    held: TWaitingWorksheet[]
  ): Promise<HeldEntry<TWaitingWorksheet>> {
    const stored = await this._spool(name, false, entry);
    held.push(stored);
    return { path: entry.path, stored };
  }

  /**
   * Read the held parts that can be told now — each read telling more, as the workbook's relationships say which sheet
   * a sheet's relationships belong to — and return those that cannot. With `final`, what is left once nothing more can
   * be told is read as what it is once every part is reached.
   */
  private async *_readHeld(
    held: HeldEntry<TWaitingWorksheet>[],
    final: boolean,
    track: (replayed: ZipEntry) => void
  ): AsyncGenerator<
    | ParseEvent<TWorksheetReader, THyperlinkReader>
    | WaitingWorksheetEntry
    | HeldWorksheetEntry<TWaitingWorksheet>,
    HeldEntry<TWaitingWorksheet>[]
  > {
    let waiting = held;
    for (let told = true; told && waiting.length > 0;) {
      told = false;
      const still: HeldEntry<TWaitingWorksheet>[] = [];
      for (const entry of waiting) {
        const kind = this._kindOf(entry.stored.part, false);
        if (kind === "undecided") {
          still.push(entry);
          continue;
        }
        told = true;
        yield* this._readHeldEntry(entry, kind, track);
      }
      waiting = still;
    }
    if (!final) {
      return waiting;
    }
    for (const entry of waiting) {
      yield* this._readHeldEntry(
        entry,
        this._kindOf(entry.stored.part, true) as StreamedPartKind | undefined,
        track
      );
    }
    return [];
  }

  /** Read a held part as `kind`: from its spool, or — a part the read does not read — released unread. */
  private async *_readHeldEntry(
    entry: HeldEntry<TWaitingWorksheet>,
    kind: StreamedPartKind | undefined,
    track: (replayed: ZipEntry) => void
  ): AsyncGenerator<
    | ParseEvent<TWorksheetReader, THyperlinkReader>
    | WaitingWorksheetEntry
    | HeldWorksheetEntry<TWaitingWorksheet>
  > {
    // A part that failed to spool fails the read here, as a sheet that did does.
    await this._storedWritten(entry.stored);
    if (kind === undefined || !this._reads(kind)) {
      await entry.stored.cleanup();
      return;
    }
    if (kind.kind === "worksheet" && !this._worksheetReady(kind.container)) {
      // A sheet that still waits for what it needs waits in the spool it is in, counted once.
      entry.stored.isXlsb = kind.container === "xlsb";
      yield { eventType: "held-worksheet", stored: entry.stored };
      return;
    }
    const replayed = replayEntry(entry.path, this._storedChunks(entry.stored), () =>
      entry.stored.cleanup()
    );
    track(replayed);
    yield* this._readEntry(replayed, entry.stored.part, kind);
  }

  protected async *_parseEntries(
    source: Readable,
    spools: TWaitingWorksheet[]
  ): AsyncIterableIterator<
    | ParseEvent<TWorksheetReader, THyperlinkReader>
    | WaitingWorksheetEntry
    | HeldWorksheetEntry<TWaitingWorksheet>
  > {
    // An OLE compound file — an encrypted workbook, a legacy .xls — never reaches the ZIP parser: it is reported as
    // what it is (`ExcelEncryptedError`) rather than as a ZIP without a central directory.
    // An encrypted workbook is collected, decrypted with `options.password`, and its package parsed.
    const sniffer = new CompoundFileSniffer({
      password: this.options.password,
      format: "XLSX or XLSB"
    });
    this._sniffer = sniffer;
    const stream = Readable.from(
      compoundFileChecked(source as unknown as AsyncIterable<Uint8Array>, sniffer)
    ) as unknown as Readable;
    // The parser's one-shot `inflateRawSync` path inflates a part of up to 5 MB in a single call and hands it over
    // whole: slicing a chunk (see `_readPart`) cannot shorten that call, and the part would be held whole besides,
    // so it is kept to parts no larger than a slice — a fraction of a millisecond each, where setting up a
    // streaming inflate for every small part of a workbook of hundreds of sheets cost a quarter more. Larger parts
    // are inflated as a stream, in pieces. The browser parser has no such path.
    const zip = createParse({
      forceStream: true,
      checkCrc32: this._checkCrc32,
      thresholdBytes: PACED_SLICE_LENGTH
    });
    // Bidirectional error propagation, guarded against re-entry: each side
    // marks itself "settled" before forwarding so the partner's destroy/emit
    // doesn't bounce the error back into an infinite loop.
    let propagating = false;
    stream.on("error", (err: Error) => {
      if (propagating) {
        return;
      }
      propagating = true;
      zip.emit("error", err);
    });
    zip.on("error", (err: Error) => {
      if (propagating) {
        return;
      }
      propagating = true;
      try {
        if (typeof stream.destroy === "function") {
          stream.destroy(err);
        }
      } catch {
        // Best-effort cleanup; original error already on `zip`.
      }
    });
    stream.pipe(zip);

    const partNames = this._partNames;
    // Parts met before what tells their kind: held, and read once the walk has been told — see `_kindOf`.
    let held: HeldEntry<TWaitingWorksheet>[] = [];
    let current: ZipEntry | undefined;
    let completed = false;
    try {
      for await (const entry of this._iterate(zip)) {
        current = entry;
        const name = partNames.add(entry.path);
        const kind = this._kindOf(name, false);
        if (kind === "undecided") {
          held.push(await this._hold(entry, name, spools));
          continue;
        }
        yield* this._readEntry(entry, name, kind);
        if (held.length > 0 && kind !== undefined && TELLING_KINDS.has(kind.kind)) {
          // What this part told may tell a held part, which is read now, in the walk, rather than after it: a sheet's
          // hyperlinks held for the workbook's relationships are wanted before the sheet they belong to is read.
          held = yield* this._readHeld(held, false, replayed => (current = replayed));
        }
      }
      // What is still held once every part is reached is read as what it is by then.
      yield* this._readHeld(held, true, replayed => (current = replayed));
      completed = true;
      this._entriesRead = true;
      // Sheets are spooled until the workbook part names them, so none has been handed out yet: a package that never
      // delivered one is not a workbook, as `Workbook.read` reports it, rather than a read that ends with nothing.
      if (!this.model && !this._xlsbWorkbook) {
        throw new ExcelPackageError(
          this._source,
          "not-a-workbook",
          `the package has neither ${OOXML_PATHS.xlWorkbook} nor ${XLSB_PATHS.workbook}, so it is not a workbook — it ` +
            `may be another kind of Office document (a .docx or .pptx), or a workbook that lost its workbook part`
        );
      }
    } catch (error) {
      // The part boundary: a position the part's content puts outside the grid is the part's `XlsxParseError`.
      // Named as the package spells it, for the caller to find in the file.
      throw current === undefined ? error : xlsxPartError(error, current.path.replace(/^\/+/, ""));
    } finally {
      if (!completed) {
        abandonPackage(stream, zip, current);
      }
    }
  }
}

export const WorkbookReaderOptionsSchema = {
  worksheets: ["emit", "ignore"],
  sharedStrings: ["cache", "emit", "ignore"],
  hyperlinks: ["cache", "emit", "ignore"],
  styles: ["cache", "ignore"],
  entries: ["emit", "ignore"]
} as const;

// ============================================================================
// Browser-compatible WorkbookReader (buffers waiting worksheets in memory)
// ============================================================================

interface WaitingWorksheet extends StoredPart {
  data: Uint8Array[];
}

/**
 * Read a workbook — a stream, bytes or a Web stream — one part at a time: `parse()` yields an event per worksheet
 * (and, by the options, shared strings and hyperlinks), each worksheet a reader whose rows are read as they arrive.
 */
class WorkbookReader extends WorkbookReaderBase<
  WorkbookReaderInput,
  WorksheetReader,
  HyperlinkReader,
  WaitingWorksheet
> {
  constructor(input: WorkbookReaderInput, options: WorkbookReaderOptions = {}) {
    super(input, options, WorksheetReader, HyperlinkReader);
  }

  async _storeWaitingWorksheet(
    part: string,
    isXlsb: boolean,
    arrival: number,
    entry: ZipEntry
  ): Promise<WaitingWorksheet> {
    const chunks: Uint8Array[] = [];
    const encoder = new TextEncoder();
    for await (const chunk of this._iterate(entry)) {
      let bytes: Uint8Array;
      if (chunk instanceof Uint8Array) {
        bytes = chunk;
      } else if (typeof chunk === "string") {
        bytes = encoder.encode(chunk);
      } else {
        continue;
      }
      this._totalBufferedBytes += bytes.length;
      if (this._totalBufferedBytes > this._maxBufferedBytes) {
        throw new ExcelFileError(
          this._source,
          "read",
          `Buffered worksheet data exceeds limit of ${this._maxBufferedBytes} bytes. ` +
            "The XLSX file may be malicious (adversarial ZIP entry ordering) or too large " +
            "for streaming. Increase maxBufferedWorksheetBytes if this is expected."
        );
      }
      chunks.push(bytes);
    }
    return {
      part,
      data: chunks,
      isXlsb,
      arrival,
      cleanup: async () => {
        chunks.length = 0;
      }
    };
  }

  async _storedWritten(): Promise<void> {
    // Held in memory as it is read, so a failure — the limit, a damaged part — failed the spooling itself.
  }

  async *_storedChunks(stored: WaitingWorksheet): AsyncIterable<Uint8Array> {
    yield* stored.data;
    stored.data.length = 0;
  }
}

export { WorkbookReader };
