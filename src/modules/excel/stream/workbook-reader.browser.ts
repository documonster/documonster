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
import { xlsxPartError } from "@excel/utils/file-content-errors";
import { iterateStream as iterateRawStream } from "@excel/utils/iterate-stream";
import type { IterableStreamLike } from "@excel/utils/iterate-stream";
import {
  getWorksheetNoFromWorksheetPath,
  getWorksheetNoFromWorksheetRelsPath,
  normalizeZipPath,
  OOXML_PATHS,
  resolveRelTarget,
  worksheetRelTarget
} from "@excel/utils/ooxml-paths";
import { createPartDecoder } from "@excel/utils/part-decoder";
import type { ColorResolver, StyleSheetColors } from "@excel/utils/workbook-colors";
import { colorResolver } from "@excel/utils/workbook-colors";
import { createInterpretableRecordFilter } from "@excel/xlsb/binary";
import { s } from "@utils/schema";
import type { SchemaMatches } from "@utils/schema";

/**
 * The binary package's fixed part paths — the `.bin` counterparts of `OOXML_PATHS`.
 *
 * **Compared case-insensitively, because `normalizeZipPath` does not lower-case.** It only strips a leading slash, so
 * a literal `case` in the switch matches one spelling of `sharedStrings.bin` and misses the other. A first version had
 * this table in lower case and the shared-string part was therefore never parsed: every string cell streamed as the
 * empty string, because the index resolved against an empty table. `xlsbPartKind` is the check the switch uses.
 */
const XLSB_PATHS = {
  workbook: "xl/workbook.bin",
  sharedStrings: "xl/sharedStrings.bin",
  styles: "xl/styles.bin"
} as const;

/** Which of the three prerequisite binary parts `path` is, if any. */
function xlsbPartKind(path: string): "workbook" | "sharedStrings" | "styles" | undefined {
  const lowered = path.toLowerCase();
  for (const [kind, known] of Object.entries(XLSB_PATHS)) {
    if (lowered === known.toLowerCase()) {
      return kind as "workbook" | "sharedStrings" | "styles";
    }
  }
  return undefined;
}

/**
 * A binary worksheet's number, or `undefined` when the path is not one.
 *
 * Separate from `getWorksheetNoFromWorksheetPath` because that one matches `.xml`; sharing it would mean a regex with
 * an alternation that reads as though either extension were equivalent, and they reach different decoders.
 */
function getXlsbWorksheetNo(path: string): number | undefined {
  const match = /^xl\/worksheets\/sheet(\d+)\.bin$/i.exec(path);
  return match === null ? undefined : parseInt(match[1]!, 10);
}
import type { SharedStringValue } from "@excel/utils/shared-strings";
import { RelType } from "@excel/xlsx/rel-type";
import { WorkbookXform } from "@excel/xlsx/xform/book/workbook-xform";
import { MetadataXform } from "@excel/xlsx/xform/core/metadata-xform";
import { RelationshipsXform } from "@excel/xlsx/xform/core/relationships-xform";
import { createPrefixNormalizer, scanningChunks } from "@excel/xlsx/xform/namespace-prefixes";
import { parseXformStream } from "@excel/xlsx/xform/parse-xform";
import { StylesXform } from "@excel/xlsx/xform/style/styles-xform";
import { Readable, Transform, Streams } from "@stream";
import { EventEmitter } from "@utils/event-emitter";
import { decodeOoxmlEscape } from "@utils/utils";
import { createYieldBudget, PACED_SLICE_LENGTH, paceChunks, runStepsPaced } from "@utils/yield";
import { SaxParser, saxStream } from "@xml/sax";
import type { XmlSaxTag } from "@xml/types";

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

export interface WaitingWorksheetEntry {
  eventType: "waiting-worksheet";
  sheetNo: string;
  entry: ZipEntry;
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
   * `cause` is the archive's `ZipCrc32MismatchError`. A part it does not need — one it skips, as
   * it skips `[Content_Types].xml`, or a sheet with `worksheets: "ignore"` — is passed over
   * without being inflated, so damage there goes unseen; `Workbook.read` checks every part. Set
   * `false` to read a damaged package as far as it goes.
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
export interface HandedOutPart {
  readonly chunks: AsyncIterable<Uint8Array | string>;
  /**
   * Called when the caller asks for the next event. Says what is left: nothing, the whole part (never started), or
   * the rest of it (left early with a `break`).
   */
  finish(): "nothing" | "all" | "rest";
  /** Read and discard whatever is left, through the same iterator the reader used. */
  drain(): Promise<void>;
}

export function handOut(source: AsyncIterable<Uint8Array | string>, what: string): HandedOutPart {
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
  TWaitingWorksheet = unknown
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

  protected _hyperlinkReadersBySheetNo?: Record<string, THyperlinkReader>;

  protected _workbookRelIdByTarget?: Record<string, string>;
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
  abstract _storeWaitingWorksheet(sheetNo: string, entry: ZipEntry): Promise<TWaitingWorksheet>;
  abstract _processWaitingWorksheets(
    waitingWorksheets: TWaitingWorksheet[]
  ): AsyncIterableIterator<WorksheetReadyEvent<TWorksheetReader>>;

  /** Release every stored worksheet that provides a `cleanup`, and wait until each is gone. */
  protected async _cleanupWaitingWorksheets(waitingWorksheets: TWaitingWorksheet[]): Promise<void> {
    await Promise.all(
      (waitingWorksheets as { cleanup?: () => Promise<void> }[]).map(async ws => {
        await ws?.cleanup?.();
      })
    );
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
    const stream = (this.stream = this._getStream(input || this.input));
    this._yieldPoint = createYieldBudget();
    const waitingWorksheets: TWaitingWorksheet[] = [];

    try {
      for await (const event of this._parseEntries(stream)) {
        if (event.eventType === "waiting-worksheet") {
          const stored = await this._storeWaitingWorksheet(event.sheetNo, event.entry);
          waitingWorksheets.push(stored);
        } else {
          yield event as ParseEvent<TWorksheetReader, THyperlinkReader>;
        }
      }
      yield* this._processWaitingWorksheets(waitingWorksheets);
    } finally {
      // On every way out — the end, an error, or a consumer leaving early,
      // which returns the generator and runs no `catch` — so a sheet stored
      // but never replayed does not leave its spool behind.
      await this._cleanupWaitingWorksheets(waitingWorksheets);
    }
  }

  private _emitEntry(payload: EntryPayload): void {
    if (this.options.entries === "emit") {
      this.emit("entry", payload);
    }
  }

  private async _parseRels(entry: IterableStreamLike<Uint8Array | string>): Promise<void> {
    const xform = new RelationshipsXform();
    this.workbookRels = await parseXformStream(xform, this._readPart(this._iterate(entry)));

    // Build fast lookup for worksheet relationship ids, keyed by zip path so absolute and `./` targets match.
    this._workbookRelIdByTarget = Object.create(null) as Record<string, string>;
    for (const rel of this.workbookRels ?? []) {
      if (rel?.Target && rel?.Id) {
        this._workbookRelIdByTarget[resolveRelTarget("xl", rel.Target)] = rel.Id;
      }
    }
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
    this._themeParts.set(path.toLowerCase(), text + decoder.decode());
  }

  /** The path of the part the workbook relates to as `type`, or `undefined` when it relates to none. */
  private _workbookPart(type: string): string | undefined {
    const relationship = this.workbookRels?.find(
      rel => rel.Type === type && (rel as { TargetMode?: string }).TargetMode !== "External"
    );
    return relationship === undefined
      ? undefined
      : resolveRelTarget("xl/", relationship.Target).toLowerCase();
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
    entry: IterableStreamLike<Uint8Array | string>
  ): Promise<void> {
    this._emitEntry({ type: "workbook" });
    const { createWorkbookPartReader } = await import("@excel/xlsb/read/parts");
    const reader = createWorkbookPartReader(XLSB_PATHS.workbook);
    await this._readXlsbRecords(entry, XLSB_PATHS.workbook, record => reader.add(record));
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
    entry: IterableStreamLike<Uint8Array | string>
  ): Promise<void> {
    const { createSharedStringsReader } = await import("@excel/xlsb/read/parts");
    const reader = createSharedStringsReader(XLSB_PATHS.sharedStrings);
    await this._readXlsbRecords(entry, XLSB_PATHS.sharedStrings, record => reader.add(record));
    this._xlsbSharedStrings = reader.finish().texts;
  }

  /** The style table, for the number formats that turn a serial into a date. */
  protected async _parseXlsbStyles(entry: IterableStreamLike<Uint8Array | string>): Promise<void> {
    // Load-bearing, despite rolldown reporting `INEFFECTIVE_DYNAMIC_IMPORT`: the streaming *writer*
    // imports this module statically (its `StreamedXlsbWorksheet` is built in a synchronous
    // constructor, so it has no choice), which is why the module cannot move into a chunk of its
    // own. It is still absent from a reader-only bundle — measured on
    // `console.log(Stream.WorkbookReader)` — and that is the consumer this protects.
    const { createStylesReader } = await import("@excel/xlsb/styles");
    const reader = createStylesReader(XLSB_PATHS.styles);
    await this._readXlsbRecords(entry, XLSB_PATHS.styles, record => reader.add(record));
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
    sheetNo: string
  ): IterableIterator<WorksheetReadyEvent<TWorksheetReader>> {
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
      part: `xl/worksheets/sheet${sheetNo}.bin`
    };
    (reader as { sheetNo?: number }).sheetNo = sheetNoNumber;
    // **By relationship, not by position.** `sheets[n - 1]` looks right and is wrong: a package numbers its worksheet
    // parts independently of the bundle, so a workbook with a chartsheet among its sheets has a hole in the worksheet
    // numbering and every sheet after it takes the previous one's name. The buffered reader carries the same warning
    // for the same file — `any_sheets.xlsb` is where it was found.
    const relId = this._workbookRelIdByTarget?.[`xl/worksheets/sheet${sheetNo}.bin`];
    const declared =
      relId === undefined
        ? undefined
        : this._xlsbWorkbook?.sheets?.find(sheet => sheet.relId === relId);
    if (declared !== undefined) {
      reader.name = declared.name;
      if (declared.state !== undefined) {
        reader.state = declared.state as never;
      }
    }
    yield { eventType: "worksheet", value: reader as unknown as TWorksheetReader };
  }

  protected *_parseWorksheet(
    iterator: AsyncIterable<unknown>,
    sheetNo: string
  ): IterableIterator<WorksheetReadyEvent<TWorksheetReader>> {
    this._emitEntry({ type: "worksheet", id: sheetNo });
    const sheetNoNumber = parseInt(sheetNo, 10);
    const worksheetReader = this._createWorksheetReader({
      id: sheetNoNumber,
      iterator,
      options: this.options as InternalWorksheetOptions
    });

    // Preserve original sheet index from the zip path. `worksheetReader.id` may be remapped
    // later using workbook metadata.
    (worksheetReader as { sheetNo?: number }).sheetNo = sheetNoNumber;

    const relId = this._workbookRelIdByTarget?.[`xl/${worksheetRelTarget(sheetNo)}`];
    const matchingSheet = relId ? this._sheetByRelId?.[relId] : undefined;
    if (matchingSheet) {
      worksheetReader.id = matchingSheet.id;
      worksheetReader.name = matchingSheet.name;
      worksheetReader.state = matchingSheet.state;
    }
    if (this.options.worksheets === "emit") {
      yield { eventType: "worksheet", value: worksheetReader };
    }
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

  protected async *_parseEntries(
    source: Readable
  ): AsyncIterableIterator<ParseEvent<TWorksheetReader, THyperlinkReader> | WaitingWorksheetEntry> {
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

    const emitWorksheets = this.options.worksheets === "emit";
    let current: ZipEntry | undefined;
    let completed = false;
    try {
      for await (const entry of this._iterate(zip)) {
        current = entry;
        let sheetNo;
        const normalizedPath = normalizeZipPath(entry.path);

        switch (normalizedPath) {
          case OOXML_PATHS.rootRels:
            break;
          case OOXML_PATHS.xlWorkbookRels:
            await this._parseRels(boundedPart(entry, this._maxEntrySize));
            break;
          case OOXML_PATHS.xlWorkbook:
            await this._parseWorkbook(boundedPart(entry, this._maxEntrySize));
            break;
          case OOXML_PATHS.xlSharedStrings:
            for await (const item of this._parseSharedStrings(
              boundedPart(entry, this._maxEntrySize)
            )) {
              yield { eventType: "shared-strings", value: item };
            }
            break;
          case OOXML_PATHS.xlStyles:
            await this._parseStyles(boundedPart(entry, this._maxEntrySize));
            break;
          case OOXML_PATHS.xlMetadata:
            await this._parseMetadata(boundedPart(entry, this._maxEntrySize));
            break;
          // **The binary package's three prerequisite parts.**
          //
          // Handled beside their XML counterparts rather than in a separate reader, because the thing that differs is
          // how a part is decoded and not how the package is walked: the ZIP iteration, the relationship resolution and
          // the `waiting-worksheet` spooling that copes with shared strings arriving *after* a sheet are all the same
          // problem in both containers, and were already solved here for one of them.
          default:
            if (normalizedPath.toLowerCase() === "xl/_rels/workbook.bin.rels") {
              await this._parseRels(boundedPart(entry, this._maxEntrySize));
              continue;
            }

            if (
              this.options.styles === "cache" &&
              /^xl\/theme\/[^/]+\.xml$/i.test(normalizedPath)
            ) {
              await this._parseTheme(normalizedPath, boundedPart(entry, this._maxEntrySize));
              continue;
            }

            switch (xlsbPartKind(normalizedPath)) {
              case "workbook":
                await this._parseXlsbWorkbook(boundedPart(entry, this._maxEntrySize));
                continue;
              case "sharedStrings":
                await this._parseXlsbSharedStrings(boundedPart(entry, this._maxEntrySize));
                continue;
              case "styles":
                await this._parseXlsbStyles(boundedPart(entry, this._maxEntrySize));
                continue;
              default:
                break;
            }

            // A part the caller has not asked for is not opened at all: it falls through to `autodrain`. One that
            // is handed out is drained once the caller moves past it — see `handOut`.
            sheetNo = emitWorksheets ? getXlsbWorksheetNo(normalizedPath)?.toString() : undefined;
            if (sheetNo) {
              // The same prerequisite test the XML branch makes, for the same reason: a cell record holds an index into
              // the shared-string table rather than a string, so a sheet that arrives first has to be spooled and come
              // back later. `_storeWaitingWorksheet` is shared.
              if (
                this._xlsbSharedStrings !== undefined &&
                !!this._xlsbWorkbook &&
                this._formattingRead()
              ) {
                const part = handOut(this._readPart(this._iterate(entry)), `worksheet ${sheetNo}`);
                yield* this._parseXlsbWorksheet(part.chunks, sheetNo);
                await releasePart(entry, part, false);
                continue;
              }
              yield { eventType: "waiting-worksheet", sheetNo, entry };
              continue;
            }

            sheetNo = emitWorksheets
              ? getWorksheetNoFromWorksheetPath(normalizedPath)?.toString()
              : undefined;
            if (sheetNo) {
              // Performance: only wait for sharedStrings when they are actually needed.
              // Also require workbook.xml to be parsed so worksheet name, id, and state
              // can be resolved from workbook metadata before the worksheet event fires.
              // With `styles: "cache"` the formatting too: Excel writes the styles part after the sheets, and a sheet
              // read first handed out every cell with no style — dates as serial numbers.
              const hasPrerequisites =
                !!this.workbookRels &&
                !!this.model &&
                (this.options.sharedStrings !== "cache" || !!this.sharedStrings) &&
                this._formattingRead();
              if (hasPrerequisites) {
                const part = handOut(this._readPart(this._iterate(entry)), `worksheet ${sheetNo}`);
                yield* this._parseWorksheet(part.chunks, sheetNo);
                await releasePart(entry, part, false);
                continue;
              } else {
                yield { eventType: "waiting-worksheet", sheetNo, entry };
                continue;
              }
            }

            sheetNo = getWorksheetNoFromWorksheetRelsPath(normalizedPath)?.toString();
            if (
              sheetNo &&
              (this.options.hyperlinks === "cache" || this.options.hyperlinks === "emit")
            ) {
              const source = boundedPart(entry, this._maxEntrySize);
              const part = handOut(
                this._readPart(this._iterate(source)),
                `the hyperlinks of sheet ${sheetNo}`
              );
              yield* this._parseHyperlinks(part.chunks, sheetNo);
              await releasePart(entry, part, true);
              continue;
            }
            break;
        }
        entry.autodrain();
      }
      completed = true;
      this._entriesRead = true;
      // Sheets are spooled until the workbook part names them, so none has been handed out yet: a package that never
      // delivered one is not a workbook, as `Workbook.read` reports it, rather than a read that ends with nothing.
      if (!this.model && !this._xlsbWorkbook) {
        throw new ExcelPackageError(
          "<input>",
          "not-a-workbook",
          `the package has neither ${OOXML_PATHS.xlWorkbook} nor ${XLSB_PATHS.workbook}, so it is not a workbook — it ` +
            `may be another kind of Office document (a .docx or .pptx), or a workbook that lost its workbook part`
        );
      }
    } catch (error) {
      // The part boundary: a position the part's content puts outside the grid is the part's `XlsxParseError`.
      throw current === undefined ? error : xlsxPartError(error, normalizeZipPath(current.path));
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

interface WaitingWorksheet {
  sheetNo: string;
  data: Uint8Array[];
  /**
   * Whether the spooled bytes are BIFF12 rather than XML.
   *
   * **The Node variant recorded this and the browser one did not.** A worksheet is spooled when the ZIP delivers it
   * before the workbook or shared strings it depends on, and the browser's replay called `_parseWorksheet`
   * unconditionally — so a legally-ordered XLSB whose sheet comes first had its BIFF12 records handed to an XML parser.
   * The Node path dispatches on exactly this field, which is why the two behaved differently on the same file.
   */
  isXlsb: boolean;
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

  async _storeWaitingWorksheet(sheetNo: string, entry: ZipEntry): Promise<WaitingWorksheet> {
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
          "<ReadableStream>",
          "read",
          `Buffered worksheet data exceeds limit of ${this._maxBufferedBytes} bytes. ` +
            "The XLSX file may be malicious (adversarial ZIP entry ordering) or too large " +
            "for streaming. Increase maxBufferedWorksheetBytes if this is expected."
        );
      }
      chunks.push(bytes);
    }
    // `.bin` is the container's own marker, and it is the same test the Node variant applies.
    return { sheetNo, data: chunks, isXlsb: /\.bin$/i.test(entry.path) };
  }

  async *_processWaitingWorksheets(
    waitingWorksheets: WaitingWorksheet[]
  ): AsyncIterableIterator<WorksheetReadyEvent<WorksheetReader>> {
    for (const ws of waitingWorksheets) {
      const part = handOut(this._readPart(ws.data), `worksheet ${ws.sheetNo}`);
      yield* ws.isXlsb
        ? this._parseXlsbWorksheet(part.chunks, ws.sheetNo)
        : this._parseWorksheet(part.chunks, ws.sheetNo);
      // Released as the Node variant's spool file is, so a sheet read out of order fails the same way on both.
      part.finish();
      ws.data.length = 0;
    }
  }
}

export { WorkbookReader };
