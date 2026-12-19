/**
 * WorkbookReader - Node.js Streaming Workbook Reader
 *
 * Extends base with file path support and temp file storage for large files.
 */

import { open } from "node:fs/promises";
import { Transform, Writable } from "node:stream";
import { pipeline } from "node:stream/promises";
import { join, resolve } from "path";

import type { RandomAccessReader } from "@archive/io/random-access";
import type { ZipEntry } from "@archive/unzip/stream";
import { ExcelFileError } from "@excel/errors";
import { HyperlinkReader } from "@excel/stream/hyperlink-reader";
import type {
  WorkbookReaderInput as CrossPlatformInput,
  DeclaredContentTypes,
  ParseEvent,
  StoredPart,
  WorkbookReaderOptions
} from "@excel/stream/workbook-reader.browser";
import {
  WorkbookReaderBase,
  WorkbookReaderOptionsSchema
} from "@excel/stream/workbook-reader.browser";
import { WorksheetReader } from "@excel/stream/worksheet-reader";
import { containerReadError } from "@excel/utils/container-errors";
import { fileSystemError } from "@excel/utils/file-path";
import { iterateStream } from "@excel/utils/iterate-stream";
import type { Readable } from "@stream";
import { createReadStream, createWriteStream, createTempDirSync, remove } from "@utils/fs";

// Re-export types
export type {
  WorkbookReaderOptions,
  InternalWorksheetOptions,
  SharedStringRichText,
  SharedStringValue,
  WorkbookRelationship,
  SheetMetadata,
  WorkbookModel,
  WorkbookPropertiesXform,
  ParseEventType,
  SharedStringEvent,
  WorksheetReadyEvent,
  HyperlinksEvent,
  ParseEvent
} from "@excel/stream/workbook-reader.browser";

/** What the Node streaming reader accepts — adds a file path. */
export type WorkbookReaderInput = string | CrossPlatformInput;

interface WaitingWorksheet extends StoredPart {
  /** The spool file. */
  path: string;
  /** The stream reading the spool back, once it is: closed by {@link StoredPart.cleanup} before the file goes. */
  reader?: ReturnType<typeof createReadStream>;
  writePromise: Promise<void>;
}

/**
 * Read a workbook — a file path, a stream, bytes or a Web stream — one part at a time: `parse()` yields an event per
 * worksheet (and, by the options, shared strings and hyperlinks), each worksheet a {@link WorksheetReader} whose
 * rows are read as they arrive. `read()` does the same and raises the events instead.
 */
class WorkbookReader extends WorkbookReaderBase<
  WorkbookReaderInput,
  WorksheetReader,
  HyperlinkReader,
  WaitingWorksheet
> {
  constructor(input: WorkbookReaderInput, options: WorkbookReaderOptions = {}) {
    super(input as CrossPlatformInput, options, WorksheetReader, HyperlinkReader);
    this.input = input as WorkbookReaderInput;
  }

  /**
   * A file is opened once, and both reads go through that one handle: `[Content_Types].xml` read from where the package
   * puts it before the walk — through the central directory, inflating that part alone — and the walk reading it from
   * the start. Opened twice, by its path, the two could read two different files, should it be replaced in between.
   *
   * Only a regular file is read ahead. A FIFO, a socket, `/dev/fd/N` can be read once, from the start, and only by the
   * walk.
   */
  protected override async _openInput(
    input: WorkbookReaderInput
  ): Promise<{ readonly stream: Readable; readonly contentTypes?: DeclaredContentTypes }> {
    if (typeof input !== "string") {
      return super._openInput(input as CrossPlatformInput);
    }
    const file = await open(input, "r");
    let contentTypes: DeclaredContentTypes | undefined;
    let seekable = false;
    try {
      const stats = await file.stat();
      seekable = stats.isFile();
      if (seekable) {
        contentTypes = await this._contentTypesFrom(fileReader(file, stats.size));
      }
    } catch {
      // A lookahead: what made it fail is met again by the walk, which reports it as every reader does.
    }
    // The handle closes when the stream does — read to its end, or destroyed by a read that ends early.
    const stream = file.createReadStream(seekable ? { start: 0 } : {});
    return {
      stream: stream as unknown as Readable,
      ...(contentTypes === undefined ? {} : { contentTypes })
    };
  }

  /**
   * A file path the system will not open is an `ExcelFileError`, as it is for `Workbook.readFile`: the stream
   * opened in {@link _getStream} reports its refusal only once it is read, so it surfaces here.
   */
  override async *parse(
    input?: WorkbookReaderInput,
    options?: WorkbookReaderOptions
  ): AsyncIterableIterator<ParseEvent<WorksheetReader, HyperlinkReader>> {
    const source = input ?? this.input;
    try {
      yield* super.parse(input, options);
    } catch (error) {
      const refused = (error as { path?: unknown; syscall?: unknown } | null) ?? {};
      if (
        typeof source === "string" &&
        typeof refused.path === "string" &&
        // Node reports the path as given, Bun resolved against the working directory.
        resolve(refused.path) === resolve(source) &&
        typeof refused.syscall === "string"
      ) {
        throw fileSystemError(source, "read", error);
      }
      throw error;
    }
  }

  async _storeWaitingWorksheet(
    part: string,
    isXlsb: boolean,
    arrival: number,
    entry: ZipEntry
  ): Promise<WaitingWorksheet> {
    let tmpDir: string | undefined;
    let spool: SpoolFile;
    try {
      tmpDir = createTempDirSync("documonster-");
      spool = spoolFile(join(tmpDir, "part"), this._source);
    } catch (error) {
      if (tmpDir !== undefined) {
        await remove(tmpDir);
      }
      throw spoolError(this._source, error);
    }
    const directory = tmpDir;
    const maxBytes = this._maxBufferedBytes;

    // One pipeline, so either end failing ends both: the part, which the walk is waiting to move past, and the file. A
    // part past the limit, or a file the system refuses to write, used to stop the file and leave the part half-read —
    // and the walk waiting for it forever.
    const writePromise = pipeline(
      entry,
      new Transform({
        transform: (chunk: Uint8Array, _encoding, callback) => {
          this._totalBufferedBytes += chunk.length;
          callback(
            this._totalBufferedBytes > maxBytes
              ? // The error the browser variant reports for the same limit, so a caller tests for one class on both.
                new ExcelFileError(
                  this._source,
                  "read",
                  `Buffered worksheet data exceeds limit of ${maxBytes} bytes. ` +
                    "The XLSX file may be malicious (adversarial ZIP entry ordering) or too large " +
                    "for streaming. Increase maxBufferedWorksheetBytes if this is expected."
                )
              : null,
            chunk
          );
        }
      }),
      spool.stream
    );
    // Awaited when the sheet is replayed; a sheet never replayed (the reader
    // left early, or failed first) must not turn its failure into an
    // unhandled rejection.
    writePromise.catch(() => {});

    // The file goes only once nothing has it open: removing a directory with
    // an open file fails on Windows and leaves it behind.
    let removed: Promise<void> | undefined;
    const stored: WaitingWorksheet = {
      part,
      isXlsb,
      arrival,
      path: spool.path,
      writePromise,
      cleanup: () =>
        (removed ??= Promise.all(
          [spool.file, stored.reader].map(stream =>
            stream === undefined ? Promise.resolve() : releaseFile(stream)
          )
        ).then(() => remove(directory)))
    };
    return stored;
  }

  async _storedWritten(stored: WaitingWorksheet): Promise<void> {
    // Spooling read the part through, so a damaged part — or one past the limit — fails here, as every reader reports it.
    try {
      await stored.writePromise;
    } catch (error) {
      throw containerReadError(error, undefined, undefined, this._sniffer?.leading);
    }
  }

  async *_storedChunks(stored: WaitingWorksheet): AsyncIterable<Uint8Array> {
    try {
      // Only the file is opened and read here, so whatever fails is the system refusing it — whether it refuses the
      // stream as it is made or once it is read.
      yield* iterateStream<Uint8Array>((stored.reader = createReadStream(stored.path)));
    } catch (error) {
      throw spoolError(this._source, error);
    } finally {
      await stored.cleanup();
    }
  }
}

/** The file `file` as random access reads, each at its own position, so a read ahead moves nothing the walk reads. */
function fileReader(file: Awaited<ReturnType<typeof open>>, size: number): RandomAccessReader {
  return {
    size,
    async read(start, end) {
      const out = new Uint8Array(end - start);
      let at = 0;
      while (at < out.length) {
        const { bytesRead } = await file.read(out, at, out.length - at, start + at);
        if (bytesRead === 0) {
          break;
        }
        at += bytesRead;
      }
      return out.subarray(0, at);
    }
  };
}

/** A temporary file a part is spooled to: the stream to write it through, and the file stream underneath. */
interface SpoolFile {
  readonly path: string;
  /** What the part is written through: the file's own failures come out of it as `ExcelFileError`s. */
  readonly stream: Writable;
  readonly file: ReturnType<typeof createWriteStream>;
}

/** The read's failure for a temporary file the system refused: the module's error, with the system's as the cause. */
function spoolError(source: string, error: unknown): ExcelFileError {
  return new ExcelFileError(
    source,
    "read",
    `a part that arrived before what it needs could not be kept in a temporary file: ${
      error instanceof Error ? error.message : String(error)
    }`,
    { cause: error }
  );
}

/**
 * A temporary file to spool a part to, written through a stream that fails as the read does: whatever the system
 * refuses — the file, a write, the close — fails it as {@link spoolError}, so the part it is piped from, and the walk
 * waiting on that part, fail with the module's error rather than the system's.
 */
function spoolFile(path: string, source: string): SpoolFile {
  const file = createWriteStream(path);
  // An `open` refused fails every write after it, and the close after a failed write fails too: the first failure is
  // the one to report.
  let failed: unknown;
  file.on("error", error => {
    failed ??= error;
  });
  const refused = (error: Error | null | undefined): ExcelFileError | null =>
    error ? spoolError(source, failed ?? error) : null;
  const stream = new Writable({
    write(chunk: Uint8Array, _encoding, callback) {
      file.write(chunk, error => callback(refused(error)));
    },
    // Written once the file is closed, not when its last byte is: a file the system fails to close — a full disk
    // reported on flush, an I/O error — has not been kept, and reading it back would read what was lost.
    final(callback) {
      let settled = false;
      const settle = (error: unknown): void => {
        if (!settled) {
          settled = true;
          callback(error === undefined ? null : spoolError(source, failed ?? error));
        }
      };
      file.once("error", settle);
      file.once("close", () => settle(failed));
      file.end();
    },
    destroy(error, callback) {
      releaseFile(file).then(() => callback(error), callback);
    }
  });
  return { path, stream, file };
}

/**
 * Destroy a file stream and wait until its descriptor is closed. Anything it
 * reports from here on concerns a read or write that was abandoned, so it is
 * dropped.
 */
function releaseFile(stream: {
  readonly closed: boolean;
  on(event: "error", listener: () => void): unknown;
  once(event: "close", listener: () => void): unknown;
  destroy(): unknown;
}): Promise<void> {
  if (stream.closed) {
    return Promise.resolve();
  }
  return new Promise(resolve => {
    stream.on("error", () => {});
    stream.once("close", () => resolve());
    stream.destroy();
  });
}

export { WorkbookReader, WorkbookReaderOptionsSchema };
