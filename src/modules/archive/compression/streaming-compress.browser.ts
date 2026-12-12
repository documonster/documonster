/**
 * Browser True Streaming Compression
 *
 * Uses native CompressionStream("deflate-raw") for real chunk-by-chunk streaming.
 * Falls back to buffered compression if not supported.
 *
 * Worker Pool: Optional off-main-thread streaming compression/decompression
 * to prevent UI blocking.
 *
 * API compatible with Node.js version - supports .on("data"), .on("end"), .write(callback), .end()
 */

import {
  hasDeflateRawWebStreams,
  hasDeflateRawCompressionStream,
  hasGzipCompressionStream,
  hasGzipDecompressionStream,
  hasDeflateCompressionStream,
  hasDeflateDecompressionStream,
  toNativeStreamChunk
} from "@archive/compression/compress.base";
import { gzipSync, gunzipSync, zlibSync, unzlibSync } from "@archive/compression/compress.browser";
import {
  deflateRawCompressed,
  inflateRaw,
  SyncDeflater as PureJsSyncDeflater
} from "@archive/compression/deflate-fallback";
import type { WorkerPool } from "@archive/compression/worker-pool/index.browser";
import { hasWorkerSupport } from "@archive/compression/worker-pool/pool.base";
import { DEFAULT_COMPRESS_LEVEL } from "@archive/core/defaults";
import { ArchiveWorkerStreamStartError, toDecompressionError } from "@archive/core/errors";
import { concatUint8Arrays } from "@utils/binary";
import { EventEmitter } from "@utils/event-emitter";

export type {
  DeflateStream,
  InflateStream,
  StreamingCodec,
  StreamCompressOptions,
  SyncDeflaterLike
} from "@archive/compression/streaming-compress.base";
import type {
  DeflateStream,
  InflateStream,
  StreamCallback,
  StreamCompressOptions
} from "@archive/compression/streaming-compress.base";
import { toError } from "@archive/compression/streaming-compress.base";
import { EMPTY_UINT8ARRAY } from "@archive/core/bytes";

export { hasWorkerSupport };

/** Shared error message constant */
const WRITE_AFTER_END_ERROR = "write after end";

/** Helper to handle errors with optional callback */
function handleError(emitter: EventEmitter, err: unknown, callback?: StreamCallback): void {
  const error = toError(err);
  if (callback) {
    callback(error);
  } else {
    emitter.emit("error", error);
  }
}

/**
 * Check if deflate-raw streaming compression is supported by this library.
 */
export function hasDeflateRaw(): boolean {
  return true;
}

// =============================================================================
// Base Codec - shared write/end/destroy lifecycle
// =============================================================================

/**
 * Async codec interface - abstracted write/end/close operations.
 */
interface AsyncCodecBackend {
  write(chunk: Uint8Array): Promise<void>;
  close(): Promise<void>;
  abort(err?: Error): void;
}

/**
 * Base streaming codec with unified lifecycle management.
 * Backend can emit events via the returned codec reference.
 *
 * Backpressure: each `write()` chains a deflate task onto `writeChain`.
 * Without throttling, a fast producer could enqueue thousands of tasks
 * (each retaining its input chunk) before the backend catches up. To
 * surface backpressure to the caller, we count pending writes; once the
 * count reaches `HIGH_WATER_MARK`, `write()` returns `false`. When the
 * count drops back below the mark, we emit `'drain'` so callers using
 * the standard Node Writable contract (`pipe()` / `pipeline()`) can
 * resume. This keeps memory bounded on slow backends or slow consumers.
 */
class AsyncStreamCodec extends EventEmitter {
  // Allow up to this many in-flight chunks before signalling backpressure.
  // 16 chunks × typical 64 KiB ≈ 1 MiB of in-flight retention, enough to
  // saturate the deflate backend without unbounded growth.
  private static readonly HIGH_WATER_MARK = 16;

  private ended = false;
  private destroyed = false;
  private writeChain: Promise<void> = Promise.resolve();
  private _backend: AsyncCodecBackend | null = null;
  private _pendingWrites = 0;
  private _needsDrain = false;

  setBackend(backend: AsyncCodecBackend): void {
    this._backend = backend;
  }

  write(chunk: Uint8Array, callback?: StreamCallback): boolean {
    if (this.ended) {
      handleError(this, new Error(WRITE_AFTER_END_ERROR), callback);
      return false;
    }

    if (chunk.byteLength === 0) {
      if (callback) {
        queueMicrotask(callback);
      }
      return true;
    }

    const backend = this._backend;
    if (!backend) {
      throw new Error("Backend not initialized");
    }

    this._pendingWrites++;
    const promise = this.writeChain.then(() => backend.write(chunk));
    this.writeChain = promise;

    promise
      .then(() => {
        if (!this.destroyed) {
          callback?.();
        }
      })
      .catch(err => {
        if (!this.destroyed) {
          handleError(this, err, callback);
        }
      })
      .finally(() => {
        this._pendingWrites--;
        if (
          this._needsDrain &&
          this._pendingWrites < AsyncStreamCodec.HIGH_WATER_MARK &&
          !this.destroyed
        ) {
          this._needsDrain = false;
          this.emit("drain");
        }
      });

    if (this._pendingWrites >= AsyncStreamCodec.HIGH_WATER_MARK) {
      this._needsDrain = true;
      return false;
    }
    return true;
  }

  end(callback?: StreamCallback): void {
    if (this.ended) {
      callback?.();
      return;
    }
    this.ended = true;

    const backend = this._backend;
    if (!backend) {
      throw new Error("Backend not initialized");
    }

    void this.writeChain
      .then(() => backend.close())
      .then(() => callback?.())
      .catch(err => handleError(this, err, callback));
  }

  destroy(err?: Error): void {
    this.ended = true;
    this.destroyed = true;
    this._backend?.abort(err);
    if (err) {
      this.emit("error", err);
    }
  }
}

// =============================================================================
// WebStream Codec - uses native CompressionStream/DecompressionStream
// =============================================================================

type WebStreamFormat = "deflate-raw" | "deflate" | "gzip";

/** What each Web Streams format is called in an error: `"deflate"` there is zlib's wrapper. */
const DECODED_FORMAT: Record<WebStreamFormat, string> = {
  "deflate-raw": "DEFLATE",
  deflate: "zlib",
  gzip: "gzip"
};

function createNativeWebStreamCodec(format: WebStreamFormat, isCompress: boolean): DeflateStream {
  const stream = isCompress
    ? new CompressionStream(format as CompressionFormat)
    : new DecompressionStream(format as CompressionFormat);
  const writer = stream.writable.getWriter() as WritableStreamDefaultWriter<Uint8Array>;
  const reader = stream.readable.getReader();

  const codec = new AsyncStreamCodec();
  let readLoopError: Error | null = null;
  // A `DecompressionStream` refuses damaged input with a bare `TypeError`; it is the input's fault, so it is the
  // archive's `ArchiveDecompressionError`, as the one-shot functions report it. Once the codec is aborted, a failure
  // is the abort's reason, which is the caller's and keeps its own class — as is a listener that threw.
  let aborted = false;
  let listenerError: Error | undefined;
  const typed = (err: unknown): Error => {
    if (listenerError !== undefined) {
      return listenerError;
    }
    return isCompress || aborted ? toError(err) : toDecompressionError(err, DECODED_FORMAT[format]);
  };

  const readLoop = (async (): Promise<void> => {
    try {
      while (true) {
        // Only the codec's own failure is a verdict on the data — not what a listener of its events throws.
        let next: ReadableStreamReadResult<Uint8Array>;
        try {
          next = await reader.read();
        } catch (err) {
          readLoopError = typed(err);
          codec.emit("error", readLoopError);
          return;
        }
        if (next.done) {
          break;
        }
        if (next.value) {
          codec.emit("data", next.value);
        }
      }
      codec.emit("end");
    } catch (err) {
      // A `data` or `end` listener threw. It is the caller's error, reported as it is; the native stream is
      // cancelled with it so a write or close still waiting on it settles, with that error rather than a hang.
      listenerError = toError(err);
      readLoopError = listenerError;
      reader.cancel(listenerError).catch(() => {});
      codec.emit("error", listenerError);
    }
  })();

  codec.setBackend({
    write: async chunk => {
      try {
        await writer.write(toNativeStreamChunk(chunk));
      } catch (err) {
        throw typed(err);
      }
    },
    close: async () => {
      try {
        await writer.close();
      } catch (err) {
        throw typed(err);
      }
      await readLoop;
      if (readLoopError) {
        throw toError(readLoopError);
      }
    },
    abort: err => {
      aborted = true;
      reader.cancel(err).catch(() => {});
      writer.abort(err).catch(() => {});
    }
  });

  return codec;
}

// =============================================================================
// Worker Codec - uses WorkerPool.openStream for true streaming in worker
// =============================================================================

function createWorkerStreamCodec(
  type: "deflate" | "inflate",
  pool: WorkerPool | undefined,
  level: number | undefined,
  allowTransfer: boolean | undefined
): DeflateStream {
  // The pool — its scheduler and the worker script it boots — is loaded when a stream first asks for a worker, so a
  // caller that never sets `useWorker` does not carry it in its bundle. Until it arrives, writes queue on the codec's
  // write chain like any other pending write.
  const loaded = import("@archive/compression/worker-pool/pool.browser");

  let endResolve: (() => void) | null = null;
  let endReject: ((err: Error) => void) | null = null;
  const endPromise = new Promise<void>((resolve, reject) => {
    endResolve = resolve;
    endReject = reject;
  });

  const codec = new AsyncStreamCodec();
  const opened = loaded
    .then(({ getDefaultWorkerPool }) =>
      (pool ?? getDefaultWorkerPool()).openStream(type, {
        level,
        allowTransfer,
        onData: chunk => codec.emit("data", chunk),
        onEnd: () => {
          codec.emit("end");
          endResolve?.();
        },
        onError: err => {
          codec.emit("error", err);
          endReject?.(err);
        }
      })
    )
    .catch((error: unknown) => {
      // The pool's chunk did not load, or the pool would not open a stream: nothing was sent
      throw new ArchiveWorkerStreamStartError(
        `Worker stream could not be opened: ${toError(error).message}`,
        { cause: error }
      );
    });
  // Rejections are taken by the write or close that awaits `opened`; this keeps one that nothing awaited — an abort
  // before the first write — from being reported as unhandled.
  opened.catch(() => {});

  // A worker that does not start — it timed out on a busy device, or failed to boot —
  // has been sent nothing, so the stream continues on the main thread with no loss.
  let fallback: DeflateStream | null = null;
  const toMainThread = (): DeflateStream => {
    if (!fallback) {
      fallback = createStreamCodec(type, { level, useWorker: false });
      fallback.on("data", (chunk: Uint8Array) => codec.emit("data", chunk));
      fallback.on("end", () => {
        codec.emit("end");
        endResolve?.();
      });
      fallback.on("error", (err: Error) => {
        codec.emit("error", err);
        endReject?.(err);
      });
    }
    return fallback;
  };
  const writeTo = (stream: DeflateStream, chunk: Uint8Array): Promise<void> =>
    new Promise((resolve, reject) => {
      stream.write(chunk, (err?: Error | null) => (err ? reject(err) : resolve()));
    });

  codec.setBackend({
    write: async chunk => {
      if (fallback) {
        return writeTo(fallback, chunk);
      }
      try {
        await (await opened).write(chunk);
      } catch (error) {
        if (!(error instanceof ArchiveWorkerStreamStartError)) {
          throw error;
        }
        await writeTo(toMainThread(), chunk);
      }
    },
    close: async () => {
      if (!fallback) {
        try {
          await (await opened).end();
        } catch (error) {
          if (!(error instanceof ArchiveWorkerStreamStartError)) {
            throw error;
          }
          toMainThread();
        }
      }
      const mainThread = fallback as DeflateStream | null;
      if (mainThread) {
        await new Promise<void>((resolve, reject) => {
          mainThread.end((err?: Error | null) => (err ? reject(err) : resolve()));
        });
      }
      await endPromise;
    },
    abort: err => {
      endResolve?.();
      const mainThread = fallback as DeflateStream | null;
      if (mainThread) {
        mainThread.destroy();
      } else {
        void opened.then(stream => stream.abort(err?.message));
      }
    }
  });

  return codec;
}

// =============================================================================
// Buffered Codec - fallback when no native streaming available
// =============================================================================

class BufferedCodec extends EventEmitter {
  private readonly chunks: Uint8Array[] = [];
  private ended = false;

  constructor(private readonly process: (data: Uint8Array) => Uint8Array) {
    super();
  }

  write(chunk: Uint8Array, callback?: StreamCallback): boolean {
    if (this.ended) {
      handleError(this, new Error(WRITE_AFTER_END_ERROR), callback);
      return false;
    }

    if (chunk.byteLength === 0) {
      if (callback) {
        queueMicrotask(callback);
      }
      return true;
    }

    this.chunks.push(chunk);
    if (callback) {
      queueMicrotask(callback);
    }
    return true;
  }

  end(callback?: StreamCallback): void {
    if (this.ended) {
      callback?.();
      return;
    }
    this.ended = true;

    const chunkCount = this.chunks.length;
    const data =
      chunkCount === 0
        ? EMPTY_UINT8ARRAY
        : chunkCount === 1
          ? this.chunks[0]
          : concatUint8Arrays(this.chunks);
    this.chunks.length = 0;

    try {
      const result = this.process(data);
      this.emit("data", result);
      this.emit("end");
      callback?.();
    } catch (err) {
      handleError(this, err, callback);
    }
  }

  destroy(err?: Error): void {
    this.ended = true;
    this.chunks.length = 0;
    if (err) {
      this.emit("error", err);
    }
  }
}

// =============================================================================
// Stored-block Codec - DEFLATE at level 0, incrementally
// =============================================================================

/**
 * DEFLATE at level 0 — stored blocks — written as the input arrives. A `CompressionStream` takes no level, so given
 * level 0 it compressed what the caller asked to store, as `compress` and `compressSync` do not: the three disagreed.
 * Storing needs no compressor, so this one is `SyncDeflater`'s, and holds nothing back but its block framing.
 */
class StoredBlockCodec extends EventEmitter {
  private readonly deflater = new PureJsSyncDeflater(0);
  private ended = false;

  write(chunk: Uint8Array, callback?: StreamCallback): boolean {
    if (this.ended) {
      handleError(this, new Error(WRITE_AFTER_END_ERROR), callback);
      return false;
    }
    try {
      const out = this.deflater.write(chunk);
      if (out.length > 0) {
        this.emit("data", out);
      }
      if (callback) {
        queueMicrotask(callback);
      }
      return true;
    } catch (err) {
      handleError(this, err, callback);
      return false;
    }
  }

  end(callback?: StreamCallback): void {
    if (this.ended) {
      callback?.();
      return;
    }
    this.ended = true;
    try {
      const tail = this.deflater.finish();
      if (tail.length > 0) {
        this.emit("data", tail);
      }
      this.emit("end");
      callback?.();
    } catch (err) {
      handleError(this, err, callback);
    }
  }

  destroy(err?: Error): void {
    this.ended = true;
    if (err) {
      this.emit("error", err);
    }
  }
}

// =============================================================================
// Factory - select best codec based on environment and options
// =============================================================================

function createStreamCodec(
  type: "deflate" | "inflate",
  options: StreamCompressOptions
): DeflateStream {
  const level = type === "deflate" ? (options.level ?? DEFAULT_COMPRESS_LEVEL) : undefined;

  if (options.useWorker && hasWorkerSupport()) {
    return createWorkerStreamCodec(
      type,
      options.workerPool as WorkerPool | undefined,
      level,
      options.allowTransfer
    );
  }

  // Level 0 stores: nothing for a compressor to do, and a `CompressionStream` cannot be told not to compress.
  if (type === "deflate" && level === 0) {
    return new StoredBlockCodec();
  }

  // Use native CompressionStream/DecompressionStream when the required
  // direction is available. Compression only needs CompressionStream;
  // decompression only needs DecompressionStream.
  if (type === "deflate" ? hasDeflateRawCompressionStream() : hasDeflateRawWebStreams()) {
    return createNativeWebStreamCodec("deflate-raw", type === "deflate");
  }

  return new BufferedCodec(
    type === "deflate" ? data => deflateRawCompressed(data, level) : inflateRaw
  );
}

// =============================================================================
// Public API
// =============================================================================

/**
 * Create a streaming DEFLATE compressor
 */
export function createDeflateStream(options: StreamCompressOptions = {}): DeflateStream {
  return createStreamCodec("deflate", options);
}

/**
 * Create a streaming INFLATE decompressor
 */
export function createInflateStream(options: StreamCompressOptions = {}): InflateStream {
  return createStreamCodec("inflate", options);
}

// =============================================================================
// GZIP / ZLIB Streaming - unified factory pattern
// =============================================================================

export type GzipStream = DeflateStream;
export type GunzipStream = InflateStream;
export type ZlibStream = DeflateStream;
export type UnzlibStream = InflateStream;

interface WrappedCodecConfig {
  format: WebStreamFormat;
  hasNative: () => boolean;
  compressFallback: (data: Uint8Array, level: number) => Uint8Array;
  decompressFallback: (data: Uint8Array) => Uint8Array;
}

const GZIP_CONFIG: WrappedCodecConfig = {
  format: "gzip",
  hasNative: () => hasGzipCompressionStream() && hasGzipDecompressionStream(),
  compressFallback: (data, level) => gzipSync(data, { level }),
  decompressFallback: gunzipSync
};

const ZLIB_CONFIG: WrappedCodecConfig = {
  format: "deflate",
  hasNative: () => hasDeflateCompressionStream() && hasDeflateDecompressionStream(),
  compressFallback: (data, level) => zlibSync(data, { level }),
  decompressFallback: unzlibSync
};

function createWrappedStream(
  config: WrappedCodecConfig,
  isCompress: boolean,
  options: StreamCompressOptions
): DeflateStream {
  if (config.hasNative()) {
    return createNativeWebStreamCodec(config.format, isCompress);
  }
  const level = isCompress ? (options.level ?? DEFAULT_COMPRESS_LEVEL) : DEFAULT_COMPRESS_LEVEL;
  return new BufferedCodec(
    isCompress ? data => config.compressFallback(data, level) : config.decompressFallback
  );
}

/** Create a streaming GZIP compressor */
export function createGzipStream(options: StreamCompressOptions = {}): GzipStream {
  return createWrappedStream(GZIP_CONFIG, true, options);
}

/** Create a streaming GZIP decompressor */
export function createGunzipStream(options: StreamCompressOptions = {}): GunzipStream {
  return createWrappedStream(GZIP_CONFIG, false, options);
}

/** The browser has one gzip compressor; see the Node variant for what this is for. */
export type GzipEncoder = GzipStream;

/**
 * Create a gzip compressor for a stream that is compressed once and kept, such as a
 * `.tar.gz`. Where the runtime has no `CompressionStream("gzip")` this compresses with
 * `gzipSync` and its output is that function's, byte for byte; the native encoder
 * cannot be given a level and encodes differently, so its output is only guaranteed to
 * decompress to the same bytes.
 *
 * @internal
 */
export function createGzipEncoder(options: StreamCompressOptions = {}): GzipEncoder {
  return createGzipStream(options);
}

/** Create a streaming Zlib compressor */
export function createZlibStream(options: StreamCompressOptions = {}): ZlibStream {
  return createWrappedStream(ZLIB_CONFIG, true, options);
}

/** Create a streaming Zlib decompressor */
export function createUnzlibStream(options: StreamCompressOptions = {}): UnzlibStream {
  return createWrappedStream(ZLIB_CONFIG, false, options);
}

// =============================================================================
// Synchronous stateful deflater (Browser — pure JS)
// =============================================================================

/**
 * Browser synchronous deflater — re-exports the pure-JS `SyncDeflater`
 * from deflate-fallback.ts which maintains a LZ77 sliding window and
 * bit-stream state across `write()` calls.
 */
export { PureJsSyncDeflater as SyncDeflater };

/**
 * Returns true when the browser supports native `CompressionStream("deflate-raw")`,
 * signalling that `push()` should prefer the async path over `SyncDeflater`.
 *
 * Only checks for compression support — decompression is not needed for writing.
 */
export function hasNativeAsyncDeflate(): boolean {
  return hasDeflateRawCompressionStream();
}
