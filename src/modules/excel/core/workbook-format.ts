/**
 * Workbook package format dispatch.
 *
 * XLSX and XLSB are two encodings of the same document, so the canonical IO functions treat
 * the format as a choice rather than exposing a second API. This module holds the choosing.
 *
 * ## The cost of detection is charged carefully
 *
 * Both formats are OPC ZIP packages and the only reliable difference is which workbook part
 * is present, so detecting one means reading the ZIP central directory. Two things make that
 * cheap enough to do unconditionally, and both were mistakes worth avoiding rather than
 * hypotheticals:
 *
 *  * **The input is normalised once.** A base64 string is decoded a single time and the bytes
 *    are handed to whichever loader runs. Sniffing on the string and then letting the loader
 *    decode it again doubles the work and the peak memory on the largest input a caller can
 *    supply.
 *  * **A file path is decided by its extension.** `readFile` on Node streams the ZIP rather
 *    than buffering it, which is a real advantage for a large XLSX; sniffing would mean
 *    reading the tail first and giving that up. `.xlsb` selects the binary reader, everything
 *    else keeps the streaming path, and an explicit `format` overrides both.
 *
 * ## The XLSB reader and writer are loaded on demand
 *
 * Only the *detection* is unconditional, and it lives in `xlsb/detect.ts` for that reason: it is
 * a ZIP central-directory scan and nothing more. Everything that acts on the answer —
 * `parseXlsbPackage`, `commitXlsbRead`, `writeXlsbPackage` — is reached through `await import()`,
 * which the functions below can do because they are all async already.
 *
 * This paragraph used to be a single sentence at the bottom of the file asserting the same thing
 * while the imports at the top were static, and the difference was measurable: `Workbook.read`
 * eagerly bundled the whole binary reader and `Workbook.toBuffer` the whole binary writer, in both
 * cases to decide they were not needed. It also made the streaming paths' own `await import()` of
 * those two modules ineffective — a module that is statically imported anywhere in the graph is
 * hoisted into the main chunk, so nobody's dynamic import of it can move it out.
 */

import { startsLikeZip } from "@archive/core/read-failure";
import { refuseReadLosses, refuseUnsupported } from "@excel/core/unsupported";
import type { WorkbookData } from "@excel/core/workbook-core";
import { getWorkbookModel } from "@excel/core/workbook-model";
import { ExcelPackageError } from "@excel/errors";
import { containerReadLimits } from "@excel/utils/container-errors";
import type { ContainerReadOptions } from "@excel/utils/container-errors";
import { isXlsWorkbook } from "@excel/xls/detect";
import type { XlsReadDiagnostics } from "@excel/xls/read/workbook";
import { sniffTextWorkbook } from "@excel/xls/text/detect";
import type { TextWorkbookReadDiagnostics } from "@excel/xls/text/read-common";
import { isXlsbPackage } from "@excel/xlsb/detect";
import type { ZipWriterOptions } from "@excel/xlsx/types";
import { base64ToUint8Array } from "@utils/utils";

/**
 * Package formats the canonical IO functions can read and write.
 *
 * `"xls"` reads what Excel opens as a `.xls`: a BIFF8 workbook in an OLE compound file, and the two text formats
 * that commonly carry that extension — an HTML table export and Excel 2003 XML (SpreadsheetML). It writes BIFF8.
 */
export type WorkbookFormat = "xlsx" | "xlsb" | "xls";

/**
 * Normalise a byte input to a `Uint8Array`, decoding base64 at most once.
 *
 * Returns `undefined` for anything that is not *definitely* bytes, and the exhaustiveness
 * matters more than it looks. The obvious shape for the last branch is "otherwise it is an
 * ArrayBufferView", which for a caller who passed `{}` produces
 * `new Uint8Array(undefined, undefined, undefined)` — an empty buffer. The XLSX loader's type
 * guard then never sees the original value, and instead of "is it a supported JavaScript
 * type?" the caller is told the ZIP has no central directory. Declining to normalise leaves
 * the guard able to do its job.
 */
export function normalizeBytes(
  data: Uint8Array | ArrayBuffer | ArrayBufferView | string,
  base64: boolean | undefined
): Uint8Array | undefined {
  if (typeof data === "string") {
    // Only a base64 string is bytes; a bare string is a caller error the loader reports.
    return base64 ? base64ToUint8Array(data) : undefined;
  }
  if (data instanceof Uint8Array) {
    return data;
  }
  if (isArrayBufferLike(data)) {
    return new Uint8Array(data);
  }
  if (ArrayBuffer.isView(data)) {
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  }
  return undefined;
}

/**
 * Whether `value` is an `ArrayBuffer` (or `SharedArrayBuffer`), from this realm or another. `instanceof` fails for one
 * made by an iframe, a worker or `node:vm`, and the read then reported the bytes as "not a supported type".
 */
export function isArrayBufferLike(value: unknown): value is ArrayBuffer {
  const tag = Object.prototype.toString.call(value);
  return tag === "[object ArrayBuffer]" || tag === "[object SharedArrayBuffer]";
}

/**
 * Decide which format some bytes are.
 *
 * A ZIP package is XLSB or XLSX by its workbook part; a compound file holding a `Workbook` stream, an HTML table
 * export or a SpreadsheetML document is `"xls"` — each test looks at the first bytes or the CFB directory only.
 * Falls back to `"xlsx"` for anything unrecognisable so the XLSX loader produces the error. A message from a loader
 * that tried to read the file says more than one from a sniffer that declined to.
 */
export function detectFormat(
  bytes: Uint8Array | undefined,
  zip?: ContainerReadOptions
): WorkbookFormat {
  if (!bytes) {
    return "xlsx";
  }
  const { maxEntries, maxEntrySize } = containerReadLimits(zip);
  if (isXlsbPackage(bytes, { maxEntries, maxEntrySize })) {
    return "xlsb";
  }
  return isXlsWorkbook(bytes) || sniffTextWorkbook(bytes) !== undefined ? "xls" : "xlsx";
}

/**
 * Resolve the format to read as, refusing a request that would silently lose everything.
 *
 * Detection runs even when the caller states a format, so a caller who asked for the wrong one
 * is told so here, by name, before a loader is chosen. The XLSX loader refuses a package without
 * `xl/workbook.xml` too, and says the same of an XLSB package, but only once it has walked the
 * parts.
 *
 * The XLSX → XLSB direction needs no special handling: the XLSB reader already reports a missing
 * `xl/workbook.bin` by name. A `.xls` asked for as either OOXML format, or an OOXML package asked
 * for as `"xls"`, is refused here, since neither reader would get past its first bytes.
 *
 * Detection costs one central-directory scan, which is O(entries) and measured within noise of
 * a read that then parses the package anyway — so it is not worth a second code path to skip.
 */
export function resolveReadFormat(
  bytes: Uint8Array | undefined,
  requested: WorkbookFormat | undefined,
  zip?: ContainerReadOptions
): WorkbookFormat {
  const detected = detectFormat(bytes, zip);
  if (requested === "xlsx" && detected === "xlsb") {
    throw new ExcelPackageError(
      "<buffer>",
      "format-mismatch",
      `the package contains xl/workbook.bin, so it is XLSB, but format: "xlsx" was requested. ` +
        `Omit the format to detect it, or pass format: "xlsb".`
    );
  }
  if (requested !== undefined && requested !== "xls" && detected === "xls") {
    throw new ExcelPackageError(
      "<buffer>",
      "format-mismatch",
      `the input is a .xls workbook, but format: "${requested}" was requested. ` +
        `Omit the format to detect it, or pass format: "xls".`
    );
  }
  if (requested === "xls" && bytes && detected !== "xls" && startsLikeZip(bytes)) {
    throw new ExcelPackageError(
      "<buffer>",
      "format-mismatch",
      `the input is an ${detected.toUpperCase()} package, but format: "xls" was requested. ` +
        `Omit the format to detect it, or pass format: "${detected}".`
    );
  }
  return requested ?? detected;
}

/** The format a file path's extension names: `.xlsb`, `.xls`, or XLSX for anything else. */
export function formatFromPath(path: string): WorkbookFormat {
  return /\.xlsb$/i.test(path) ? "xlsb" : /\.xls$/i.test(path) ? "xls" : "xlsx";
}

/** The options of a workbook read the XLSB reader acts on. */
export interface XlsbReadInput {
  readonly blankCells?: "keep" | "collapse";
  readonly formulas?: "preserve" | "cached" | "error";
  readonly maxRows?: number;
  readonly maxCols?: number;
  readonly zip?: ContainerReadOptions;
}

/** The options of a workbook write the XLSB writer acts on. */
export interface XlsbWriteInput {
  readonly unsupported?: "error" | "ignore";
  readonly zip?: ZipWriterOptions;
}

/**
 * A read's options as the XLSB reader takes them — every option `Workbook.read` documents for both formats, so a
 * limit set on a read holds whichever container the bytes turn out to be. One mapping for every XLSB entry point
 * (`read`, `readFile`, `readWithDiagnostics`, `readStream` with `format: "xlsb"`).
 */
export function xlsbReadOptions(options: XlsbReadInput | undefined): XlsbReadInput {
  return {
    ...(options?.blankCells === undefined ? {} : { blankCells: options.blankCells }),
    ...(options?.formulas === undefined ? {} : { formulas: options.formulas }),
    ...(options?.maxRows === undefined ? {} : { maxRows: options.maxRows }),
    ...(options?.maxCols === undefined ? {} : { maxCols: options.maxCols }),
    ...(options?.zip === undefined ? {} : { zip: options.zip })
  };
}

/**
 * Read XLSB bytes into a workbook.
 *
 * Content the reader could not recover is reported the same way the writer reports content it cannot
 * express, and for the same reason: a converter that loses cells without saying so is worse than one
 * that stops. The two differ in their **default**, and deliberately —
 *
 * - Writing defaults to `"error"`. The workbook is in memory and complete, so a loss is the writer's
 *   limitation and refusing costs the caller nothing they had.
 * - Reading defaults to `"ignore"`. The loss already happened, in a file someone else wrote; a reader
 *   that refuses a real workbook because seven of its cells use a record whose layout is unestablished
 *   is a reader nobody can use. `"error"` is for a caller who would rather stop than convert something
 *   incomplete, which is the converter's position rather than the viewer's.
 *
 * Either way the thrown error carries the list on `items`, so a caller does not parse the message.
 *
 * **The check happens before anything is applied.** The package is read into a workbook of its own, the
 * policy is evaluated against that read's diagnostics, and only then is the caller's workbook
 * given its contents (`adoptWorkbookContents`) — so a rejected read leaves the target exactly as it
 * was. Checking afterwards, which is what this did first, made `"error"` mean "replace the workbook, then report failure": a rejection
 * the caller could not recover from, and the opposite of what the scratch workbook was added for.
 */
export async function readXlsbInto(
  workbook: WorkbookData,
  bytes: Uint8Array,
  source?: string,
  options: XlsbReadInput & { readonly unsupported?: "error" | "ignore" } = {}
): Promise<WorkbookData> {
  const { commitXlsbRead, parseXlsbPackage } = await import("@excel/xlsb/read/package");
  const parsed = await parseXlsbPackage(bytes, source, xlsbReadOptions(options));
  refuseReadLosses(parsed.diagnostics.lost, options, "XLSB");
  commitXlsbRead(workbook, parsed);
  // The origin travels with the commit, so a workbook read from a buffer does not keep the path of a
  // file it used to hold — which is what the XLSX reader does, and what a relative path resolved
  // against a stale origin would get wrong.
  workbook.sourceFilePath = source;
  return workbook;
}

/** The options of a workbook read the `.xls` readers act on. */
export interface XlsReadInput {
  readonly blankCells?: "keep" | "collapse";
  readonly formulas?: "preserve" | "cached" | "error";
  readonly maxRows?: number;
  readonly maxCols?: number;
  readonly password?: string;
  readonly unsupported?: "error" | "ignore";
  /** Applied to a BIFF8 file's compound-file streams; a text `.xls` has no container — see `XlsReadInput.zip`. */
  readonly zip?: ContainerReadOptions;
}

/**
 * Which `.xls` reader `bytes` need: the BIFF8 one for a compound file, or one of the text readers for the HTML and
 * SpreadsheetML files Excel also opens under that extension. `undefined` for anything else.
 */
export function xlsKind(bytes: Uint8Array): "biff" | "html" | "spreadsheetml" | undefined {
  return isXlsWorkbook(bytes) ? "biff" : sniffTextWorkbook(bytes);
}

/**
 * Read `.xls` bytes into a workbook — BIFF8, an HTML table export or SpreadsheetML, whichever they are — with the
 * contract of {@link readXlsbInto}: read into a scratch workbook, refuse under `unsupported: "error"` before the target
 * is touched, then replace its contents. Every reader is loaded on demand.
 */
export async function readXlsInto(
  workbook: WorkbookData,
  bytes: Uint8Array,
  source: string | undefined,
  options: XlsReadInput = {}
): Promise<WorkbookData> {
  const parsed = await parseXlsBytes(bytes, source, options);
  refuseReadLosses(parsed.diagnostics.lost, options, XLS_CONTAINER[parsed.kind]);
  const { adoptWorkbookContents } = await import("@excel/core/model-load");
  adoptWorkbookContents(workbook, parsed.workbook);
  workbook.sourceFilePath = source;
  return workbook;
}

/** A `.xls` read but not yet applied, with which of the three readers produced it. */
export type ParsedXlsBytes =
  | {
      readonly kind: "biff";
      readonly workbook: WorkbookData;
      readonly diagnostics: XlsReadDiagnostics;
    }
  | {
      readonly kind: "html" | "spreadsheetml";
      readonly workbook: WorkbookData;
      readonly diagnostics: TextWorkbookReadDiagnostics;
    };

/** The name each `.xls` reader refuses under, for the error's `operation`. */
const XLS_CONTAINER = { biff: "XLS", html: "HTML", spreadsheetml: "SpreadsheetML" } as const;

/**
 * Read `.xls` bytes — whichever of the three kinds they are — into a workbook of their own, touching no caller's.
 * The one parse both `readXlsInto` and `Workbook.readWithDiagnostics` commit from.
 */
export async function parseXlsBytes(
  bytes: Uint8Array,
  source: string | undefined,
  options: XlsReadInput = {}
): Promise<ParsedXlsBytes> {
  // Each reader remembers what it dropped on the model it returns (`droppedWhenRead`, see `readLossItems`), leaving out
  // what it reports but keeps — a text read's "kept as text", the BIFF8 reader's `keptButReported`.
  return parseXlsKind(bytes, source, options);
}

async function parseXlsKind(
  bytes: Uint8Array,
  source: string | undefined,
  options: XlsReadInput
): Promise<ParsedXlsBytes> {
  const limits = {
    ...(options.maxRows === undefined ? {} : { maxRows: options.maxRows }),
    ...(options.maxCols === undefined ? {} : { maxCols: options.maxCols })
  };
  const kind = xlsKind(bytes);
  switch (kind) {
    case "biff": {
      const { parseXlsWorkbook } = await import("@excel/xls/read/workbook");
      const parsed = await parseXlsWorkbook(bytes, source, {
        ...limits,
        ...(options.blankCells === undefined ? {} : { blankCells: options.blankCells }),
        ...(options.formulas === undefined ? {} : { formulas: options.formulas }),
        ...(options.password === undefined ? {} : { password: options.password }),
        ...(options.zip === undefined ? {} : { zip: options.zip })
      });
      return { kind, ...parsed };
    }
    case "html": {
      const { parseHtmlWorkbook } = await import("@excel/xls/text/html/read");
      return { kind, ...parseHtmlWorkbook(bytes, limits) };
    }
    case "spreadsheetml": {
      const { parseSpreadsheetMl } = await import("@excel/xls/text/spreadsheetml/read");
      return { kind, ...parseSpreadsheetMl(bytes, limits) };
    }
    default:
      throw new ExcelPackageError(
        source ?? "<buffer>",
        "not-a-workbook",
        "not a .xls workbook — neither a BIFF8 compound file, an HTML table nor an Excel 2003 XML spreadsheet"
      );
  }
}

/**
 * Serialise a workbook as a BIFF8 `.xls`, encrypted with RC4 CryptoAPI — what Excel writes for a password to open —
 * when `options.password` is given. Content the writer cannot carry is reported and, by default, refused, as
 * {@link writeXlsbBytes} does.
 */
export async function writeXlsBytes(
  workbook: WorkbookData,
  options: { readonly unsupported?: "error" | "ignore"; readonly password?: string } = {}
): Promise<Uint8Array> {
  const { writeXlsPackage } = await import("@excel/xls/write/package");
  const written = await writeXlsPackage(getWorkbookModel(workbook), {
    registeredFunctions: workbook.userFunctions,
    ...(options.password === undefined ? {} : { password: options.password })
  });
  refuseUnsupported(written.unsupported, options, "XLS");
  return written.bytes;
}

/**
 * Serialise a workbook as XLSB.
 *
 * Content the writer cannot express is reported and, by default, refused. That is the whole point of
 * the default: a converter that loses formulas, tables or conditional formatting without saying so is
 * worse than one that stops, because the loss is discovered by whoever opens the file next. The caller
 * can opt out with `unsupported: "ignore"` once they know what they are giving up.
 *
 * The report names cells by address (`Sheet1!B4: rich text`) and everything else by sheet
 * (`Sheet1: table (2)`) or by name (`Sales: defined name definition`).
 */
export async function writeXlsbBytes(
  workbook: WorkbookData,
  options: XlsbWriteInput = {}
): Promise<Uint8Array> {
  const model = getWorkbookModel(workbook);
  // **An unchanged package comes back exactly as it arrived.**
  //
  // The comparison is against a hash taken when the workbook was read, and it is safe to act on because
  // `writeXlsbPackage` reads nothing but the model: an unchanged model would produce equivalent bytes regardless.
  // What the original adds is fidelity for the parts this library understands imperfectly — a macro project, a
  // chart it did not model, a pivot cache it rebuilt approximately. Those survive a read-and-write untouched
  // instead of being reconstructed from what was understood of them.
  //
  // `unsupported` is deliberately not consulted. There is nothing to refuse: nothing is being dropped, because
  // nothing is being rewritten. Reporting a loss here would describe a package that is not the one returned.
  //
  // Explicit `zip` settings are a request about the container itself — a compression level, a timestamp — which the
  // original bytes cannot honour, so a write that gives them is rebuilt.
  const original = await unchangedSourceBytes(workbook, model, options);
  if (original !== undefined) {
    return original;
  }
  // Loaded only now, so an unchanged package — which returns above — never pays for the writer.
  const { writeXlsbPackage } = await import("@excel/xlsb/write/package");
  const written = await writeXlsbPackage(model, {
    releasedMedia: workbook._releasedMedia,
    registeredFunctions: workbook.userFunctions,
    // The same stamp the XLSX writer uses, so one workbook written twice gives identical bytes.
    modTime: model.modified ?? model.created,
    ...(options.zip === undefined ? {} : { zip: options.zip })
  });
  refuseUnsupported(written.unsupported, options);
  return written.bytes;
}

/**
 * Write an XLSB package straight into a sink, one part at a time.
 *
 * The same `writeXlsbPackage` as {@link writeXlsbBytes} — the only difference is where the parts go, which is
 * the whole point of `PackageSink`. So the loss report and its `unsupported` policy are shared too, through
 * {@link refuseUnsupported}: a caller must not get a different answer about what was dropped depending on
 * whether they asked for bytes or a stream.
 *
 * **The refusal happens after the parts are written**, which is a real difference worth naming. A buffered write
 * can refuse before anything leaves the process; a streamed one has already sent bytes downstream by the time
 * the report is complete, so `unsupported: "error"` throws *and* the sink has received a package. That is
 * inherent to streaming rather than a flaw here — the alternative is to buffer, which is the mode the caller
 * chose against — and it is why the default for a stream is worth thinking about at the call site.
 */
export async function writeXlsbToStream(
  workbook: WorkbookData,
  stream: unknown,
  options: XlsbWriteInput = {}
): Promise<void> {
  const [{ streamXlsbPackage }, { createXlsbZipWriter }] = await Promise.all([
    import("@excel/core/xlsb-stream"),
    import("@excel/core/xlsb-zip")
  ]);
  const model = getWorkbookModel(workbook);
  // **The same unchanged-package passthrough `writeXlsbBytes` does, because the guarantee is about the workbook and
  // not about which entry point asked for it.**
  //
  // This entry point rebuilt unconditionally, so one unmodified workbook produced two different packages depending on
  // whether the caller wanted bytes or a stream: measured on `poi-sample.xlsb`, 10,843 bytes from `toBuffer` and 8,061
  // from here. The missing 2,782 are exactly what the passthrough exists to protect — parts this library models
  // imperfectly, kept as Excel wrote them.
  //
  // Written through the sink rather than returned, so the caller's stream receives the original bytes as one part-less
  // copy of the archive. There is nothing to refuse: nothing is being rewritten, so nothing is being dropped.
  const original = await unchangedSourceBytes(workbook, model, options);
  if (original !== undefined) {
    await writeBytesToStream(stream, original);
    return;
  }
  // The policy is applied *inside*, before the archive is finalised — see `streamXlsbPackage`'s `refuse`. Applying it
  // here, after the call returned, meant the destination already held a complete package when the error was thrown.
  const modTime = options.zip?.modTime ?? model.modified ?? model.created;
  await streamXlsbPackage(
    model,
    stream as never,
    () => createXlsbZipWriter({ ...options.zip, modTime }),
    {
      refuse: unsupported => refuseUnsupported(unsupported, options),
      releasedMedia: workbook._releasedMedia,
      registeredFunctions: workbook.userFunctions
    }
  );
}

/**
 * The bytes of the XLSB package `workbook` was read from, when a write may return them as they are: `model` still
 * hashes to what that package hashed to, and the write asks nothing of the container (`zip`) the original cannot
 * honour. The hash, and the SHA-256 under it, are loaded only for a workbook that has such a package: every other
 * write — an XLSX one above all — used to carry both in its bundle without ever calling them.
 */
async function unchangedSourceBytes(
  workbook: WorkbookData,
  model: ReturnType<typeof getWorkbookModel>,
  options: XlsbWriteInput
): Promise<Uint8Array | undefined> {
  const source = (workbook as unknown as { _xlsbSource?: { bytes: Uint8Array; hash: Uint8Array } })
    ._xlsbSource;
  if (source === undefined || options.zip !== undefined) {
    return undefined;
  }
  const { modelHash, sameHash } = await import("@excel/xlsb/model-hash");
  return sameHash(source.hash, modelHash(model)) ? source.bytes : undefined;
}

/**
 * A finished package — the original one of an unchanged XLSB, or an encrypted one — handed to whatever stream shape
 * the caller supplied.
 *
 * `writeStream` accepts a Node writable, a web `WritableStream` and this library's own sink, so the passthrough has to
 * reach all three — which is why this is a small adapter rather than a `write` call.
 */
export async function writeBytesToStream(stream: unknown, bytes: Uint8Array): Promise<void> {
  const candidate = stream as {
    write?: (chunk: Uint8Array) => unknown;
    end?: (callback?: () => void) => unknown;
    getWriter?: () => {
      write: (chunk: Uint8Array) => Promise<void>;
      close: () => Promise<void>;
    };
  };
  if (typeof candidate.getWriter === "function") {
    const writer = candidate.getWriter();
    await writer.write(bytes);
    await writer.close();
    return;
  }
  if (typeof candidate.write !== "function") {
    throw new TypeError("writeStream needs a writable stream");
  }
  // Loaded before anything is written: once `end()` is called a sink may report `finish` within a few microtasks — the
  // Web-stream adapter does — and `settled` must be listening by then. Importing it after `end()` let that event go by
  // and the write wait forever. Imported here rather than at the top, because every other reach into this module in
  // this file is dynamic: the XLSB path is loaded on demand so an XLSX-only consumer does not pay for it.
  const { settled } = await import("@excel/core/xlsb-stream");
  // **`write` is called with one argument, and completion is settled separately.**
  //
  // This used to pass a second, callback argument and resolve only when it was invoked — but `XlsxWritable.write` is
  // declared as `(data) => boolean | void | Promise<boolean>` and carries no callback at all. So a destination that
  // conforms to the published type and simply returns `true` was never going to call it, and `writeStream` hung
  // forever. Measured: a `{ write(d) { …; return true; }, end() {} }` sink received the bytes and the promise never
  // settled.
  //
  // The returned value is awaited when it is a promise, which is the other shape the type allows, and completion goes
  // through the same `settled` the part-by-part path uses rather than a protocol private to this branch. That helper
  // already knows the three ways a destination can say it is done, including the one where it cannot.
  const result = candidate.write(bytes);
  if (result !== null && typeof result === "object" && "then" in result) {
    await (result as PromiseLike<unknown>);
  }
  if (typeof candidate.end === "function" && candidate.end.length === 0) {
    candidate.end();
  }
  await settled(candidate);
}
