/**
 * The XLSX reader: ZIP entries in, a populated workbook out.
 *
 * Reached only through `await import()` from `core/xlsx-io`, the same boundary `core/workbook-format.ts`
 * draws for XLSB, so a consumer that only writes never downloads it. Nothing in `write/` may import from
 * here — `scripts/treeshake-verify.ts` asserts that a write-only bundle holds no reader module.
 */
import { ZipParser } from "@archive/unzip/zip-parser";
import type { ChartExEntry } from "@excel/chart/model/chart-ex-types";
import { parseChartEx } from "@excel/chart/serialize/chart-ex-parser";
import { loadWorkbookModel } from "@excel/core/model-load";
import { isArrayBufferLike } from "@excel/core/workbook-format";
import type { Workbook } from "@excel/core/workbook.browser";
import { ExcelFileError, ExcelPackageError, XlsxParseError } from "@excel/errors";
import { containerReadError, containerReadLimits } from "@excel/utils/container-errors";
import {
  contentTypeLookup,
  conventionalNames,
  workbookPartOf
} from "@excel/utils/conventional-part-names";
import { xlsxPartError } from "@excel/utils/file-content-errors";
import {
  chartsheetPath,
  getChartsheetNoFromPath,
  getChartsheetNoFromRelsPath,
  drawingPath,
  isCommentsPath,
  getChartExNumberFromPath,
  getChartExNumberFromRelsPath,
  getChartNumberFromPath,
  getChartNumberFromRelsPath,
  getChartStyleNumberFromPath,
  getChartColorsNumberFromPath,
  getChartExStyleNumberFromPath,
  getChartExColorsNumberFromPath,
  getDrawingNameFromPath,
  getChartUserShapesNameFromPath,
  getDrawingNameFromRelsPath,
  getExternalLinkIndexFromPath,
  getExternalLinkIndexFromRelsPath,
  getMediaFilenameFromPath,
  getPivotCacheDefinitionNameFromPath,
  getPivotCacheDefinitionNameFromRelsPath,
  getPivotCacheRecordsNameFromPath,
  getPivotTableNameFromPath,
  getPivotTableNameFromRelsPath,
  getTableNameFromPath,
  getThemeNameFromPath,
  getVmlDrawingNameFromPath,
  getVmlDrawingHFNameFromPath,
  getVmlDrawingNameFromRelsPath,
  getWorksheetNoFromWorksheetPath,
  getWorksheetNoFromWorksheetRelsPath,
  isBinaryEntryPath,
  OOXML_PATHS,
  worksheetPath
} from "@excel/utils/ooxml-paths";
import { packagePartNames } from "@excel/utils/package-part-names";
import type { PackagePartNames } from "@excel/utils/package-part-names";
import { partText } from "@excel/utils/part-decoder";
import { snapshotChartModel } from "@excel/xlsx/chart-snapshot";
import type { OpaqueDrop, OpaquePart, OpaqueRelationship } from "@excel/xlsx/opaque-parts";
import {
  isRelationshipsPart,
  ownerOfRelationshipsPart,
  relationshipsPathFor
} from "@excel/xlsx/opaque-parts";
import type { ExternalLinkRelsEntry } from "@excel/xlsx/read/reconcile";
import { reconcile } from "@excel/xlsx/read/reconcile";
import type { XlsxOptions, XlsxReadOptions, ZipEntryLike } from "@excel/xlsx/types";
import type { ParsedExternalLink } from "@excel/xlsx/xform/book/external-link-xform";
import { ExternalLinkXform } from "@excel/xlsx/xform/book/external-link-xform";
import { WorkbookXform } from "@excel/xlsx/xform/book/workbook-xform";
import { ChartSpaceXform } from "@excel/xlsx/xform/chart/chart-space-xform";
import {
  parsePersonList,
  parseThreadedComments
} from "@excel/xlsx/xform/comment/threaded-comments-parse";
import { AppXform } from "@excel/xlsx/xform/core/app-xform";
import { ContentTypesXform } from "@excel/xlsx/xform/core/content-types-xform";
import { CoreXform } from "@excel/xlsx/xform/core/core-xform";
import { MetadataXform } from "@excel/xlsx/xform/core/metadata-xform";
import type { RelationshipModel } from "@excel/xlsx/xform/core/relationship-xform";
import { RelationshipsXform } from "@excel/xlsx/xform/core/relationships-xform";
import { canonicalizeXml } from "@excel/xlsx/xform/namespace-prefixes";
import { parseXformStream } from "@excel/xlsx/xform/parse-xform";
import { WorkSheetXform } from "@excel/xlsx/xform/sheet/worksheet-xform";
import { SharedStringsXform } from "@excel/xlsx/xform/strings/shared-strings-xform";
import { StylesXform } from "@excel/xlsx/xform/style/styles-xform";
import { concatUint8Arrays, textDecoder } from "@utils/binary";
import { base64ToUint8Array } from "@utils/utils";

/**
 * One package entry as every handler below consumes it.
 *
 * `stream` is what an xform parses; `bytes()` is the entry's exact content, for the parts that are kept
 * verbatim — media, chart and chartEx XML, preserved parts. A handler uses one or the other: on the
 * streaming path the two share one ZIP entry stream, which can be read once.
 *
 * Both readers build these and hand them to the same {@link processEntry}; they differ only in where the
 * bytes come from. The buffered reader used to wrap bytes it already held in a `PassThrough` and read them
 * back through stream events, and thread the original bytes alongside as a `rawData` argument because the
 * round trip could not be trusted to reproduce them.
 */
interface XlsxPart {
  readonly stream: AsyncIterable<string | Uint8Array> | Iterable<string | Uint8Array>;
  bytes(): Promise<Uint8Array>;
}

/**
 * A part over bytes already in memory. XML is decoded once with the lenient decoder this reader has
 * always used on this path, so an invalid sequence is replaced rather than rejected; media and themes are
 * passed through as bytes.
 */
function bufferedPart(entryName: string, data: Uint8Array): XlsxPart {
  const chunk = isBinaryEntryPath(entryName) ? data : partText(data);
  return { stream: [chunk], bytes: () => Promise.resolve(data) };
}

/** A part over a ZIP entry stream being read as it arrives. `bytes()` drains it once and keeps the result. */
function streamedPart(stream: AsyncIterable<string | Uint8Array>): XlsxPart {
  let collected: Promise<Uint8Array> | undefined;
  return {
    stream,
    bytes() {
      collected ??= collectBytes(stream);
      return collected;
    }
  };
}

async function collectBytes(stream: AsyncIterable<string | Uint8Array>): Promise<Uint8Array> {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  for await (const chunk of stream) {
    chunks.push(typeof chunk === "string" ? encoder.encode(chunk) : chunk);
  }
  return concatUint8Arrays(chunks);
}

/**
 * Load a workbook from binary data.
 *
 * Accepted inputs:
 *  - `Uint8Array` (and `Buffer`, which is a Uint8Array at runtime)
 *  - `ArrayBuffer` / `SharedArrayBuffer`
 *  - Any `ArrayBufferView` (DataView, Int8Array, Float32Array, …) — the
 *    underlying bytes are reinterpreted as a zip archive
 *  - `string` — treated as base64-encoded data when `options.base64 === true`;
 *    raw binary cannot be round-tripped through a JS string and is rejected
 *    to prevent silent corruption.
 */
export async function readXlsxInto(
  workbook: Workbook,
  data: Uint8Array | ArrayBuffer | ArrayBufferView | string,
  options?: XlsxReadOptions
): Promise<Workbook> {
  if (data === null || data === undefined) {
    throw new ExcelFileError(
      "<input>",
      "read",
      "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?"
    );
  }

  let buffer: Uint8Array;

  if (typeof data === "string") {
    // Strings must be base64-encoded — binary zip bytes cannot be round-tripped
    // through a JS string without corruption. Require the explicit opt-in.
    if (!options?.base64) {
      throw new ExcelFileError(
        "<input>",
        "read",
        "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ? " +
          "String input requires options.base64 === true (base64-encoded zip archive)."
      );
    }
    buffer = base64ToUint8Array(data);
  } else if (data instanceof Uint8Array) {
    // Covers Buffer (Node) and any typed-array view whose element size is 1.
    buffer = data;
  } else if (isArrayBufferLike(data)) {
    buffer = new Uint8Array(data);
  } else if (ArrayBuffer.isView(data)) {
    // DataView, Int8Array, Float32Array, … — view onto an underlying buffer.
    buffer = new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  } else {
    throw new ExcelFileError(
      "<input>",
      "read",
      "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?"
    );
  }

  return readXlsxBytesInto(workbook, buffer, options);
}

/**
 * Internal: Load from Uint8Array buffer
 */
export async function readXlsxBytesInto(
  workbook: Workbook,
  buffer: Uint8Array,
  options?: XlsxReadOptions
): Promise<Workbook> {
  let parser: ZipParser;
  let filesMap: Awaited<ReturnType<ZipParser["extractAll"]>>;
  try {
    parser = new ZipParser(buffer, containerReadLimits(options?.zip));
    filesMap = await parser.extractAll();
  } catch (error) {
    // Bytes that are not a ZIP package, or a part the package says is damaged, are not a readable workbook: reported
    // as the Excel error a caller tests for with `isExcelError`, with the archive's diagnosis as the cause.
    throw containerReadError(error, undefined, undefined, buffer);
  }
  // A folder entry is not a part (OPC §9.1.1.1), whether its name ends in "/" or
  // only its attributes say so. Listed from the archive's entries rather than from the extracted map, which keeps one
  // of two entries of the same name and would hide that the package holds both.
  const entries = parser
    .getEntries()
    .filter(e => e.type !== "directory")
    .map(e => ({ name: e.path, data: filesMap.get(e.path)! }));

  return readXlsxFilesInto(workbook, entries, options);
}

/**
 * Create an empty model for parsing XLSX files.
 * Shared by readXlsxEntriesInto and readXlsxFilesInto.
 */
function createEmptyModel(): any {
  return {
    worksheets: [],
    worksheetHash: {},
    worksheetRels: [],
    themes: {},
    media: [],
    mediaIndex: {},
    drawings: {},
    drawingRels: {},
    comments: {},
    tables: {},
    vmlDrawings: {},
    ctrlProps: {},
    vmlDrawingHF: {},
    vmlDrawingRels: {},
    pivotTables: {},
    pivotTableRels: {},
    pivotCacheDefinitions: {},
    pivotCacheRecords: {},
    // Parsed chart entries keyed by chart number
    chartEntries: {} as Record<number, any>,
    // Parsed chart rels keyed by chart number
    chartRels: {} as Record<number, any>,
    // Raw chart style bytes keyed by style number
    chartStyles: {} as Record<number, Uint8Array>,
    // Raw chart colors bytes keyed by colors number
    chartColors: {} as Record<number, Uint8Array>,
    chartExStyles: {} as Record<number, Uint8Array>,
    chartExColors: {} as Record<number, Uint8Array>,
    // Raw chartEx entries (Office 2016+ extended charts) keyed by chartEx number
    chartExEntries: {} as Record<number, Uint8Array>,
    // Parsed chartEx rels keyed by chartEx number
    chartExRels: {} as Record<number, any[]>,
    // Structured chartEx entries (built via addChartEx) keyed by chartEx number
    chartExStructuredEntries: {} as Record<number, ChartExEntry>,
    // External workbook links — parsed from xl/externalLinks/externalLinkN.xml
    // during processDefaultEntry, then reconciled into a dense
    // ExternalLinkModel[] by reconcile() using workbookRels + <externalReferences>.
    externalLinksByIndex: {} as Record<number, ParsedExternalLink>,
    // Raw rels from each externalLinkN.rels file, keyed by index.
    // Contains the actual Target path (e.g. "测试.xlsx", "file:///...")
    // and TargetMode ("External" / "Internal").
    externalLinkRelsByIndex: {} as Record<number, ExternalLinkRelsEntry[]>,
    // The package's part names, and every `.rels` part parsed with the part that declares it: a target is respelt as
    // the part it names once every entry has been met — see `settlePartReferences`.
    partNames: packagePartNames(),
    relationshipParts: [] as { source: string; relationships: RelationshipModel[] | undefined }[],
    // The bytes of every `.rels` part whose owner the walk did not recognize, by owner: read again under the owner's
    // conventional name when a relationship says what it is — see `readUnrecognizedParts`.
    unrecognizedRelationships: new Map<string, Uint8Array>(),
    pivotCacheDefinitionRels: {} as Record<string, RelationshipModel[] | undefined>,
    // Chartsheets keyed by sheet number
    chartsheets: {} as Record<number, any>,
    chartsheetRels: {} as Record<number, any[]>,
    // Staging for opaque (unmodelled) parts. A ZIP imposes no entry order, so
    // bytes, content types and relationships are gathered independently while
    // walking the package and joined in reconcile() once all three are known.
    opaqueUnknownEntries: new Map<string, Uint8Array>(),
    opaqueContentTypeOverrides: new Map<string, string>(),
    opaqueContentTypeDefaults: {} as Record<string, string>,
    opaqueRelationshipsBySource: new Map<string, OpaqueRelationship[]>(),
    opaqueParts: [] as OpaquePart[],
    opaqueDrops: [] as OpaqueDrop[]
  };
}

/**
 * Process a known OOXML entry (workbook, styles, shared strings, etc.)
 * Returns true if handled, false if should be passed to processDefaultEntry
 */
async function processKnownEntry(
  part: XlsxPart,
  model: any,
  entryName: string,
  options?: XlsxOptions
): Promise<boolean> {
  const sheetNo = getWorksheetNoFromWorksheetPath(entryName);
  if (sheetNo !== undefined) {
    await processWorksheetEntry(part, model, sheetNo, options, entryName);
    return true;
  }

  const chartsheetNo = getChartsheetNoFromPath(entryName);
  if (chartsheetNo !== undefined) {
    await processChartsheetEntry(part, model, chartsheetNo);
    return true;
  }

  switch (entryName) {
    case OOXML_PATHS.rootRels:
      model.globalRels = await parseRelsPart(part, model, "");
      return true;
    case OOXML_PATHS.xlWorkbook: {
      const workbook = await parseWorkbookPart(part);
      model.sheets = workbook.sheets;
      model.definedNames = workbook.definedNames;
      model.views = workbook.views;
      model.properties = workbook.properties;
      model.protection = workbook.protection;
      model.calcProperties = workbook.calcProperties;
      model.pivotCaches = workbook.pivotCaches;
      // Pass-through the ordered list of <externalReference> rIds. These
      // get resolved into a dense externalLinks[] during reconcile().
      model.externalReferences = workbook.externalReferences;
      return true;
    }
    case OOXML_PATHS.xlSharedStrings:
      model.sharedStrings = new SharedStringsXform();
      await parseXformStream(model.sharedStrings, part.stream);
      return true;
    case OOXML_PATHS.xlWorkbookRels:
      model.workbookRels = await parseRelsPart(part, model, OOXML_PATHS.xlWorkbook);
      return true;
    case OOXML_PATHS.contentTypes: {
      // Capture the Override ContentType for /xl/workbook.xml. Templates
      // (.xltx/.xltm) and macro-enabled workbooks (.xlsm) declare a
      // different value than a plain .xlsx; losing it makes Excel refuse
      // the file because the declared content-type no longer matches the
      // (preserved) extension. Parsed structurally via ContentTypesXform
      // rather than by hand so attribute order/quoting variance is a
      // non-issue.
      const parsed = await parseXformStream(new ContentTypesXform(), part.stream);
      if (parsed?.workbookContentType) {
        model.workbookContentType = parsed.workbookContentType;
      }
      for (const [partPath, contentType] of Object.entries(parsed?.overrides ?? {})) {
        model.opaqueContentTypeOverrides.set(partPath, contentType);
      }
      for (const [extension, contentType] of Object.entries(parsed?.defaults ?? {})) {
        model.opaqueContentTypeDefaults[extension] = contentType;
      }
      return true;
    }
    case OOXML_PATHS.docPropsApp: {
      const appXform = new AppXform();
      const appProperties = await parseXformStream(appXform, part.stream);
      if (appProperties) {
        model.company = appProperties.company;
        model.manager = appProperties.manager;
      }
      return true;
    }
    case OOXML_PATHS.docPropsCore: {
      const coreXform = new CoreXform();
      const coreProperties = await parseXformStream(coreXform, part.stream);
      Object.assign(model, coreProperties);
      return true;
    }
    case OOXML_PATHS.xlStyles:
      model.styles = new StylesXform();
      await parseXformStream(model.styles, part.stream);
      return true;
    case OOXML_PATHS.xlMetadata: {
      const metadataXform = new MetadataXform();
      const metadataResult = await parseXformStream(metadataXform, part.stream);
      if (metadataResult) {
        model.metadata = metadataResult;
      }
      return true;
    }
    case "xl/persons/person.xml": {
      // Office 365 threaded-comment person directory. Parsed here so
      // reconcile can attach the list to the workbook. Silently
      // ignored when malformed — threaded comments degrade to
      // "unknown author" rather than breaking the whole load.
      // Read as every part is, from its first `<` (see `partText`).
      model.persons = parsePersonList(partText(await part.bytes()));
      return true;
    }
    default: {
      // Catch threaded-comment per-sheet parts (the path contains a
      // variable sheet index so they can't be matched in the switch).
      const threadedMatch = /^xl\/threadedComments\/threadedComment(\d+)\.xml$/.exec(entryName);
      if (threadedMatch) {
        const sheetIndex = parseInt(threadedMatch[1], 10);
        const raw = partText(await part.bytes());
        model.threadedCommentsByIndex ??= {} as Record<
          number,
          Array<{ ref: string; comment: unknown }>
        >;
        model.threadedCommentsByIndex[sheetIndex] = parseThreadedComments(raw);
        return true;
      }
      // Raw-passthrough capture for slicers and timelines — two
      // coordinated Office dashboard features documonster does not
      // structurally model but must not destroy on round-trip.
      // Each family has two part types (the control itself + its
      // cache); both are captured into maps on the workbook model
      // so the writer can emit them verbatim later.
      if (/^xl\/slicers\/slicer\d+\.xml$/.test(entryName)) {
        model.slicerParts ??= {} as Record<string, Uint8Array>;
        model.slicerParts[entryName] = await part.bytes();
        return true;
      }
      if (/^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(entryName)) {
        model.slicerCacheParts ??= {} as Record<string, Uint8Array>;
        model.slicerCacheParts[entryName] = await part.bytes();
        return true;
      }
      if (/^xl\/timelines\/timeline\d+\.xml$/.test(entryName)) {
        model.timelineParts ??= {} as Record<string, Uint8Array>;
        model.timelineParts[entryName] = await part.bytes();
        return true;
      }
      if (/^xl\/timelineCaches\/timelineCache\d+\.xml$/.test(entryName)) {
        model.timelineCacheParts ??= {} as Record<string, Uint8Array>;
        model.timelineCacheParts[entryName] = await part.bytes();
        return true;
      }
      return false;
    }
  }
}

/**
 * Refuse a package without the workbook part this reader reads.
 *
 * Without `xl/workbook.xml` nothing names the sheets, so none is loaded: the read used to return an
 * *empty* workbook and no error — for a `.xlsb` read as XLSX, for a `.docx` or `.pptx` renamed, and for
 * a package that holds sheets but lost its workbook part, whose sheets were dropped in silence. Excel
 * does not open such a package either. A `.xlsb` is told apart, because what to do about it differs:
 * `read()` sniffs the bytes before choosing a loader, but `readFile` on a misnamed `.xlsx`, `readStream`
 * and an explicit `format: "xlsx"` bypass that. Both loaders below ask this, because they are the two
 * places that have seen the part names.
 */
function assertWorkbookPart(sawBinaryWorkbook: boolean, sawXmlWorkbook: boolean): void {
  if (sawXmlWorkbook) {
    return;
  }
  if (!sawBinaryWorkbook) {
    throw new ExcelPackageError(
      "<input>",
      "not-a-workbook",
      `the package has no ${OOXML_PATHS.xlWorkbook}, so it is not an XLSX workbook — it may be another ` +
        `kind of Office document (a .docx or .pptx), or a workbook that lost its workbook part`
    );
  }
  throw new ExcelPackageError(
    "<input>",
    "format-mismatch",
    `the package contains xl/workbook.bin and no ${OOXML_PATHS.xlWorkbook}, so it is XLSB and not ` +
      `XLSX. Pass format: "xlsb" — ` +
      `Workbook.read and Workbook.readFile also detect it when no format is given; Workbook.readStream ` +
      `cannot, since it reads the package as it arrives.`
  );
}

/**
 * Load a workbook from an async stream of ZIP entries.
 *
 * This is the foundation for TRUE streaming reads on platforms that have a
 * streaming ZIP parser (e.g. Node.js `modules/archive` Parse).
 */
export async function readXlsxEntriesInto(
  workbook: Workbook,
  entries: AsyncIterable<ZipEntryLike>,
  options?: XlsxOptions
): Promise<Workbook> {
  const model: any = createEmptyModel();

  for await (const entry of entries) {
    let drained = false;
    const drainEntry = async () => {
      if (drained) {
        return;
      }
      drained = true;
      await entry.drain();
    };

    if (entry.type === "Directory") {
      await drainEntry();
      continue;
    }

    const entryName = model.partNames.add(entry.name);
    let failure: { error: unknown } | undefined;
    try {
      if (
        !(await processEntry(
          streamedPart(entry.stream),
          model,
          entryName,
          options,
          model.partNames.declaredName(entryName)
        ))
      ) {
        // Important for true streaming parsers: always consume unknown entries
        await drainEntry();
      }
    } catch (error) {
      failure = { error };
    }
    // Make sure we don't leave the entry stream partially consumed.
    // This is critical for true streaming parsers which may otherwise abort
    // the underlying entry stream (showing up as AbortError/ABORT_ERR).
    try {
      await drainEntry();
    } catch (error) {
      // After a parse error that error is the one to report; otherwise a drain that fails — a container limit the
      // drained bytes cross, a damaged entry — is the read's failure, not something to pass over.
      failure ??= { error };
    }
    if (failure) {
      throw failure.error;
    }
  }

  assertXlsxWorkbook(model);
  await assembleWorkbook(workbook, model, options);
  return workbook;
}

/**
 * Reconcile the parts read into `model` and load it into `workbook` — the last step both readers share. A position in
 * a sheet that the model cannot hold is that sheet's part's `XlsxParseError` (see `utils/file-content-errors`).
 */
async function assembleWorkbook(
  workbook: Workbook,
  model: any,
  options?: XlsxOptions
): Promise<void> {
  const partNames = model.partNames as PackagePartNames;
  await readUnrecognizedParts(model, options);
  settlePartReferences(model);
  try {
    await reconcile(model, options);
  } catch (error) {
    throw xlsxPartError(
      underDeclaredName(error, partNames),
      partNames.declaredName(OOXML_PATHS.xlWorkbook)
    );
  }
  loadWorkbookModel(workbook, model, {
    sheetError: (error, sheet) =>
      xlsxPartError(
        error,
        typeof (sheet as unknown as { sheetNo?: unknown }).sheetNo === "number"
          ? partNames.declaredName(worksheetPath((sheet as unknown as { sheetNo: number }).sheetNo))
          : `worksheet "${sheet.name}"`
      )
  });
}

/**
 * `error`, naming a part read under a name of Excel's (`readUnrecognizedParts`) or spelt as the package does not spell
 * it by the name the package gave it: an error naming a name the reader chose would send the caller looking for a part
 * the file does not have.
 */
function underDeclaredName(error: unknown, partNames: PackagePartNames): unknown {
  return error instanceof XlsxParseError
    ? renamedPartError(error, error.context, partNames.declaredName(error.context))
    : error;
}

/** `error`, when it is the part `read`'s parse error, as the part `declared`'s — the name the package gave it. */
function renamedPartError(error: unknown, read: string, declared: string): unknown {
  if (!(error instanceof XlsxParseError) || error.context !== read || declared === read) {
    return error;
  }
  const detail = error.message.startsWith(`${read}: `)
    ? error.message.slice(read.length + 2)
    : error.message;
  return new XlsxParseError(declared, `${declared}: ${detail}`, { cause: error });
}

/** A part's declared content type, by its part name: its `Override`, else the `Default` for its extension. */
function contentTypesOf(model: any): (part: string) => string | undefined {
  const partNames = model.partNames as PackagePartNames;
  const defaults = model.opaqueContentTypeDefaults as Record<string, string>;
  const declared = new Map(
    [...(model.opaqueContentTypeOverrides as Map<string, string>)].map(([name, contentType]) => [
      partNames.resolve(name),
      contentType
    ])
  );
  return contentTypeLookup(declared, defaults);
}

/**
 * Refuse a package that is no XLSX workbook — see {@link assertWorkbookPart} — by the part its `officeDocument`
 * relationship names and the content type it declares, else by the names the containers give their workbook part.
 */
function assertXlsxWorkbook(model: any): void {
  const partNames = model.partNames as PackagePartNames;
  const main = workbookPartOf(model.relationshipParts, partNames, contentTypesOf(model));
  assertWorkbookPart(
    main?.container === "xlsb" || (main === undefined && partNames.has("xl/workbook.bin")),
    main?.container === "xlsx" || (main === undefined && partNames.has(OOXML_PATHS.xlWorkbook))
  );
}

/**
 * Read every part the walk kept as opaque bytes but a relationship identifies as one this reader models, under the
 * name Excel would have given it — see `utils/conventional-part-names.ts` — with its own relationships.
 *
 * After the walk, because a ZIP imposes no order: the relationship that says what a part is may come after the part.
 * Both readers keep an unrecognized part's bytes for preservation anyway, so reading it here costs nothing extra.
 */
async function readUnrecognizedParts(model: any, options?: XlsxOptions): Promise<void> {
  const partNames = model.partNames as PackagePartNames;
  const unknown = model.opaqueUnknownEntries as Map<string, Uint8Array>;
  if (unknown.size === 0) {
    // Every part was recognised by its name: nothing to tell by its relationships.
    return;
  }
  const renames = conventionalNames(model.relationshipParts, partNames, "xlsx", {
    contentTypeOf: contentTypesOf(model),
    isCandidate: part => unknown.has(part)
  });
  if (renames.length === 0) {
    return;
  }
  // Each renamed part's relationships were read as an opaque part's; they are read again as its own, by its new name.
  // Found by owner once, and the opaque reading of them dropped in one pass, rather than per part.
  const relationshipsOf = new Map(
    [...(model.unrecognizedRelationships as Map<string, Uint8Array>)].map(([owner, bytes]) => [
      partNames.resolve(owner),
      bytes
    ])
  );
  const moving = new Set(
    renames.filter(([part]) => relationshipsOf.has(part)).map(([part]) => part)
  );
  model.relationshipParts = (model.relationshipParts as { source: string }[]).filter(
    declared => !moving.has(partNames.resolve(declared.source))
  );
  for (const [part, name] of renames) {
    const bytes = unknown.get(part)!;
    unknown.delete(part);
    partNames.rename(part, name);
    await processEntry(
      bufferedPart(name, bytes),
      model,
      name,
      options,
      partNames.declaredName(name)
    );
    const relationships = relationshipsOf.get(part);
    if (relationships !== undefined) {
      const relsName = relationshipsPathFor(name);
      await processEntry(
        bufferedPart(relsName, relationships),
        model,
        relsName,
        options,
        relationshipsPathFor(partNames.declaredName(name))
      );
    }
  }
}

/**
 * Parse a `.rels` part and register its edges for opaque reachability.
 *
 * `source` is required rather than optional on purpose. Whether a preserved
 * part is still reachable depends on every relationship in the package, not
 * just the ones this writer regenerates, so a `.rels` file parsed without being
 * registered here silently makes an unreachable part look like a part that
 * never had an inbound edge — which is the one case that must be emitted. Making
 * the parameter mandatory means a new `.rels` handler cannot omit it.
 *
 * @param source Part whose relationships these are; `""` for the package root.
 */
async function parseRelsPart(part: XlsxPart, model: any, source: string): Promise<any> {
  const xform = new RelationshipsXform();
  const relationships = await parseXformStream(xform, part.stream);
  model.relationshipParts.push({ source, relationships });
  return relationships;
}

/**
 * Respell every reference to a part as the name of the entry it names, once the whole package has been met.
 *
 * Part names compare case-insensitively, so `Target="Worksheets/Sheet1.xml"` names the entry `xl/worksheets/sheet1.xml`
 * and a content-type override for `/XL/VBAPROJECT.BIN` declares `xl/vbaProject.bin`. Everything after the read —
 * `reconcile`, the xforms, the opaque-part policy — compares names exactly, so they are made to agree here, in one
 * place, rather than at each of the comparisons: the workbook's binding of a `<sheet>` to its part used to miss such a
 * target and drop the whole sheet. A target is rewritten only when its spelling differs, and keeps its form (relative
 * or absolute).
 *
 * Run after the walk because a ZIP imposes no order: a `.rels` part may precede the parts it names. The relationships
 * are registered for the opaque-part policy here too, for the same reason — by the declaring part's own name.
 */
function settlePartReferences(model: any): void {
  const partNames = model.partNames as PackagePartNames;
  for (const { source, relationships } of model.relationshipParts as {
    source: string;
    relationships: RelationshipModel[] | undefined;
  }[]) {
    for (const relationship of relationships ?? []) {
      if (relationship.Target !== undefined) {
        relationship.Target = partNames.respellTarget(
          source,
          relationship.Target,
          relationship.TargetMode
        );
      }
    }
    recordOpaqueRelationships(model, partNames.resolve(source), relationships);
  }
  delete model.relationshipParts;
  delete model.unrecognizedRelationships;
  model.opaqueContentTypeOverrides = new Map(
    [...(model.opaqueContentTypeOverrides as Map<string, string>)].map(([path, contentType]) => [
      partNames.resolve(path),
      contentType
    ])
  );
  // The workbook part's declared type is what tells a template or a macro-enabled workbook from a plain one; when the
  // part was read under its conventional name, its declaration is under the name the package gave it.
  model.workbookContentType ??= model.opaqueContentTypeOverrides.get(OOXML_PATHS.xlWorkbook);
  delete model.partNames;
}

function parseWorkbookPart(part: XlsxPart): Promise<any> {
  const xform = new WorkbookXform();
  return parseXformStream(xform, part.stream);
}

async function processWorksheetEntry(
  part: XlsxPart,
  model: any,
  sheetNo: number,
  options: XlsxOptions | undefined,
  path: string
): Promise<void> {
  const xform = new WorkSheetXform(options);
  const worksheet = await parseXformStream(xform, part.stream);
  if (!worksheet) {
    throw new XlsxParseError(path, "Failed to parse worksheet");
  }
  worksheet.sheetNo = sheetNo;
  model.worksheetHash[path] = worksheet;
  model.worksheets.push(worksheet);
}

async function processChartsheetEntry(part: XlsxPart, model: any, sheetNo: number): Promise<void> {
  const { ChartsheetXform } = await import("@excel/xlsx/xform/sheet/chartsheet-xform");
  const xform = new ChartsheetXform();
  const chartsheet = await parseXformStream(xform, part.stream);
  if (chartsheet) {
    chartsheet.sheetNo = sheetNo;
    model.chartsheets[sheetNo] = chartsheet;
  }
}

async function processCommentEntry(part: XlsxPart, model: any, zipPath: string): Promise<void> {
  const { CommentsXform } = await import("@excel/xlsx/xform/comment/comments-xform");
  const xform = new CommentsXform();
  const comments = await parseXformStream(xform, part.stream);
  // Key by absolute zip path so reconcile can match any rel target layout.
  model.comments[zipPath] = comments;
}

async function processTableEntry(part: XlsxPart, model: any, zipPath: string): Promise<void> {
  const { TableXform } = await import("@excel/xlsx/xform/table/table-xform");
  const xform = new TableXform();
  const table = await parseXformStream(xform, part.stream);
  // Key by absolute zip path so reconcile can match any rel target layout.
  model.tables[zipPath] = table;
}

async function processWorksheetRelsEntry(
  part: XlsxPart,
  model: any,
  sheetNo: number
): Promise<void> {
  // A sheet is where Excel looks for printer settings, so a relationship from
  // here may be the only thing that reaches a preserved part.
  model.worksheetRels[sheetNo] = await parseRelsPart(part, model, worksheetPath(sheetNo));
}

async function processMediaEntry(part: XlsxPart, model: any, filename: string): Promise<void> {
  const lastDot = filename.lastIndexOf(".");
  if (lastDot >= 1) {
    const extension = filename.slice(lastDot + 1);
    const name = filename.slice(0, lastDot);
    const buffer = await part.bytes();
    model.mediaIndex[filename] = model.media.length;
    model.mediaIndex[name] = model.media.length;
    model.media.push({ type: "image", name, extension, buffer });
  }
}

/**
 * Process a drawing XML entry: parse it, and keep its exact bytes for chart user-shape drawings.
 */
async function processDrawingEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  const data = await part.bytes();

  // Parse the drawing for normal processing (images, etc.)
  const { DrawingXform } = await import("@excel/xlsx/xform/drawing/drawing-xform");
  const xform = new DrawingXform();
  const xmlString = partText(data);
  const drawing = await parseXformStream(xform, [xmlString]);
  model.drawings[name] = drawing;
  // Also stash the original bytes — chart user-shape drawings use a
  // distinct schema (`c:relSizeAnchor` / `c:userShapes` instead of
  // `xdr:twoCellAnchor`) and are post-reconciled onto their owning
  // ChartEntry so the bytes can be written back verbatim. Regular
  // worksheet drawings don't read this map.
  if (!model.drawingRaw) {
    model.drawingRaw = {} as Record<string, Uint8Array>;
  }
  (model.drawingRaw as Record<string, Uint8Array>)[name] = data;
}

/**
 * Stash raw bytes of a chart-overlay drawing part. `c:userShapes`
 * parts live under `xl/drawings/chartUserShape{N}.xml` in files we
 * write ourselves and can use arbitrary names in foreign files (the
 * rel target is the only authoritative reference). The bytes are
 * keyed by the stem so `reconcileChartUserShapes` can match them
 * against each chart's `ChartUserShapes` rel Target.
 */
async function processChartUserShapesEntry(
  part: XlsxPart,
  model: any,
  name: string
): Promise<void> {
  const data = await part.bytes();
  if (!model.drawingRaw) {
    model.drawingRaw = {} as Record<string, Uint8Array>;
  }
  (model.drawingRaw as Record<string, Uint8Array>)[name] = data;
}

async function processDrawingRelsEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  model.drawingRels[name] = await parseRelsPart(part, model, drawingPath(name));
}

async function processVmlDrawingEntry(part: XlsxPart, model: any, zipPath: string): Promise<void> {
  const { VmlDrawingXform } = await import("@excel/xlsx/xform/drawing/vml-drawing-xform");
  const xform = new VmlDrawingXform();
  const vmlDrawing = await parseXformStream(xform, part.stream);
  // Key by absolute zip path so reconcile can match any rel target layout.
  model.vmlDrawings[zipPath] = vmlDrawing;
  // Excel names a header/footer VML `vmlDrawingN.vml` too, so its pictures are recorded here as
  // well; the sheet's `legacyDrawingHF` decides whether they are used.
  recordHeaderImages(model, getVmlDrawingNameFromPath(zipPath)!, vmlDrawing);
}

function recordHeaderImages(model: any, name: string, vmlDrawing: any): void {
  const headerImages =
    vmlDrawing?.headerImages ?? (vmlDrawing?.headerImage ? [vmlDrawing.headerImage] : undefined);
  if (headerImages?.length) {
    model.vmlDrawingHF ??= {};
    model.vmlDrawingHF[name] = headerImages;
  }
}

async function processVmlDrawingHFEntry(part: XlsxPart, model: any, _name: string): Promise<void> {
  const { VmlDrawingXform } = await import("@excel/xlsx/xform/drawing/vml-drawing-xform");
  const xform = new VmlDrawingXform();
  const vmlDrawing = await parseXformStream(xform, part.stream);
  // Store every positioned header/footer image shape (LH/CH/RH/LF/CF/RF)
  // for reconciliation against the VML part's own image relationships.
  recordHeaderImages(model, _name, vmlDrawing);
}

async function processVmlDrawingRelsEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  model.vmlDrawingRels ??= {};
  model.vmlDrawingRels[name] = await parseRelsPart(part, model, `xl/drawings/${name}.vml`);
}

async function processThemeEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  // Kept as the file holds it, to be written back so: what parses it reads it from its first `<`.
  model.themes[name] = textDecoder.decode(await part.bytes());
}

async function processPivotTableEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  const { PivotTableXform } = await import("@excel/xlsx/xform/pivot-table/pivot-table-xform");
  const xform = new PivotTableXform();
  const pivotTable = await parseXformStream(xform, part.stream);
  if (pivotTable) {
    model.pivotTables[name] = pivotTable;
  }
}

async function processPivotTableRelsEntry(part: XlsxPart, model: any, name: string): Promise<void> {
  model.pivotTableRels[name] = await parseRelsPart(part, model, `xl/pivotTables/${name}.xml`);
}

async function processPivotCacheDefinitionEntry(
  part: XlsxPart,
  model: any,
  name: string
): Promise<void> {
  const { PivotCacheDefinitionXform } =
    await import("@excel/xlsx/xform/pivot-table/pivot-cache-definition-xform");
  const xform = new PivotCacheDefinitionXform();
  const cacheDefinition = await parseXformStream(xform, part.stream);
  if (cacheDefinition) {
    model.pivotCacheDefinitions[name] = cacheDefinition;
  }
}

async function processPivotCacheRecordsEntry(
  part: XlsxPart,
  model: any,
  name: string
): Promise<void> {
  const { PivotCacheRecordsXform } =
    await import("@excel/xlsx/xform/pivot-table/pivot-cache-records-xform");
  const xform = new PivotCacheRecordsXform();
  const cacheRecords = await parseXformStream(xform, part.stream);
  if (cacheRecords) {
    model.pivotCacheRecords[name] = cacheRecords;
  }
}

/**
 * Parse `xl/externalLinks/externalLink{N}.xml` into the intermediate
 * ParsedExternalLink shape. Reconciliation (joining with the rels file
 * and the workbook's `<externalReferences>` list) happens later in
 * {@link reconcile}.
 */
async function processExternalLinkEntry(part: XlsxPart, model: any, index: number): Promise<void> {
  const xform = new ExternalLinkXform();
  const parsed = await parseXformStream(xform, part.stream);
  if (parsed) {
    model.externalLinksByIndex[index] = parsed;
  }
}

/**
 * Parse `xl/externalLinks/_rels/externalLink{N}.xml.rels`. The Target /
 * TargetMode carried here is what Excel uses to locate the actual external
 * file at open time, so we must preserve it verbatim (including relative
 * paths like `"测试.xlsx"`).
 */
async function processExternalLinkRelsEntry(
  part: XlsxPart,
  model: any,
  index: number
): Promise<void> {
  const relationships = await parseRelsPart(
    part,
    model,
    `xl/externalLinks/externalLink${index}.xml`
  );
  model.externalLinkRelsByIndex[index] = relationships ?? [];
}

async function processChartEntry(part: XlsxPart, model: any, chartNumber: number): Promise<void> {
  // The bytes are kept and patched in place on write, by expressions that name Excel's prefixes — so
  // a part that binds the chart namespace to another prefix is stored in canonical form.
  const bytes = await part.bytes();
  const source = partText(bytes);
  const xmlString = canonicalizeXml(source);
  const data = xmlString === source ? bytes : new TextEncoder().encode(xmlString);

  // Parse into model for high-level API access
  const xform = new ChartSpaceXform();
  const chart = await parseXformStream(xform, [xmlString]);
  if (chart) {
    model.chartEntries[chartNumber] = {
      chartNumber,
      model: chart,
      rawData: data,
      modelSnapshot: snapshotChartModel(chart)
    };
  }
}

async function processChartRelsEntry(
  part: XlsxPart,
  model: any,
  chartNumber: number
): Promise<void> {
  model.chartRels[chartNumber] = await parseRelsPart(
    part,
    model,
    `xl/charts/chart${chartNumber}.xml`
  );
}

async function readXlsxFilesInto(
  workbook: Workbook,
  entries: readonly { readonly name: string; readonly data: Uint8Array }[],
  options?: XlsxReadOptions
): Promise<Workbook> {
  workbook.sourceFilePath = undefined;
  const model: any = createEmptyModel();

  const named = entries
    .filter(entry => !entry.name.endsWith("/"))
    .map(entry => ({ ...entry, name: model.partNames.add(entry.name) }));
  // The package's own declarations first: they say whether it is an XLSX workbook at all, which is what a caller is told
  // about a `.docx` or an XLSB — not what the first of its parts that fails to read as a workbook's said.
  const isDeclaration = (name: string): boolean =>
    name === OOXML_PATHS.contentTypes || name === OOXML_PATHS.rootRels;
  const read = (entry: { name: string; data: Uint8Array }): Promise<boolean> =>
    processEntry(
      bufferedPart(entry.name, entry.data),
      model,
      entry.name,
      options,
      model.partNames.declaredName(entry.name)
    );
  for (const entry of named.filter(entry => isDeclaration(entry.name))) {
    await read(entry);
  }
  assertXlsxWorkbook(model);
  for (const entry of named.filter(entry => !isDeclaration(entry.name))) {
    await read(entry);
  }

  await assembleWorkbook(workbook, model, options);
  return workbook;
}

/**
 * Read one entry into the model — the step both readers share. Returns whether anything consumed it, so
 * the streaming reader knows to drain the rest.
 */
async function processEntry(
  part: XlsxPart,
  model: any,
  entryName: string,
  options?: XlsxOptions,
  /** The name the package gave the part, when it is read under another — for the error that names it. */
  declaredName = entryName
): Promise<boolean> {
  // The part boundary: a position the part's content puts outside the grid is the part's `XlsxParseError`.
  try {
    return (
      (await processKnownEntry(part, model, entryName, options)) ||
      (await processDefaultEntry(part, model, entryName))
    );
  } catch (error) {
    throw xlsxPartError(renamedPartError(error, entryName, declaredName), declaredName);
  }
}

/**
 * Process default entries (drawings, comments, tables, etc.)
 */
async function processDefaultEntry(
  part: XlsxPart,
  model: any,
  entryName: string
): Promise<boolean> {
  const sheetNo = getWorksheetNoFromWorksheetRelsPath(entryName);
  if (sheetNo !== undefined) {
    await processWorksheetRelsEntry(part, model, sheetNo);
    return true;
  }

  const chartsheetRelsNo = getChartsheetNoFromRelsPath(entryName);
  if (chartsheetRelsNo !== undefined) {
    model.chartsheetRels[chartsheetRelsNo] = await parseRelsPart(
      part,
      model,
      chartsheetPath(chartsheetRelsNo)
    );
    return true;
  }

  const mediaFilename = getMediaFilenameFromPath(entryName);
  if (mediaFilename) {
    await processMediaEntry(part, model, mediaFilename);
    return true;
  }

  const drawingName = getDrawingNameFromPath(entryName);
  if (drawingName) {
    await processDrawingEntry(part, model, drawingName);
    return true;
  }

  const chartUserShapesName = getChartUserShapesNameFromPath(entryName);
  if (chartUserShapesName) {
    await processChartUserShapesEntry(part, model, chartUserShapesName);
    return true;
  }

  const drawingRelsName = getDrawingNameFromRelsPath(entryName);
  if (drawingRelsName) {
    await processDrawingRelsEntry(part, model, drawingRelsName);
    return true;
  }

  const vmlDrawingName = getVmlDrawingNameFromPath(entryName);
  if (vmlDrawingName) {
    await processVmlDrawingEntry(part, model, entryName);
    return true;
  }

  // VML header/footer drawings (watermark in header mode).
  // Parse to extract header image info for round-trip preservation.
  const vmlHFName = getVmlDrawingHFNameFromPath(entryName);
  if (vmlHFName) {
    await processVmlDrawingHFEntry(part, model, vmlHFName);
    return true;
  }

  // Every VML part's own rels, keyed by part name: they map a shape's `o:relid` to a media target.
  // Only the part a sheet's `legacyDrawingHF` names is read for header pictures (reconcile); a
  // comment / form-control VML is regenerated from the model on write, so its rels are not needed.
  const vmlRelsName = getVmlDrawingNameFromRelsPath(entryName);
  if (vmlRelsName) {
    await processVmlDrawingRelsEntry(part, model, vmlRelsName);
    return true;
  }

  // A form control's properties. A checkbox is modelled — the worksheet reconcile joins it to its VML
  // shape — and the writer authors the part again. Any other control (a button, a list box) is not
  // modelled: its part is kept verbatim on the control, and written back with it under a fresh part
  // number. Kept as an opaque part instead, it survived at its old path with the control itself dropped,
  // and could collide with the part number a checkbox is written under.
  if (/^xl\/ctrlProps\/ctrlProp\d+\.xml$/.test(entryName)) {
    const bytes = await part.bytes();
    const { CtrlPropXform } = await import("@excel/xlsx/xform/drawing/ctrl-prop-xform");
    const xform = new CtrlPropXform();
    await parseXformStream(xform, [bytes]);
    if (xform.parsed) {
      model.ctrlProps[entryName] = { ...xform.parsed, xml: new TextDecoder().decode(bytes) };
    } else {
      model.opaqueUnknownEntries.set(entryName, bytes);
    }
    return true;
  }

  if (isCommentsPath(entryName)) {
    await processCommentEntry(part, model, entryName);
    return true;
  }

  const tableName = getTableNameFromPath(entryName);
  if (tableName) {
    await processTableEntry(part, model, entryName);
    return true;
  }

  const themeName = getThemeNameFromPath(entryName);
  if (themeName) {
    await processThemeEntry(part, model, themeName);
    return true;
  }

  // Pivot table files
  const pivotTableName = getPivotTableNameFromPath(entryName);
  if (pivotTableName) {
    await processPivotTableEntry(part, model, pivotTableName);
    return true;
  }

  const pivotTableRelsName = getPivotTableNameFromRelsPath(entryName);
  if (pivotTableRelsName) {
    await processPivotTableRelsEntry(part, model, pivotTableRelsName);
    return true;
  }

  // Pivot cache files
  const pivotCacheDefinitionName = getPivotCacheDefinitionNameFromPath(entryName);
  if (pivotCacheDefinitionName) {
    await processPivotCacheDefinitionEntry(part, model, pivotCacheDefinitionName);
    return true;
  }

  // A cache definition's relationships name its records part, which is how the two are paired.
  const pivotCacheDefinitionRelsName = getPivotCacheDefinitionNameFromRelsPath(entryName);
  if (pivotCacheDefinitionRelsName) {
    model.pivotCacheDefinitionRels[pivotCacheDefinitionRelsName] = await parseRelsPart(
      part,
      model,
      `xl/pivotCache/${pivotCacheDefinitionRelsName}.xml`
    );
    return true;
  }

  const pivotCacheRecordsName = getPivotCacheRecordsNameFromPath(entryName);
  if (pivotCacheRecordsName) {
    await processPivotCacheRecordsEntry(part, model, pivotCacheRecordsName);
    return true;
  }

  // External workbook links: xl/externalLinks/externalLinkN.xml and its
  // sibling _rels file. Both parts are required to reconstruct the
  // ExternalLinkModel (the .xml carries sheet names + cached values; the
  // .rels carries the target path and TargetMode).
  const externalLinkIndex = getExternalLinkIndexFromPath(entryName);
  if (externalLinkIndex !== undefined) {
    await processExternalLinkEntry(part, model, externalLinkIndex);
    return true;
  }

  const externalLinkRelsIndex = getExternalLinkIndexFromRelsPath(entryName);
  if (externalLinkRelsIndex !== undefined) {
    await processExternalLinkRelsEntry(part, model, externalLinkRelsIndex);
    return true;
  }

  // Chart files — parse natively before the passthrough catch-all
  const chartNumber = getChartNumberFromPath(entryName);
  if (chartNumber !== undefined) {
    await processChartEntry(part, model, chartNumber);
    return true;
  }

  const chartRelsNumber = getChartNumberFromRelsPath(entryName);
  if (chartRelsNumber !== undefined) {
    await processChartRelsEntry(part, model, chartRelsNumber);
    return true;
  }

  const chartStyleNumber = getChartStyleNumberFromPath(entryName);
  if (chartStyleNumber !== undefined) {
    model.chartStyles[chartStyleNumber] = await part.bytes();
    return true;
  }

  const chartColorsNumber = getChartColorsNumberFromPath(entryName);
  if (chartColorsNumber !== undefined) {
    model.chartColors[chartColorsNumber] = await part.bytes();
    return true;
  }

  const chartExStyleNumber = getChartExStyleNumberFromPath(entryName);
  if (chartExStyleNumber !== undefined) {
    model.chartExStyles[chartExStyleNumber] = await part.bytes();
    return true;
  }

  const chartExColorsNumber = getChartExColorsNumberFromPath(entryName);
  if (chartExColorsNumber !== undefined) {
    model.chartExColors[chartExColorsNumber] = await part.bytes();
    return true;
  }

  // ChartEx files (Office 2016+ extended charts) — raw bytes plus best-effort structured model
  const chartExNumber = getChartExNumberFromPath(entryName);
  if (chartExNumber !== undefined) {
    // Canonical prefixes, for the same reason as a chart's — see `processChartEntry`.
    const bytes = await part.bytes();
    const source = partText(bytes);
    model.chartExEntries[chartExNumber] = bytes;
    try {
      const rawXml = canonicalizeXml(source);
      const data = rawXml === source ? bytes : new TextEncoder().encode(rawXml);
      model.chartExEntries[chartExNumber] = data;
      const parsed = parseChartEx(rawXml);
      model.chartExStructuredEntries[chartExNumber] = {
        chartExNumber,
        model: parsed,
        rawData: data,
        modelSnapshot: snapshotChartModel(parsed)
      };
    } catch {
      // Keep legacy-safe passthrough if a third-party chartEx part is not parseable.
    }
    return true;
  }

  const chartExRelsNumber = getChartExNumberFromRelsPath(entryName);
  if (chartExRelsNumber !== undefined) {
    model.chartExRels[chartExRelsNumber] = await parseRelsPart(
      part,
      model,
      `xl/charts/chartEx${chartExRelsNumber}.xml`
    );
    return true;
  }

  // Raw-passthrough catch-all for Office 2010+ slicer/timeline
  // dashboard controls and their associated rels. documonster does not
  // model these structurally yet; capturing the bytes here prevents
  // silent data loss on round-trip when a dashboard workbook comes
  // through. Same idea covers the two-level rels files produced by
  // Excel (the `_rels` subfolder sits next to each part).
  if (
    /^xl\/slicers\/slicer\d+\.xml$/.test(entryName) ||
    /^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(entryName) ||
    /^xl\/timelines\/timeline\d+\.xml$/.test(entryName) ||
    /^xl\/timelineCaches\/timelineCache\d+\.xml$/.test(entryName) ||
    /^xl\/slicers\/_rels\/slicer\d+\.xml\.rels$/.test(entryName) ||
    /^xl\/slicerCaches\/_rels\/slicerCache\d+\.xml\.rels$/.test(entryName) ||
    /^xl\/timelines\/_rels\/timeline\d+\.xml\.rels$/.test(entryName) ||
    /^xl\/timelineCaches\/_rels\/timelineCache\d+\.xml\.rels$/.test(entryName)
  ) {
    const targetMap =
      entryName.startsWith("xl/slicers/") && !entryName.includes("/_rels/")
        ? (model.slicerParts ??= {} as Record<string, Uint8Array>)
        : entryName.startsWith("xl/slicerCaches/") && !entryName.includes("/_rels/")
          ? (model.slicerCacheParts ??= {} as Record<string, Uint8Array>)
          : entryName.startsWith("xl/timelines/") && !entryName.includes("/_rels/")
            ? (model.timelineParts ??= {} as Record<string, Uint8Array>)
            : entryName.startsWith("xl/timelineCaches/") && !entryName.includes("/_rels/")
              ? (model.timelineCacheParts ??= {} as Record<string, Uint8Array>)
              : entryName.startsWith("xl/slicers/_rels/")
                ? (model.slicerParts ??= {} as Record<string, Uint8Array>)
                : entryName.startsWith("xl/slicerCaches/_rels/")
                  ? (model.slicerCacheParts ??= {} as Record<string, Uint8Array>)
                  : entryName.startsWith("xl/timelines/_rels/")
                    ? (model.timelineParts ??= {} as Record<string, Uint8Array>)
                    : (model.timelineCacheParts ??= {} as Record<string, Uint8Array>);
    targetMap[entryName] = await part.bytes();
    return true;
  }

  // Nothing above recognised this entry. Keep it rather than drain it: an
  // unrecognised part is far more likely to be someone's data (a VBA project,
  // custom properties, a data connection) than something this writer is
  // entitled to delete. `collectOpaqueParts` applies the drop policy later,
  // once the whole package has been seen.
  if (isRelationshipsPart(entryName)) {
    const owner = ownerOfRelationshipsPart(entryName);
    if (owner !== undefined) {
      const bytes = await part.bytes();
      model.unrecognizedRelationships.set(owner, bytes);
      await parseRelsPart(bufferedPart(entryName, bytes), model, owner);
    }
    // Handled as relationships, not as bytes: a preserved part's `.rels` is
    // re-emitted from its parsed `relationships` so that a relationship
    // pointing at something we dropped does not survive as a dangling
    // reference. Returning true stops the caller draining it as unknown.
    return true;
  }

  model.opaqueUnknownEntries.set(entryName, await part.bytes());
  return true;
}

/**
 * Record a parsed `.rels` file against the part that declares it.
 *
 * Both the modelled rels (root, workbook) and an opaque part's own rels land
 * here, because resolving "what pointed at this preserved part" needs every
 * relationship in the package, not just the unrecognised ones.
 */
function recordOpaqueRelationships(
  model: any,
  source: string,
  rels: readonly RelationshipModel[] | undefined
): void {
  if (!rels || rels.length === 0) {
    return;
  }
  // `Id`/`Type`/`Target` are optional on `RelationshipModel` because it is the
  // raw attribute bag the SAX parser produced, so a malformed `.rels` can be
  // missing any of them. Such an entry is skipped rather than defaulted: an
  // edge with no target cannot make anything reachable, and inventing one would
  // put a broken relationship into the output.
  const recorded: OpaqueRelationship[] = [];
  for (const rel of rels) {
    if (rel.Id === undefined || rel.Type === undefined || rel.Target === undefined) {
      continue;
    }
    recorded.push({
      id: rel.Id,
      type: rel.Type,
      target: rel.Target,
      targetMode: rel.TargetMode
    });
  }
  if (recorded.length > 0) {
    model.opaqueRelationshipsBySource.set(source, recorded);
  }
}
