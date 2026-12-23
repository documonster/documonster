/**
 * Read an XLSB package into a workbook.
 *
 * The part readers in `read/parts.ts` hand back cells; this turns them into a populated
 * `WorkbookData` through the public cell API, so an XLSB read produces a workbook
 * indistinguishable from an XLSX one — same handles, same accessors, same everything
 * downstream.
 *
 * Going through `Cell.setValue` rather than assembling a `WorkbookModel` and calling
 * `setWorkbookModel` is deliberate. The model is a serialisation shape with a dozen
 * interdependent fields, and building one by hand means reproducing invariants that the
 * cell API already maintains — dimensions, row materialisation, shared-string bookkeeping.
 * The cost is one function call per cell; the benefit is that a reader cannot construct a
 * workbook the rest of the library considers malformed.
 */

import type { ExtractedFile, extractAll } from "@archive/unzip/extract";
import { ZipParser } from "@archive/unzip/zip-parser";
import { cellSetComment } from "@excel/core/cell";
import { columnToModel } from "@excel/core/column";
import { dataValidationAdd } from "@excel/core/data-validations";
// The public cell surface, on purpose: setting a value through it is what keeps dimensions,
// row materialisation and shared-string bookkeeping consistent.
import type { FormCheckboxModel, LegacyControlModel } from "@excel/core/form-control";
import { formCheckboxFromModel } from "@excel/core/form-control";
import { boundsRef } from "@excel/core/hyperlink";
import { imageCreate } from "@excel/core/image";
import { withKeptAttributes } from "@excel/core/kept-attributes";
import { adoptWorkbookContents, loadDefinedNamesModel } from "@excel/core/model-load";
import { noteAsRead } from "@excel/core/note";
import type { OpaqueSourceRelationship } from "@excel/core/opaque-part";
import { applyPrintName, isPrintName, type PrintSetup } from "@excel/core/print-names";
import {
  finishSheetHoldings,
  holdCells,
  sheetLimits,
  startWorksheetHoldings
} from "@excel/core/read-holdings";
import { attachHyperlink } from "@excel/core/sheet-hyperlinks";
import { markStoredSpills } from "@excel/core/stored-spills";
import { shareCellStyle } from "@excel/core/style-sharing";
import { StyledBlankGrid, takeStyledBlanks } from "@excel/core/styled-blanks";
import {
  adoptLoadedTotals,
  createTable,
  sanitizeTableName,
  tableName,
  tableSetModel,
  type TableModel
} from "@excel/core/table";
import {
  createReadLosses,
  dropFromSheet,
  dropFromWorkbook,
  reportKept
} from "@excel/core/unsupported";
import type { WorkbookData } from "@excel/core/workbook-core";
import {
  registerWorkbookImage,
  addCellStyle,
  findCellStyleEntry,
  getDefinedNames,
  getWorksheets,
  isNormalCellStyleName
} from "@excel/core/workbook-core";
import type { ExternalLinkModel } from "@excel/core/workbook-model";
import { getWorkbookModelForHash } from "@excel/core/workbook-model";
import { addWorksheet, createWorkbook } from "@excel/core/workbook.browser";
import {
  addBackgroundImage,
  mergeCellsAsRead,
  getColumn as worksheetColumn,
  getRow as worksheetRow
} from "@excel/core/worksheet";
import type { Worksheet } from "@excel/core/worksheet";
import {
  getCell,
  setColumnFormatAsRead,
  setRowFormatAsRead,
  setStyledBlankRanges,
  type WorksheetData
} from "@excel/core/worksheet-core";
import { ExcelPackageError, XlsbFormulaDecodeError, XlsbParseError } from "@excel/errors";
import { setValue } from "@excel/surface/cell";
import { setWidth as setColumnWidth } from "@excel/surface/column";
import { setHeight as setRowHeight } from "@excel/surface/row";
import type { Style } from "@excel/types";
import { decodeCell, decodeRange, encodeCol } from "@excel/utils/address";
import { resolveColumnRanges } from "@excel/utils/column-ranges";
import { containerReadError, containerReadLimits } from "@excel/utils/container-errors";
import type { ContainerReadOptions } from "@excel/utils/container-errors";
import { contentTypeLookup, conventionalNames } from "@excel/utils/conventional-part-names";
import { mediaFromDrawingAnchors } from "@excel/utils/drawing-utils";
import { parseHeaderImageShapeName } from "@excel/utils/header-image-section";
import { modelSheetPixels } from "@excel/utils/note-geometry";
import { assignNumFmtId, showsDate } from "@excel/utils/num-fmt-id";
import { OOXML_PATHS } from "@excel/utils/ooxml-paths";
import {
  attrByLocalName,
  findChildrenLocal,
  tryParseXml
} from "@excel/utils/ooxml-validator/xml-utils";
import { packagePartNames } from "@excel/utils/package-part-names";
import type { PackagePartNames } from "@excel/utils/package-part-names";
import { partText } from "@excel/utils/part-decoder";
import { setAsideInvalidSheetSettings } from "@excel/utils/sheet-settings-checks";
import { markStoredOrdinaryFormula } from "@excel/utils/stored-formulas";
import { slideValidation, validationAnchor } from "@excel/utils/validation-anchor";
import { iterateInterpretableRecords } from "@excel/xlsb/binary";
import {
  defaultCellFormat,
  numberFormatIdAt,
  styleAt,
  styleWithNumberFormatId,
  withNumberFormatId
} from "@excel/xlsb/cell-styles";
import { readCommentsPart } from "@excel/xlsb/comments";
import { XLSB_WORKBOOK_PART as WORKBOOK_PART } from "@excel/xlsb/detect";
import { readDxf } from "@excel/xlsb/dxf";
import { readExternalLinkPart } from "@excel/xlsb/external-links";
import { formulaText } from "@excel/xlsb/formula/ptg";
import { readDynamicArrayCellMetadata } from "@excel/xlsb/metadata";
import { modelHash } from "@excel/xlsb/model-hash";
import {
  readExternalLinkSheetNames,
  readSharedStrings,
  readWorkbookPart,
  readWorksheetPart,
  type ReadCell,
  type ReadHyperlink
} from "@excel/xlsb/read/parts";
import { recordSpec } from "@excel/xlsb/spec/records";
import type { StyleTable } from "@excel/xlsb/styles";
import { readStyles } from "@excel/xlsb/styles";
import { type ReadTableColumn, readTablePart } from "@excel/xlsb/tables";
import {
  collectOpaqueParts,
  groupOpaqueRelationshipsBySource,
  isRelationshipsPart,
  ownerOfRelationshipsPart,
  resolveRelationshipTarget
} from "@excel/xlsx/opaque-parts";
import { RelType } from "@excel/xlsx/rel-type";
import {
  parsePersonList,
  parseThreadedComments
} from "@excel/xlsx/xform/comment/threaded-comments-parse";
import { type VmlNoteShape, withVmlNote } from "@excel/xlsx/xform/comment/vml-note";
import { pairCtrlProps } from "@excel/xlsx/xform/drawing/ctrl-prop-pairing";
import { parseXformStream } from "@excel/xlsx/xform/parse-xform";
import { appendAll } from "@utils/array";
import { excelNameKey } from "@utils/name-key";
import { excelToDateIfInRange } from "@utils/utils";
import { XmlError } from "@xml/errors";

/** What a read could not fully recover, for the caller to inspect. */
export interface XlsbReadDiagnostics {
  /** Cell records recognised but not decodable, by record name. */
  readonly unreadRecords: ReadonlyMap<string, number>;
  /**
   * Record ids this library has no name for, counted by id across every sheet.
   *
   * A non-empty map is not an error — a workbook may legitimately carry records from a newer
   * schema — but it is the only signal that the file holds something this reader passed over.
   */
  readonly unknownRecords: ReadonlyMap<number, number>;
  /** Formula expressions that could not be decoded, as `Sheet!A1`. */
  readonly undecodedFormulas: readonly string[];
  /**
   * Cells whose expression was deliberately not decoded, as `Sheet!A1`.
   *
   * Non-empty only under `formulas: "cached"`, and *not* a loss report: the caller asked for the cached value. Kept
   * separate from {@link undecodedFormulas} for exactly that reason — merging them would make a deliberate choice
   * indistinguishable from a failure.
   */
  readonly cachedOnlyFormulas: readonly string[];
  /** Cells deferring to a shared formula, which is not resolved yet. */
  readonly sharedFormulaCells: readonly string[];
  /**
   * Everything above that is an actual *loss*, as `Sheet!A1: reason` or `Sheet: reason`.
   *
   * The maps above are structured for a test to assert against; this is the list a caller is told.
   * They are not the same set, and the difference is `unknownRecords`: a record id this library has
   * no name for is usually a newer schema's extension rather than missing content — every workbook in
   * the reference corpus has some — so treating it as a loss would make `unsupported: "error"` reject
   * ordinary files and teach callers to switch it off, which is the one outcome worse than silence.
   */
  readonly lost: readonly string[];
}

/**
 * Read XLSB bytes into `workbook`, replacing its contents and returning what was lost.
 *
 * **The read happens into a workbook of this function's own, and `workbook` is only touched once it
 * has succeeded.** Both halves of that were wrong before, and both were wrong in a way a test that
 * reads into a fresh workbook cannot see:
 *
 * - It *added* to the target instead of replacing it. `Workbook.read` on a workbook that already had
 *   sheets appended new ones, kept the old defined names, and threw part-way through on a duplicate
 *   sheet name — while the XLSX path, which builds a model and applies it with `setWorkbookModel`,
 *   has always replaced. Two readers behind one public function disagreeing about what "read" means is
 *   not a defensible difference.
 * - It was not atomic. The epoch was assigned, then the names, then each sheet in turn, so a package
 *   that failed on its fourth sheet left the caller holding three sheets, a changed epoch and no
 *   error-free way to tell.
 *
 * The commit goes through `getWorkbookModel`/`setWorkbookModel` — the same pair the XLSX reader ends
 * with — rather than a hand-written field copy. That is the point: a field the pair does not carry is
 * already not carried for an XLSX read, so the two formats cannot drift apart here, and adding a field
 * to the model does not create a third place to remember.
 *
 * A field-by-field copy would be cheaper and is wrong for a reason worth recording, because it looks
 * like it would work: a worksheet holds a back-reference to the workbook that owns it, so moving the
 * `_worksheets` array across leaves every sheet pointing at the scratch workbook. `setWorkbookModel`
 * rebuilds them against the target, which is exactly the coupling a property copy would silently break.
 *
 * The measured cost of the transplant is about 50 ms on a 20,000-row, 40,000-cell workbook — 76 ms to
 * 124 ms. That is proportionate rather than free, and the comparison that settles it is the other
 * reader: XLSX reads the same data in 264 ms, and pays this same cost at the end for the same reason.
 * An XLSB read remains more than twice as fast, and it is now as difficult to leave a workbook
 * half-updated as it already was there.
 *
 * @returns Diagnostics describing what could not be recovered. Returned rather than thrown, because
 *          the decision belongs to the caller: a workbook whose cells read but whose rich text did not
 *          is still useful, and `writeXlsbBytes`'s counterpart for this is the `unsupported` option.
 */
export async function readXlsbPackage(
  workbook: WorkbookData,
  bytes: Uint8Array,
  source = "<buffer>"
): Promise<XlsbReadDiagnostics> {
  const parsed = await parseXlsbPackage(bytes, source);
  commitXlsbRead(workbook, parsed);
  return parsed.diagnostics;
}

/** A package read but not yet applied to anything. */
export interface ParsedXlsbPackage {
  /** The workbook the file was read into, for `adoptWorkbookContents` to hand its contents to the caller's. */
  readonly workbook: WorkbookData;
  readonly diagnostics: XlsbReadDiagnostics;
  /**
   * The package's own bytes, when the caller may want them back verbatim.
   *
   * Absent when the read cannot support that — a collapsed blank-cell read is still exact, but a caller who asked
   * for a *partial* read would get a package that no longer matches its model.
   */
  readonly source?: Uint8Array;
}

/**
 * Read a package into a model, touching no caller's workbook.
 *
 * Separate from the commit so a caller can **decide before anything is applied**. That is what
 * `unsupported: "error"` needs and did not have: the check ran on the diagnostics this returns, but the
 * commit had already happened, so a rejected read still replaced the caller's workbook. A failure that
 * leaves the target modified is not a failure a caller can recover from, which is the whole reason the
 * scratch workbook exists.
 */
/**
 * How an XLSB read treats things the model can hold more than one way.
 */
export interface XlsbReadOptions {
  /**
   * What to do with cells that carry formatting and no value.
   *
   * - `"keep"` (the default) gives each one a cell in the model, which is what every reader here has always done
   *   and what a caller iterating cells expects.
   * - `"collapse"` accumulates them into rectangles instead. Excel writes a `BrtCellBlank` for every cell that
   *   carries formatting past the data, so a sheet with a formatted column has one per row to the sheet's end:
   *   measured at 169.7 MB of retained heap for 322,520 such records against 253 rows of actual data.
   *
   * **`"collapse"` is lossless for XLSB, which is the point of the name.** The rectangles describe exactly the
   * records they came from, so writing the workbook back reproduces them and nothing is owed to a fidelity
   * report. Writing a collapsed read as *XLSX* does drop the blank formatting — and **it does not currently say so**:
   * this used to claim the `unsupported` channel carried it, and that channel does not exist on the XLSX write path.
   * `Workbook.toBuffer(..., { format: "xlsx", unsupported: "error" })` accepts the option and never consults it, so the
   * only writer that reports losses is the XLSB one. Stated here rather than left as an inaccurate promise; the same gap
   * is why a chartsheet read from XLSB and written as XLSX becomes an empty worksheet silently.
   */
  readonly blankCells?: "keep" | "collapse";
  /**
   * What to do with a formula cell's expression.
   *
   * A formula cell in XLSB carries two things: the value Excel last computed, and the token stream that computed it.
   * The value always decodes — it is a number, a string or an error in a fixed layout. The token stream is where the
   * format is genuinely hard, and where this codec can be defeated by a construct it has not met.
   *
   * The three answers differ in what happens then, and a caller has a real stake in the choice:
   *
   * - `"preserve"` (the default) decodes what it can and keeps the cached value where it cannot, listing the address
   *   under `diagnostics.undecodedFormulas`. Nothing is invented and nothing throws, which is what a caller opening
   *   an arbitrary file wants; the cost is that the loss is only visible to someone who reads the diagnostics.
   * - `"cached"` does not decode expressions at all. Every formula cell becomes its cached value, and the addresses
   *   are listed under `diagnostics.cachedOnlyFormulas`. Choose it to extract numbers from a large workbook without
   *   paying for token decoding, or when a computed value from Excel is worth more than an expression from this
   *   library. Writing such a read back therefore emits literals, and the fidelity report says so.
   * - `"error"` throws {@link XlsbFormulaDecodeError} on the first expression it cannot decode. Choose it when a
   *   dropped formula is a corrupt result rather than a degraded one — a pipeline recalculating the workbook gets a
   *   failure it can act on instead of a silently constant cell.
   *
   * The default is `"preserve"` because it is what this reader has always done, so the option adds a choice without
   * changing an existing caller's behaviour.
   */
  readonly formulas?: "preserve" | "cached" | "error";
  /**
   * Container limits and integrity checking — the `zip` options of `Workbook.read`, applied as the XLSX reader applies
   * them ({@link containerReadLimits}). A limit hit is an `ExcelLimitExceededError`; a part that fails its CRC-32 an
   * `ExcelPackageError` (`reason: "damaged"`) whose `cause` is the archive's `ZipCrc32MismatchError`, unless
   * `checkCrc32: false`.
   */
  readonly zip?: ContainerReadOptions;
  /** Refuse a worksheet with more rows than this, as the XLSX reader does (`ExcelLimitExceededError`). */
  readonly maxRows?: number;
  /** Refuse a worksheet with more rows that hold no cell than this, as the XLSX reader does. */
  readonly maxEmptyRows?: number;
  /** Refuse a worksheet with more columns than this, as the XLSX reader does (`ExcelLimitExceededError`). */
  readonly maxCols?: number;
}

export async function parseXlsbPackage(
  bytes: Uint8Array,
  source = "<buffer>",
  options: XlsbReadOptions = {}
): Promise<ParsedXlsbPackage> {
  // `createWorkbook` rather than a bare object so every invariant the cell API maintains below is
  // maintained against a real workbook.
  const scratch = createWorkbook();
  const diagnostics = await readInto(scratch, bytes, source, options);
  // **A lossy read keeps no passthrough source.**
  //
  // `_xlsbSource` lets an unchanged workbook be written back as the bytes it arrived as, and the argument for that is
  // that `writeXlsbPackage` is a function of the model — so an unchanged model would produce equivalent bytes anyway,
  // and the original merely carries the imperfectly-modelled parts more faithfully.
  //
  // `formulas: "cached"` breaks that premise: it deliberately drops every expression, so the model is *no longer*
  // equivalent to the package it came from. Keeping the source made a `cached` read write its formulas straight back —
  // nine of them, byte for byte — while the documented behaviour is to emit literals. Worse, one unrelated edit would
  // flip it, so the output's semantics depended on whether anything else had been touched.
  //
  // `blankCells: "collapse"` is *not* lossy in this container and keeps its source: the rectangles reproduce the
  // records they came from exactly, which is what the option's name promises and what `passthrough.node.test.ts` pins.
  const lossyRead = options.formulas === "cached";
  return {
    workbook: scratch,
    diagnostics,
    ...(lossyRead ? {} : { source: bytes })
  };
}

/** Apply a parsed package, replacing whatever the workbook held. */
export function commitXlsbRead(workbook: WorkbookData, parsed: ParsedXlsbPackage): void {
  adoptWorkbookContents(workbook, parsed.workbook);
  // **The bytes this workbook arrived as, and what its model hashed to at that moment.**
  //
  // Kept so that writing it back *unchanged* can return the original package instead of rebuilding one. That is not
  // a shortcut: `writeXlsbPackage` is a function of the model, so an unchanged model would produce equivalent bytes
  // anyway — but the original also carries the parts this library models imperfectly exactly as Excel wrote them,
  // which no rebuild can promise. Charts, macros, pivot caches and anything not yet understood survive a
  // read-and-write untouched.
  //
  // A hash rather than a copy of the model: the workbook this matters most for is the large one, and doubling it to
  // detect a change is the wrong trade. See `modelHash` for why the walk is generic.
  if (parsed.source !== undefined) {
    (workbook as unknown as { _xlsbSource?: { bytes: Uint8Array; hash: Uint8Array } })._xlsbSource =
      {
        bytes: parsed.source,
        // Hashed from the workbook as committed, its rows built one at a time as the walk reaches them: a whole model
        // built for the walk peaked at the size of a second workbook. It hashes as `getWorkbookModel` does, which is
        // what a write compares against.
        hash: modelHash(getWorkbookModelForHash(workbook))
      };
  }
}

async function readInto(
  workbook: WorkbookData,
  bytes: Uint8Array,
  source: string,
  options: XlsbReadOptions
): Promise<XlsbReadDiagnostics> {
  // Every entry, in the archive's order — not `extractAll`'s map, which keeps one of two entries of the same name and
  // would hide that the package holds both.
  const extracted: ExtractedFile[] = [];
  try {
    await new ZipParser(bytes, containerReadLimits(options.zip)).forEach(async (entry, getData) => {
      extracted.push({
        path: entry.path,
        data: await getData(),
        type: entry.type,
        size: entry.uncompressedSize,
        mode: entry.mode
      });
    });
  } catch (error) {
    // A damaged package, or bytes that are not one, reported as the XLSX reader reports them.
    throw containerReadError(error, source, "XLSB", bytes);
  }
  // A folder entry is not a part (OPC §9.1.1.1): carried through, it would be
  // written back and declared in [Content_Types].xml, which Excel refuses.
  // Every other entry is keyed by its part name, so a part spelt in another case is the part this reader looks for.
  const partNames = packagePartNames(source);
  const entries: Awaited<ReturnType<typeof extractAll>> = new Map(
    extracted
      .filter(file => file.type !== "directory" && !/[/\\]$/.test(file.path))
      .map(file => [partNames.add(file.path), file])
  );
  const declarations = moveToConventionalNames(entries, partNames);
  try {
    return await readEntries(workbook, entries, partNames, source, options, declarations);
  } catch (error) {
    throw underDeclaredName(error, partNames);
  }
}

/**
 * `error`, naming a part read under a name of Excel's (`moveToConventionalNames`) by the name the package gave it: an
 * error naming a name the reader chose would send the caller looking for a part the file does not have.
 */
function underDeclaredName(error: unknown, partNames: PackagePartNames): unknown {
  if (!(error instanceof XlsbParseError)) {
    return error;
  }
  const declared = partNames.declaredName(error.part);
  return declared === error.part
    ? error
    : new XlsbParseError(declared, error.message.slice(error.part.length + 2), { cause: error });
}

/**
 * The package's parts, keyed by the names they are read under, into `workbook` — with its declarations as
 * `moveToConventionalNames` read them, when they still hold.
 */
async function readEntries(
  workbook: WorkbookData,
  entries: Awaited<ReturnType<typeof extractAll>>,
  partNames: PackagePartNames,
  source: string,
  options: XlsbReadOptions,
  declarations: PackageDeclarations | undefined
): Promise<XlsbReadDiagnostics> {
  const workbookPart = findPart(entries, WORKBOOK_PART);
  if (!workbookPart) {
    throw findPart(entries, OOXML_PATHS.xlWorkbook)
      ? new ExcelPackageError(
          source,
          "format-mismatch",
          `the package contains ${OOXML_PATHS.xlWorkbook} and no ${WORKBOOK_PART}, so it is XLSX and not XLSB. ` +
            `Pass format: "xlsx" — Workbook.read also detects it when no format is given.`
        )
      : new ExcelPackageError(
          source,
          "not-a-workbook",
          `not an XLSB package: no ${WORKBOOK_PART}, and no ${OOXML_PATHS.xlWorkbook} either, so the package is ` +
            `not a workbook.`
        );
  }

  // What the workbook relates to it, by relationship id: read once, for every lookup below.
  const workbookRels = workbookRelationships(entries, partNames);
  const {
    sheets,
    formulaContext: workbookFormulaContext,
    namedRanges,
    names: readNames,
    undecodableNames,
    undefinedNames,
    malformedSheets,
    date1904,
    workbookProperties,
    calcProperties,
    bookViews,
    bookProtection,
    pivotCaches,
    externalLinkRelIds
  } = readWorkbookPart(workbookPart, WORKBOOK_PART, relId => {
    // An external workbook's sheet names are in its link part, which the workbook names by relationship.
    const target = workbookRels.get(relId);
    const linkPart = target === undefined ? undefined : findPart(entries, target.path);
    return linkPart === undefined ? undefined : readExternalLinkSheetNames(linkPart, target!.path);
  });
  // Recorded on the workbook so a caller sees what the file said, and so a later write can
  // reproduce the epoch rather than silently normalising every date to 1900.
  workbook.properties = withKeptAttributes(
    { ...workbook.properties, date1904 },
    "workbookPr",
    workbookProperties
  );
  if (calcProperties !== undefined) {
    const { kept, ...modelled } = calcProperties;
    workbook.calcProperties = withKeptAttributes(
      { ...workbook.calcProperties, ...modelled },
      "calcPr",
      kept
    );
  }
  if (bookViews !== undefined && bookViews.length > 0) {
    workbook.views = bookViews as never;
  }
  // The cache bindings. Carried on the workbook rather than turned into `pivotTables`, because the parts they
  // point at are opaque bytes and this reader does not model a pivot table — the binding is the one piece
  // that lives in a *rebuilt* part and would otherwise be dropped, leaving a cache definition nothing
  // announces.
  if (pivotCaches !== undefined && pivotCaches.length > 0) {
    // Each binding's own part path, resolved through the workbook's relationships — see
    // `PivotCacheBinding.definitionPath`. Without it the writer had to pair bindings with preserved parts by array
    // position, and ZIP order is not the order `workbook.bin` declares them in.
    (workbook as unknown as { _xlsbPivotCaches?: unknown })._xlsbPivotCaches = pivotCaches.map(
      binding => {
        const resolved = workbookRels.get(binding.relationshipId);
        return resolved === undefined
          ? binding
          : { ...binding, definitionPath: resolved.path.toLowerCase() };
      }
    );
  }
  // The workbook-level author list a threaded comment's `personId` points at. Read before the sheets,
  // because a comment without it is attributed to nobody.
  const personPart = findPart(entries, "xl/persons/person.xml");
  if (personPart !== undefined) {
    const persons = parsePersonList(partText(personPart));
    if (persons.length > 0) {
      // Assigned rather than passed through `registerPerson`, and that is the point: the setter mints a
      // *new* GUID, while a threaded comment's `personId` names the one in the file. Registering them
      // would leave every comment pointing at an id no person carries — attributed to nobody, which is
      // the outcome reading the part at all was meant to prevent.
      (workbook as unknown as { _persons: unknown[] })._persons = persons;
    }
  }
  if (bookProtection !== undefined) {
    workbook.protection = bookProtection as never;
  }

  /**
   * Losses in the order they were found, as `Sheet!A1: reason` or `Sheet: reason`. What is reported but kept
   * (`reportKept`) is what a write carries back regardless, so recording it as dropped would make every later write of
   * an ordinary Excel file refuse.
   */
  const losses = createReadLosses();
  const lost = losses.lost;

  // **Through the same classification the XLSX reader uses.** A name arrives as the text Excel shows for its
  // definition — exactly what `<definedName>` holds in the XLSX form of the same workbook — so a reference, a
  // formula (`SUM(S!$A$1:$A$3)*2`), a constant (`0.2`) and something opaque are told apart the same way in both
  // formats, and a sheet-local name keeps its `localSheetId`. Names used to enter one at a time through
  // `definedNamesAdd`, which takes an A1 reference: every formula or constant name was dropped and reported, and
  // every local one became global.
  //
  // `_xlnm.Print_Area` and `_xlnm.Print_Titles` are the exception, as they are in XLSX: they are how a sheet's print
  // area and print titles are stored, and they are applied to the sheets below rather than listed as names. A
  // workbook-scoped one belongs to no sheet, so it stays a name — Excel leaves `_xlnm.Print_Area` = `#REF!` behind
  // when the sheet it described is deleted, and reporting it lost dropped it from every rewrite.
  const isSheetPrintName = (named: { name: string; localSheetId?: number }): boolean =>
    isPrintName(named.name) && named.localSheetId !== undefined;
  const printNames = namedRanges.filter(isSheetPrintName);
  loadDefinedNamesModel(
    getDefinedNames(workbook),
    readNames
      .filter(named => !isSheetPrintName(named))
      .map(named => ({
        name: named.name,
        ranges: [],
        rawText: named.text,
        ...(named.localSheetId === undefined ? {} : { localSheetId: named.localSheetId }),
        ...(named.hidden === true ? { hidden: true } : {})
      }))
  );
  for (const position of malformedSheets) {
    dropFromWorkbook(
      losses,
      `sheet ${position}: the workbook's record for it could not be decoded`
    );
  }
  for (const name of undecodableNames) {
    dropFromWorkbook(losses, `${name}: defined name whose definition could not be decoded`);
  }
  // A name whose record defines nothing. It cannot enter the model, and a formula that names one keeps the name —
  // which is what Excel's own future-function placeholders (`_xlfn.CONCAT`) are, so nothing a write needs is gone.
  for (const name of undefinedNames) {
    reportKept(losses, `${name}: defined name with no definition`);
  }

  // Before the sheets, so that a malformed properties part fails the read rather than half of it.
  await readDocumentProperties(workbook, entries);

  const sharedStringsPart = findPart(entries, "xl/sharedStrings.bin");
  const readStrings = sharedStringsPart
    ? readSharedStrings(sharedStringsPart, "xl/sharedStrings.bin")
    : { texts: [], runs: new Map(), richCount: 0, phoneticCount: 0 };
  const sharedStrings = readStrings.texts;
  if (readStrings.richCount > 0) {
    // An entry whose trailing bytes are neither formatting runs nor phonetic data: a record longer than the shape it
    // declares. The text survives and whatever those bytes meant does not, which is still worth naming.
    dropFromWorkbook(
      losses,
      `xl/sharedStrings.bin: unreadable trailing bytes on ${readStrings.richCount} string(s)`
    );
  }
  if (readStrings.phoneticCount > 0) {
    // The reading of a Japanese string (furigana), which the model has no place for; the text and its runs are read.
    dropFromWorkbook(
      losses,
      `xl/sharedStrings.bin: phonetic readings of ${readStrings.phoneticCount} string(s)`
    );
  }

  // Read before any worksheet, because a cell's style index means nothing without it.
  // Which `BrtCellMeta` indices mark a dynamic array — the same reading the XLSX reader gives `cm` through
  // `metadata.xml`. Interpreted rather than preserved, so the writer regenerates it from the cells that need it.
  const metadataPart = findPart(entries, "xl/metadata.bin");
  const dynamicArrayCellMetadata =
    metadataPart === undefined
      ? new Set<number>()
      : readDynamicArrayCellMetadata(metadataPart, "xl/metadata.bin");
  const stylesPart = findPart(entries, "xl/styles.bin");
  const styles = stylesPart ? readStyles(stylesPart, "xl/styles.bin") : undefined;
  // Named cell styles, through the public setter so that the name validation and the `_cellStyles` map
  // a caller reads are both the ones a fresh definition would produce.
  // Names compare without regard to case, as Excel compares them: of two that differ only in case the first is kept,
  // as Excel keeps it, and a custom style spelt like "normal" is the built-in.
  for (const named of styles?.namedStyles ?? []) {
    const { name, numberFormatId, ...facets } = named;
    if (isNormalCellStyleName(name) || findCellStyleEntry(workbook, name) !== undefined) {
      continue;
    }
    addCellStyle(
      workbook,
      name,
      withNumberFormatId(facets as Partial<Style>, numberFormatId) as never
    );
  }
  // The palette every `indexed` colour of the workbook means, as the XLSX reader keeps `<colors>`.
  if (styles?.colors !== undefined) {
    workbook._colors = styles.colors;
  }
  // The differential-format table at its source indices: a preserved `<colorFilter>` names its format by
  // position in it, and the rules resolved below hold these same objects. See `WorkbookCore._dxfs`.
  if (styles !== undefined && styles.dxfs.length > 0) {
    workbook._dxfs = [...styles.dxfs];
  }
  for (const entry of styles?.colorsUnread ?? []) {
    dropFromWorkbook(losses, `xl/styles.bin: ${entry}`);
  }
  for (const entry of styles?.dxfUnread ?? []) {
    dropFromWorkbook(losses, `xl/styles.bin: ${entry}`);
  }
  // A format naming a number format id the part does not define has no code to lose; the id is what is kept.
  for (const entry of styles?.danglingFormats ?? []) {
    reportKept(losses, `xl/styles.bin: ${entry}`);
  }
  // Font index 0 is what an unstyled cell inherits, so it belongs to the workbook rather than to any
  // cell format. `writeStyles` reads it back from here; without it an XLSB round trip replaced the
  // author's default with Calibri 11.
  if (styles?.defaultFont !== undefined) {
    workbook._defaultFont = styles.defaultFont;
  }
  workbook._defaultStyle = defaultCellFormat(styles);
  workbook._normalStyle = styles?.normalFormat;

  const unreadRecords = new Map<string, number>();
  const unknownRecords = new Map<number, number>();
  const undecodedFormulas: string[] = [];
  const cachedOnlyFormulas: string[] = [];
  const sharedFormulaCells: string[] = [];
  /** The sheet each of `sharedFormulaCells` is on. */
  const sharedFormulaSheets: { id: number; name: string }[] = [];

  // Everything the reader did not interpret, preserved verbatim. The corpus makes the cost of not
  // doing this concrete: two workbooks carry `xl/vbaProject.bin`, one carries
  // `xl/printerSettings/`, two carry `xl/media/` and `xl/drawings/`, and **all nine** carry
  // `xl/theme/theme1.xml`. A read-modify-write silently dropped every one of them — and losing the
  // theme is not cosmetic, because a `{ theme: 1 }` colour resolves through it.
  //
  // This reuses the mechanism `xlsx/` already has rather than a second one: the drop policy (stale
  // caches, invalidated signatures), the relationship rewriting and the content-type declarations
  // are the same problem in a different container.
  const sheetParts = resolveSheetParts(
    workbookRels,
    sheets.map(sheet => sheet.relId)
  );
  const contentTypes = declarations?.contentTypes ?? readContentTypes(entries, partNames);
  // Every `.rels` in the package, kept rather than consumed. `collectOpaqueParts` only records the
  // relationships that reach a *preserved part*, which by construction excludes every external one — and
  // a hyperlink's destination is an external relationship. So the sheet-level lookup below reads from
  // here instead of from the opaque graph.
  const relationshipsBySource =
    declarations?.relationshipsBySource ?? readRelationshipsBySource(entries, partNames);
  // The other workbooks the formulas read: each link part's target, sheets and cached values, numbered as the formulas
  // number them — by the order of their `BrtSupBookSrc` records.
  const externalLinks: ExternalLinkModel[] = [];
  for (const [position, relId] of externalLinkRelIds.entries()) {
    const target = relId === undefined ? undefined : workbookRels.get(relId);
    const bytes = target === undefined ? undefined : findPart(entries, target.path);
    const link = bytes === undefined ? undefined : readExternalLinkPart(bytes, target!.path);
    const bookRel = (relationshipsBySource.get(target?.path ?? "") ?? []).find(
      relationship => relationship.id === link?.relationshipId
    );
    if (link === undefined || bookRel === undefined) {
      dropFromWorkbook(
        losses,
        `workbook: external workbook link [${position + 1}], whose part does not name the workbook`
      );
      continue;
    }
    externalLinks.push({
      index: position + 1,
      target: bookRel.target,
      targetMode: bookRel.targetMode === "External" ? "External" : "Internal",
      sheetNames: [...link.sheetNames],
      cachedValues: link.cachedValues
    });
  }
  if (externalLinks.length > 0) {
    workbook.externalLinks = externalLinks;
  }
  // **A VML drawing whose notes are parsed is regenerated, so it must not also be preserved.**
  //
  // A note needs two parts: the text, and a legacy VML drawing that gives it a box. The text is parsed here and both
  // writers compose the VML again from it — at the same path the original used. Keeping the original as well left the
  // sheet with *two* `vmlDrawing` relationships pointing at one path, and since the XLSX reader builds a note from
  // the shape it finds there, three of `poi-comments.xlsb`'s four notes came back as nothing after a conversion.
  //
  // This is the other half of a defect fixed earlier in this reader: a part that is parsed must not be preserved.
  // The comments part was caught then; the drawing that renders it was not, because nothing reads it — and "nothing
  // reads it" was the wrong test. The right one is "a writer here authors it".
  //
  // Decided from the relationships rather than from the parsed notes, because the opaque set is collected before any
  // sheet is read. A sheet with a `Comments` relationship will have its notes parsed, which is all this needs to
  // know — and a sheet *without* one keeps its VML untouched, which is what leaves a form control's drawing alone.
  const regeneratedVml = new Set<string>();
  // The same holds for a sheet's legacy checkboxes: they are read into the model from its VML (below), and
  // both writers compose that VML and the controls' ctrlProp parts again. Parsed here rather than when the
  // sheet is read for the reason above — the opaque set has to be settled first — and kept by VML path so
  // the sheet loop does not parse it twice.
  const vmlCheckboxes = new Map<string, FormCheckboxModel[]>();
  /** The same part's other controls (buttons, list boxes, …), kept as read. */
  const vmlLegacyControls = new Map<string, LegacyControlModel[]>();
  /** The same part's note shapes, as `VmlShapeXform` parses them. */
  const vmlNotes = new Map<string, readonly VmlNoteShape[]>();
  /** `sheetPath#rId` of each drawing regenerated from the model rather than preserved. */
  const bridgeOnlyDrawings = new Set<string>();
  /** The same drawings when they hold pictures, which the sheet loop reads into the model. */
  const pictureDrawings = new Map<string, { path: string; xml: string }>();
  /** Workbook media read from image parts, by part path, so every picture of one part shares one medium. */
  const imageParts = new Map<string, number>();
  /** The workbook medium of the image part at `target`: registered the first time a picture names it. */
  const workbookImageOf = (target: string, bytes: Uint8Array): number => {
    const key = target.toLowerCase();
    let id = imageParts.get(key);
    if (id === undefined) {
      id = Number(
        registerWorkbookImage(workbook, {
          buffer: bytes,
          extension: (target.split(".").pop() ?? "png").toLowerCase()
        } as never)
      );
      imageParts.set(key, id);
    }
    return id;
  };
  /** The image parts those drawings name: no longer preserved once nothing that is preserved names them. */
  const pictureMedia = new Set<string>();
  for (const [source, relationships] of relationshipsBySource) {
    /** The shape ids of this sheet's controls, whose bridge anchors a drawing may hold. */
    const controlIds = new Set<number>();
    for (const relationship of relationships) {
      if (relationship.type !== RelType.VmlDrawing) {
        continue;
      }
      const target = resolveRelationshipTarget(
        source,
        relationship.target,
        relationship.targetMode
      );
      const bytes = target === undefined ? undefined : findPart(entries, target);
      if (bytes === undefined || vmlCheckboxes.has(target!.toLowerCase())) {
        continue;
      }
      const parsed = await parseVmlDrawing(bytes, target!);
      // The notes' shapes, for their boxes: the comments part holds only their text.
      // `VmlDrawingModel` types `comments` as what the writer renders; parsed, each is the shape's own model.
      const noteShapes = (parsed?.comments ?? []) as unknown as readonly VmlNoteShape[];
      if (noteShapes.length > 0) {
        vmlNotes.set(target!.toLowerCase(), noteShapes);
      }
      const checkboxes = parsed?.formControls ?? [];
      const legacyControls = parsed?.legacyControls ?? [];
      if (checkboxes.length === 0 && legacyControls.length === 0) {
        continue;
      }
      vmlCheckboxes.set(target!.toLowerCase(), checkboxes);
      vmlLegacyControls.set(target!.toLowerCase(), legacyControls);
      regeneratedVml.add(target!.toLowerCase());
      for (const control of [...checkboxes, ...legacyControls]) {
        controlIds.add(control.shapeId);
      }
      // The other controls' properties are written again with them. An XLSB names no ctrlProp part from
      // any record, so each is matched to the shape whose own `<x:ClientData>` it agrees with — see
      // `pairCtrlProps`, which also says what the format does and does not carry. A part no shape agrees
      // with describes nothing on the sheet and is not kept.
      const ctrlProps: { xml: string; attributes: Record<string, string> }[] = [];
      for (const ctrlProp of relationships) {
        const ctrlPropTarget =
          ctrlProp.type === RelType.CtrlProp
            ? resolveRelationshipTarget(source, ctrlProp.target, ctrlProp.targetMode)
            : undefined;
        if (ctrlPropTarget === undefined) {
          continue;
        }
        regeneratedVml.add(ctrlPropTarget.toLowerCase());
        const ctrlPropBytes = findPart(entries, ctrlPropTarget);
        const attributes =
          ctrlPropBytes === undefined
            ? undefined
            : (await parseCtrlProp(ctrlPropBytes, ctrlPropTarget))?.attributes;
        if (attributes !== undefined) {
          ctrlProps.push({ xml: new TextDecoder().decode(ctrlPropBytes), attributes });
        }
      }
      pairCtrlProps(legacyControls, ctrlProps);
    }
    // **The sheet's DrawingML part is read into the model when the model can carry all of it** — when
    // every anchor is a picture, or the hidden bridge anchor of one of the sheet's controls. Both writers
    // build those again (pictures from the sheet's images, bridges from its controls), so preserving the
    // part as well would leave the sheet unable to take a drawing of its own, keep the bridge of a control
    // since removed, and hide its pictures from `Image.list`. A drawing with anything else in it — a chart,
    // a shape, a group — stays preserved, byte for byte.
    for (const drawingRel of relationships) {
      const drawingTarget =
        drawingRel.type === RelType.Drawing
          ? resolveRelationshipTarget(source, drawingRel.target, drawingRel.targetMode)
          : undefined;
      const drawingBytes =
        drawingTarget === undefined ? undefined : findPart(entries, drawingTarget);
      if (drawingBytes === undefined) {
        continue;
      }
      const xml = partText(drawingBytes);
      const kind = classifyDrawing(xml, controlIds, id =>
        pictureTarget(drawingTarget!, relationshipsBySource.get(drawingTarget!) ?? [], id, entries)
      );
      if (kind === undefined) {
        continue;
      }
      regeneratedVml.add(drawingTarget!.toLowerCase());
      regeneratedVml.add(relationshipsPartOf(drawingTarget!).toLowerCase());
      const key = `${source.toLowerCase()}#${drawingRel.id}`;
      bridgeOnlyDrawings.add(key);
      if (kind === "pictures") {
        pictureDrawings.set(key, { path: drawingTarget!, xml });
        for (const imageRel of relationshipsBySource.get(drawingTarget!) ?? []) {
          const imageTarget =
            imageRel.type === RelType.Image
              ? resolveRelationshipTarget(drawingTarget!, imageRel.target, imageRel.targetMode)
              : undefined;
          if (imageTarget !== undefined) {
            pictureMedia.add(imageTarget.toLowerCase());
          }
        }
      }
    }
    if (!relationships.some(relationship => relationship.type === RelType.Comments)) {
      continue;
    }
    for (const relationship of relationships) {
      if (relationship.type !== RelType.VmlDrawing) {
        continue;
      }
      const target = resolveRelationshipTarget(
        source,
        relationship.target,
        relationship.targetMode
      );
      if (target !== undefined) {
        regeneratedVml.add(target.toLowerCase());
      }
    }
  }
  // An image the model now carries is written by the writer under a name of its own; preserving the part
  // as well would keep a second copy, and hold the name the writer would otherwise give it back. One
  // that a preserved part also names — a chart's picture fill, say — stays preserved for that part.
  for (const [source, relationships] of relationshipsBySource) {
    if (regeneratedVml.has(source.toLowerCase())) {
      continue;
    }
    for (const relationship of relationships) {
      const target = resolveRelationshipTarget(
        source,
        relationship.target,
        relationship.targetMode
      );
      if (target !== undefined) {
        pictureMedia.delete(target.toLowerCase());
      }
    }
  }
  for (const target of pictureMedia) {
    regeneratedVml.add(target);
  }
  // Tables, read ahead of the sheets. A `PtgList` in *any* sheet's formula names a table by its `idList`,
  // and resolving it back to a name and a column needs the table definitions — which live in their own
  // parts, reached from the sheets. So they are collected first rather than as each sheet is walked,
  // because a formula on sheet 1 may reference a table on sheet 3.
  const readTableParts = new Set<string>();
  const tableContext = new Map<string, { id: number; columns: readonly string[]; sheet: string }>();
  for (const [index] of sheets.entries()) {
    const sheetPath = sheetParts[index]?.path ?? `xl/worksheets/sheet${index + 1}.bin`;
    for (const relationship of relationshipsBySource.get(sheetPath) ?? []) {
      if (relationship.type !== RelType.Table) {
        continue;
      }
      const target = resolveRelationshipTarget(
        sheetPath,
        relationship.target,
        relationship.targetMode
      );
      const bytes = target === undefined ? undefined : findPart(entries, target);
      const table =
        bytes === undefined
          ? undefined
          : readTablePart(bytes, target!, iterateInterpretableRecords, id => recordSpec(id)?.name);
      if (table !== undefined) {
        // Modelled, so both writers author it again: preserving the original as well left a second table part
        // behind — a `.bin` one inside an XLSX conversion, beside the `table1.xml` written from the model.
        readTableParts.add(target!.toLowerCase());
        // Under the name the workbook stores it as (`_T2` for a file's `T2`), so a `PtgList` decodes to a reference
        // naming the table the workbook holds.
        tableContext.set(sanitizeTableName(table.name), {
          id: table.id,
          columns: table.columns.map(column => column.name),
          // The sheet the table is on — what a `PtgList`'s `ixti` names. Unused on the read side, where
          // `listIndex` locates the table on its own, but the context is shared with the writer and a
          // read-modify-write re-encodes these formulas.
          sheet: sheets[index]?.name ?? `Sheet${index + 1}`
        });
      }
    }
  }

  const opaque = collectOpaqueParts({
    unknownEntries: opaqueCandidates(
      entries,
      interpretedPaths(sheetParts, entries, new Set([...regeneratedVml, ...readTableParts]))
    ),
    contentTypeOverrides: contentTypes.overrides,
    relationshipsBySource
  });
  workbook._opaqueParts = [...opaque.parts];
  workbook._opaqueDrops = [...opaque.drops];
  // Relationships declared by a *worksheet* rather than by the workbook. `picture.xlsb` reaches its
  // drawings this way, and without distributing them the drawing survives the round trip with
  // nothing pointing at it — a dangling part, which is one of the things Excel offers to repair.
  const inboundBySource = groupOpaqueRelationshipsBySource(opaque.parts);
  // Kept so a preserved part that relied on a `Default` for its extension keeps its type.
  workbook._opaqueContentTypeDefaults = contentTypes.defaults;

  // `for…of` rather than `forEach`, because the header/footer VML has to be parsed and the xform's
  // parser is async. A `forEach` callback cannot await, so the images were written and never read.
  for (const [index, sheet] of sheets.entries()) {
    const name = sheet.name;
    // The relationship first; the positional guess only when the file gives no usable one, which
    // keeps a package with a missing or malformed rels file readable.
    const resolved = sheetParts[index];
    const path = resolved?.path ?? `xl/worksheets/sheet${index + 1}.bin`;
    const part = findPart(entries, path);
    const worksheet = addWorksheet(workbook, name, { state: sheet.state });
    const owner = { id: worksheet.id, name };
    // Attached to the sheet rather than to its position, so it travels with the sheet.
    const sheetRelationships =
      resolved === undefined ? undefined : inboundBySource.get(resolved.path);
    if (sheetRelationships !== undefined && sheetRelationships.length > 0) {
      worksheet._opaqueRels = [...sheetRelationships];
    }
    if (resolved?.isChartsheet === true) {
      // Kept as an empty sheet so nothing after it shifts, and reported because the sheet the caller
      // gets back is not the sheet the file holds.
      //
      // **Why this is a placeholder and not a `ChartsheetModel`, having been weighed.** `readChartsheetPart` exists and
      // would give the zoom, the selection and the drawing relationship. What it cannot give is the chart, because this
      // reader does not model charts at all: `chartEntries` comes back empty for every XLSB, and the chart, its
      // drawing, its style and colour parts are preserved as opaque bytes. A `ChartsheetModel` names its chart through
      // `chartNumber`/`chartExNumber`, indices into that empty collection — so a real chartsheet here needs either a
      // chart reader for BIFF12 packages, or a new model form for "a chartsheet backed by an opaque drawing".
      //
      // What the placeholder costs, measured on `cal-any_sheets.xlsb`, is bounded: an XLSB→XLSB round trip keeps the
      // chartsheet exactly (the package is byte-identical when unmodified, and the bundle points at the preserved part
      // when it is not), while an XLSB→XLSX conversion turns the tab into an empty worksheet and reports it. The chart,
      // drawing, style and colour parts still travel — they are container-neutral — so the chart data is not destroyed;
      // it is unreferenced. The one part that must *not* travel is the `.bin` sheet itself, which
      // `isForeignContainerPart` drops with its own reason.
      //
      // A caller editing this placeholder is the sharp edge: it is an ordinary worksheet on the public surface, and the
      // XLSB writer skips it, so cells written into it are discarded. That is the strongest argument for doing the
      // larger piece of work, and it is why this comment records the decision rather than only the mechanism.
      // Reported, not dropped: the chartsheet's part is preserved and written back (below), and an XLSX write
      // reports the `.bin` sheet it cannot carry itself.
      reportKept(losses, `${name}: chartsheet read as an empty worksheet`);
      // Marked so the writer does not give the placeholder a part of its own. The chartsheet's real part is preserved
      // and reachable; without this, writing the workbook back emitted both and left one declared sheet with two
      // relationship targets — see `WorksheetData._chartsheetPlaceholder`.
      worksheet._chartsheetPlaceholder = resolved.path;
    }
    if (!part) {
      // The workbook declares a sheet whose part is not in the package. The empty sheet keeps the
      // sheet list matching what the workbook says, which is the right repair — but it is a repair,
      // and a whole worksheet's worth of content is missing. Reported so strict mode can refuse: a
      // structural loss this large reaching the caller unremarked, while a single undecodable cell
      // did not, was the wrong way round.
      dropFromSheet(losses, owner, `${name}: worksheet part is missing from the package`);
    }
    if (!part || resolved?.isChartsheet === true) {
      // A sheet declared in the workbook with no part is a broken package, which the validator
      // reports. Here it becomes an empty sheet rather than a missing one, so the sheet list
      // still matches what the workbook declares.
      //
      // A chartsheet is deliberately the same outcome: it holds a chart, not a cell grid, and
      // reading its records as though they were rows would invent cells that do not exist. The
      // sheet keeps its name and position so nothing after it shifts.
      // `continue`, not `return`: this is a loop now, and returning would end the whole read.
      continue;
    }

    const read = readWorksheetPart(
      part,
      path,
      sharedStrings,
      // `externSheets` is what a 3D reference's `ixti` indexes; without it every cross-sheet
      // reference in this workbook silently resolves to the wrong sheet.
      { ...workbookFormulaContext, sheetIndex: index, tables: tableContext },
      styles,
      // The formatting runs read off the shared-string table, so a cell pointing at a styled entry can be
      // given its `richText` back. Read once for the workbook and handed to every sheet.
      readStrings.runs,
      options.blankCells === "collapse",
      options.formulas === "cached" ? "cached" : "preserve",
      // The same epoch the cells are read against, so a date bound and the cells it constrains agree.
      date1904,
      dynamicArrayCellMetadata,
      sheetLimits(options)
    );
    // **`"error"` is enforced per sheet, as soon as that sheet is read.** Checking the accumulated diagnostics at the
    // end would work, but it would first build the whole workbook the caller has just said they do not want, and the
    // sheet name is in hand here — the aggregate list would have to be re-split to name it.
    if (options.formulas === "error" && read.undecodedFormulas.length > 0) {
      throw new XlsbFormulaDecodeError(name, read.undecodedFormulas, source);
    }
    for (const [record, count] of read.unreadRecords) {
      unreadRecords.set(record, (unreadRecords.get(record) ?? 0) + count);
    }
    for (const [id, count] of read.unknownRecords) {
      unknownRecords.set(id, (unknownRecords.get(id) ?? 0) + count);
    }
    // Appended, not spread: these grow with the sheet's cells — see `appendAll`.
    appendAll(
      undecodedFormulas,
      read.undecodedFormulas.map(address => `${name}!${address}`)
    );
    appendAll(
      cachedOnlyFormulas,
      read.cachedOnlyFormulas.map(address => `${name}!${address}`)
    );
    for (const address of read.undecodedFormulas) {
      dropFromSheet(losses, owner, `${name}!${address}: formula expression`);
    }
    for (const address of read.errorCells) {
      dropFromSheet(losses, owner, `${name}!${address}: error value`);
    }
    for (const entry of read.unreadConditionalFormats) {
      dropFromSheet(losses, owner, `${name}!${entry} (conditional formatting rule)`);
    }
    // Counted rather than listed: a sheet whose every cell uses an unimplemented record would
    // otherwise produce one line per cell and bury the rest of the report.
    for (const [record, count] of read.unreadRecords) {
      dropFromSheet(losses, owner, `${name}: ${count} cell(s) in ${record}`);
    }

    // The drawing reference the sheet already carried. Kept on the worksheet so it travels with the
    // sheet rather than with its position, exactly as `opaqueRels` does — and so a rewrite reproduces
    // the one part of a picture that is binary. Without it the drawing XML and the media both survived
    // and the sheet pointed at neither, which is a workbook whose images have silently vanished.
    if (
      read.drawingRelationshipId !== undefined &&
      !bridgeOnlyDrawings.has(`${path.toLowerCase()}#${read.drawingRelationshipId}`)
    ) {
      worksheet._xlsbDrawingRelationshipId = read.drawingRelationshipId;
    }
    // A drawing of pictures, read the way the XLSX reader reads one — so `Image.list`, `Image.remove`
    // and the sheet model see them, and the writer draws them again.
    const pictures =
      read.drawingRelationshipId === undefined
        ? undefined
        : pictureDrawings.get(`${path.toLowerCase()}#${read.drawingRelationshipId}`);
    if (pictures !== undefined) {
      await readDrawingPictures(
        workbook,
        worksheet,
        pictures,
        relationshipsBySource.get(pictures.path) ?? [],
        entries,
        workbookImageOf
      );
    }

    // Row and column formatting go on **before** the cells, and the order is the whole point:
    // `Row.setStyle` propagates to every cell in the row, so applying it afterwards overwrites the
    // format each cell declared for itself. That inverts the format's own rule — a cell's
    // `iStyleRef` is what wins over the row's `ixfe` — and the symptom is subtle: a rotated cell in
    // a styled header row comes back with the header's alignment and no rotation.
    //
    // Applied per column rather than through `setColumns`, which takes a *positional* array:
    // handing it `{ min: 4, max: 4 }` sets the fourth entry's width on the second column. A
    // `BrtColInfo` describes an inclusive range, so each column in it is set on its own.
    //
    // Where two records cover a column, the later one describes it, as Excel applies them (see `resolveColumnRanges`)
    // — applied in turn, an earlier record's `hidden` survived a later one that left it clear.
    for (const column of resolveColumnRanges(read.columns)) {
      for (let index = column.min; index <= column.max; index++) {
        setColumnWidth(worksheet, index, column.widthCharacters);
        const style = styleWithNumberFormatId(styles, column.styleIndex);
        if (Object.keys(style).length > 0) {
          setColumnFormatAsRead(worksheet as WorksheetData, index, style);
        }
        // Hidden, grouped, collapsed and best-fit, plus whether the width was the author's. Only the width
        // and the style used to come back, so a hidden column returned as an ordinary one — and the next
        // write then had nothing to write, which is how "hidden column" stayed on the loss list while the
        // record's own field had room for it all along.
        const target = worksheetColumn(worksheet, index) as unknown as Record<string, unknown>;
        // Only a clear `fUserSet` says anything: this writer, like Excel, sets it on every record it writes.
        if (column.customWidth === false) {
          target.customWidth = false;
        }
        if (column.hidden === true) {
          target.hidden = true;
        }
        if (column.bestFit === true) {
          target.bestFit = true;
        }
        if (column.outlineLevel !== undefined) {
          target.outlineLevel = column.outlineLevel;
        }
        if (column.collapsed === true) {
          target.collapsed = true;
        }
      }
    }
    for (const [row, index] of read.rowStyles) {
      const style = styleWithNumberFormatId(styles, index);
      if (Object.keys(style).length > 0) {
        setRowFormatAsRead(worksheet as WorksheetData, row, style);
      }
    }

    // **Which masters are array masters, before any follower is applied.** A follower's own record says only
    // "the formula lives at this address"; whether that address holds a `BrtArrFmla` or a `BrtShrFmla` decides
    // what the follower *is*, and the two are not the same thing in the model.
    //
    // A shared follower is a cell with its own formula, spelled as a reference to the master — which is what the
    // XLSX reader produces for the same cell. A cell inside a multi-cell array formula is not: XLSX gives it a
    // value and no formula, because it is one cell of one formula rather than a formula of its own. Treating
    // them alike made an XLSB read back with six formulas the XLSX did not have.
    //
    // Nothing is lost by dropping them: the master carries `shareType: "array"` and the `ref` its range covers,
    // and the writer regenerates every covered cell from exactly that.
    const arrayMasters = new Set(
      read.cells
        .filter(cell => cell.shareType === "array")
        .map(cell => `${cell.row}:${cell.column}`)
    );

    // Comments. The sheet's `BrtLegacyDrawing` names the VML, not the comments part — that one is reached
    // implicitly, exactly as `poi-comments.xlsb` does it: its `rId3` targets `../comments1.bin` and no
    // record refers to it. So the part is found through the relationship *type* rather than through an id
    // some record supplied. Read before the cells are applied and attached after them, with the hyperlinks.
    const commentsRel = (relationshipsBySource.get(path) ?? []).find(
      relationship => relationship.type === RelType.Comments
    );
    const commentsTarget =
      commentsRel === undefined
        ? undefined
        : resolveRelationshipTarget(path, commentsRel.target, commentsRel.targetMode);
    const commentsPart =
      commentsTarget === undefined ? undefined : findPart(entries, commentsTarget);
    const comments =
      commentsPart === undefined
        ? []
        : [
            ...readCommentsPart(
              commentsPart,
              commentsTarget!,
              iterateInterpretableRecords,
              id => recordSpec(id)?.name
            )
          ];

    // **A styled blank a comment or a hyperlink lands on is not a blank**, and is given its cell back before the
    // cells are applied — the same cell `"keep"` reads, style and all. The annotations are separate records and a
    // separate part, so the collapse could not see them when it was made.
    //
    // Attaching them later would be correct too — `getCell` settles the row (`settleStyledBlankRow`) — but it gives
    // the whole row back. Taking just the annotated cells is what the XLSX reader does (`restoreAnnotatedBlanks`), which
    // has no worksheet to settle yet, and a workbook must read to the same sheet from either container.
    // The destination of each hyperlink, resolved once: the cells are given back for a link that will be attached, and
    // only those — a link with no destination is reported as lost below and lands on nothing.
    const linkTargets = new Map(
      (relationshipsBySource.get(path) ?? []).map(relationship => [
        relationship.id,
        relationship.target
      ])
    );
    const hyperlinkTargets = read.hyperlinks.map(link => hyperlinkTarget(link, linkTargets));
    const annotated: { row: number; column: number }[] = [];
    const blanks = read.styledBlanks;
    if (blanks.length > 0) {
      for (const comment of comments) {
        const { r, c } = decodeCell(comment.ref);
        annotated.push({ row: r, column: c });
      }
      // **Only the cells a link and a rectangle share.** A hyperlink names a range, and expanding all of it — a whole
      // column, or everything inside the box around two distant rectangles — cost a cell for every address it spans,
      // with nothing collapsed under most of them. Walking every rectangle per link instead cost links × rectangles,
      // which a hyperlink per row over a banded region makes quadratic; the grid finds the rows a link crosses by
      // binary search, so this costs the bands crossed and the cells that are given back — those `"keep"` holds.
      const grid = StyledBlankGrid.from(blanks.map(range => ({ ...range, style: {} })));
      read.hyperlinks.forEach((link, index) => {
        if (hyperlinkTargets[index] !== undefined) {
          grid.forEachCellIn(link.ref, (row, column) => annotated.push({ row, column }));
        }
      });
    }
    const { ranges: styledBlanks, taken } = takeStyledBlanks(blanks, annotated);
    // As the sheet reader builds a `BrtCellBlank` it keeps.
    const restored: ReadCell[] = taken.map(({ cell, range }) => {
      const numberFormat = styles?.numberFormats[range.styleIndex];
      return {
        row: cell.row,
        column: cell.column,
        value: null,
        styleIndex: range.styleIndex,
        ...(numberFormat === undefined ? {} : { numberFormat })
      };
    });
    for (const cell of restored.length === 0 ? read.cells : [...read.cells, ...restored]) {
      applyCell(worksheet, cell, name, sharedFormulaCells, date1904, styles, arrayMasters);
    }

    // Sparklines. Assigned onto the sheet so the next write emits them again: the records were written
    // correctly, came back absent from the model, and were deleted by the second write with the loss report
    // saying nothing — the writer was handed a model that genuinely had none. This was the last entry in
    // `read-write-symmetry.test.ts`'s `LOSES_ON_READ`.
    // **The collapsed blanks, with their style resolved once per rectangle.**
    //
    // Assigned onto the sheet the way sparklines are, so the next write emits the same records and the collapse
    // costs nothing in fidelity. The style is assembled here rather than carried as an index because the writer
    // works in style objects — and doing it per rectangle rather than per cell is the whole saving: one object for
    // a formatted column instead of one per row.
    setStyledBlankRanges(
      worksheet,
      styledBlanks.map(range => ({
        firstRow: range.firstRow,
        lastRow: range.lastRow,
        firstColumn: range.firstColumn,
        lastColumn: range.lastColumn,
        style: styleWithNumberFormatId(styles, range.styleIndex)
      }))
    );
    // The cached values of each dynamic array's stored spill are its own, not data blocking it — as a loaded sheet's.
    markStoredSpills(worksheet);

    if (read.sparklineGroups.length > 0) {
      // Assigned onto the sheet so the next write emits them again. This is `_sparklineGroups`, the field
      // `Worksheet.getModel` reads — the public `sparklineGroups` name is a *model* field, and setting it on a
      // live sheet creates a property nothing looks at.
      (worksheet as unknown as { _sparklineGroups: unknown[] })._sparklineGroups = [
        ...read.sparklineGroups
      ];
    }

    // Conditional formatting. Assigned onto the sheet the way the XLSX reader does, so a caller cannot tell
    // which container the workbook came from — and so the next write emits them again. Without this the
    // records were written once, came back absent from the model, and were deleted by the second write with
    // the loss report saying nothing, because the writer was handed a model that genuinely had none.
    if (read.conditionalFormattings !== undefined && read.conditionalFormattings.length > 0) {
      (worksheet as unknown as { conditionalFormattings?: unknown[] }).conditionalFormattings =
        read.conditionalFormattings.map(block => ({
          ...block,
          // `dxfId` resolved to the style it names, and dropped afterwards: the model's rule holds a `style`,
          // and leaving the index behind would be a field nothing reads pointing into a table that is rebuilt
          // from scratch on the next write.
          //
          // A rule from the `x14` extension holds its format itself (`inlineDxf`), which wins over the styles part's
          // copy of it.
          rules: block.rules.map(rule => {
            const { dxfId, inlineDxf, ...rest } = rule as {
              dxfId?: number;
              inlineDxf?: Uint8Array;
            };
            const style =
              inlineDxf !== undefined && styles?.formatById !== undefined
                ? readDxf(inlineDxf, styles.formatById).style
                : dxfId === undefined
                  ? undefined
                  : styles?.dxfs[dxfId];
            return style === undefined ? rest : { ...rest, style };
          })
        }));
    }

    // Data validations. The model keys them by address, so a record covering a range expands back to one
    // entry per range reference — the same shape the XLSX reader produces, so a caller cannot tell which
    // container the workbook came out of.
    if (read.validations.length > 0) {
      // Through `dataValidationAdd` rather than by assigning the map: the handle holds a
      // `DataValidationsData` wrapper, not a bare record, and the setter owns the key convention that
      // distinguishes a range (`range:A1:B2`) from a single address. Writing the record directly put a
      // plain object where the wrapper belonged, and the validations vanished on the next `getModel`,
      // which reads `.model` off it.
      //
      // The record's formulae are relative to the top-left of all its ranges, and each entry is relative to its own,
      // so a relative reference is slid to every range it is stored under — see `@excel/utils/validation-anchor`.
      for (const validation of read.validations) {
        const anchor = validationAnchor(validation.ranges);
        for (const reference of validation.ranges) {
          const corner = validationAnchor([reference]);
          const rule =
            anchor === undefined || corner === undefined
              ? validation.rule
              : (slideValidation(validation.rule, anchor, corner) ?? validation.rule);
          dataValidationAdd(worksheet.dataValidations, reference, rule);
        }
      }
    }

    // Panes and page breaks, both applied through the worksheet model rather than a setter, because
    // neither has one: a view is a whole object the sheet replaces, and the break arrays are read
    // straight off it.
    //
    // The pane and the view settings live in the *same* model view, so they are merged rather than
    // assigned in turn — writing the pane and then the settings replaced the array and lost the pane.
    if (read.pane !== undefined) {
      const pane = read.pane;
      worksheet.views = [
        {
          // The first view's settings, because the pane belongs to it. Later views are added below.
          ...(read.viewSettings[0] ?? {}),
          state: pane.frozen ? "frozen" : "split",
          // Crossed on purpose — see `xlsb/pane.ts`. The record counts rows first; the model calls that
          // `ySplit`.
          xSplit: pane.columns,
          ySplit: pane.rows,
          topLeftCell: `${encodeCol(pane.leftColumn)}${pane.topRow + 1}`,
          activePane: pane.activePane
        } as never
      ];
    } else if (read.viewSettings.some(view => Object.keys(view).length > 0)) {
      // No pane, but the sheet still departs from the default view in some way.
      worksheet.views = read.viewSettings.map(view => ({ state: "normal", ...view })) as never;
    }
    // Views beyond the first, which carry no pane. Appended rather than replacing, so a frozen sheet's
    // pane survives alongside them.
    // The first entry is the one set above, or — when neither branch set one, because the first view departs from
    // nothing — the first view itself. Reading `views[0]` off the sheet's empty default put a hole in the list, and
    // the writer threw a raw `TypeError` on it.
    if (read.viewSettings.length > 1) {
      worksheet.views = [
        worksheet.views?.[0] ?? { state: "normal", ...read.viewSettings[0] },
        ...read.viewSettings.slice(1).map(view => ({ state: "normal", ...view }))
      ] as never;
    }
    if (read.rowBreaks.length > 0) {
      worksheet.rowBreaks = [...read.rowBreaks] as never;
    }
    if (read.columnBreaks.length > 0) {
      worksheet.colBreaks = [...read.columnBreaks] as never;
    }

    if (read.sheetProtectionSettings !== undefined) {
      worksheet.sheetProtection = read.sheetProtectionSettings as never;
    }

    // Threaded comments. The part is XML in both containers — there is no BIFF12 form — so this is the
    // XLSX parser applied to a part found through the relationship type, not a translation.
    const threadedRel = (relationshipsBySource.get(path) ?? []).find(
      entry => entry.type === RelType.ThreadedComments
    );
    if (threadedRel !== undefined) {
      const target = resolveRelationshipTarget(path, threadedRel.target, threadedRel.targetMode);
      const bytes = target === undefined ? undefined : findPart(entries, target);
      if (bytes !== undefined) {
        const parsed = parseThreadedComments(partText(bytes));
        if (parsed.length > 0) {
          worksheet.threadedComments = parsed as never;
        }
      }
    }

    // Header, footer and watermark pictures. `BrtLegacyDrawingHF` names the VML, the VML names the images
    // through its *own* relationships, and the geometry — which corner, how big — is in the VML shapes.
    // So all three have to be read together; the record alone says only that they exist.
    if (read.headerFooterRelationshipId !== undefined) {
      const relationship = (relationshipsBySource.get(path) ?? []).find(
        entry => entry.id === read.headerFooterRelationshipId
      );
      const vmlTarget =
        relationship === undefined
          ? undefined
          : resolveRelationshipTarget(path, relationship.target, relationship.targetMode);
      const vmlBytes = vmlTarget === undefined ? undefined : findPart(entries, vmlTarget);
      if (vmlBytes !== undefined) {
        const shapes = await parseVmlDrawing(vmlBytes, vmlTarget!);
        const byRelId = new Map(
          (relationshipsBySource.get(vmlTarget!) ?? []).map(entry => [entry.id, entry])
        );
        for (const shape of shapes?.headerImages ?? []) {
          const imageRel = byRelId.get(String(shape.imageRelId));
          const imageTarget =
            imageRel === undefined
              ? undefined
              : resolveRelationshipTarget(vmlTarget!, imageRel.target, imageRel.targetMode);
          const imageBytes = imageTarget === undefined ? undefined : findPart(entries, imageTarget);
          if (imageBytes === undefined) {
            dropFromSheet(
              losses,
              owner,
              `${name}: header image, whose part the package does not contain`
            );
            continue;
          }
          const section = parseHeaderImageShapeName(shape.position);
          if (section === undefined) {
            dropFromSheet(
              losses,
              owner,
              `${name}: header image in a section named ${shape.position}`
            );
            continue;
          }
          const imageId = workbookImageOf(imageTarget!, imageBytes);
          // Taken as the file holds it, beside the header and footer text that already names it with `&G`.
          worksheet._media.push(
            imageCreate(worksheet as never, {
              type: "headerImage",
              imageId: String(imageId),
              position: section.section,
              ...(section.pages === "odd" ? {} : { applyTo: section.pages }),
              ...(shape.width === undefined ? {} : { headerWidth: shape.width }),
              ...(shape.height === undefined ? {} : { headerHeight: shape.height }),
              // The shape as read, so the picture keeps its title, washout and crop — see `vmlShape`.
              ...(shape.shape === undefined ? {} : { vmlShape: shape.shape })
            })
          );
        }
      }
    }

    // A background image. `BrtBkHim` names the relationship; the medium behind it has already been read
    // as an opaque part, so the workbook-level image has to be registered and the sheet pointed at it.
    if (read.backgroundRelationshipId !== undefined) {
      const relationship = (relationshipsBySource.get(path) ?? []).find(
        entry => entry.id === read.backgroundRelationshipId
      );
      const target =
        relationship === undefined
          ? undefined
          : resolveRelationshipTarget(path, relationship.target, relationship.targetMode);
      const bytes = target === undefined ? undefined : findPart(entries, target);
      if (bytes !== undefined) {
        addBackgroundImage(worksheet, workbookImageOf(target!, bytes) as never);
      } else {
        dropFromSheet(
          losses,
          owner,
          `${name}: background image, whose part the package does not contain`
        );
      }
    }

    if (read.autoFilter !== undefined) {
      worksheet.autoFilter = read.autoFilter as never;
      // The criteria, rebuilt into the same raw-XML field the XLSX reader fills. Assigning it here means a
      // workbook read from XLSB and written to XLSX carries its criteria through the path that already
      // works, and that a second XLSB write emits the records again instead of dropping them.
      if (read.autoFilterCriteriaXml !== undefined) {
        (worksheet as unknown as { _autoFilterCriteria?: unknown })._autoFilterCriteria = {
          ref: read.autoFilter,
          xml: read.autoFilterCriteriaXml
        };
      }
    }
    if (read.ignoredErrors.length > 0) {
      worksheet.ignoredErrors = [...read.ignoredErrors] as never;
    }

    // Tables, one part each, found through the relationship type — nothing in the worksheet's record
    // stream names them, so the relationship is the only link there is.
    const tableRels = (relationshipsBySource.get(path) ?? []).filter(
      relationship => relationship.type === RelType.Table
    );
    if (tableRels.length > 0) {
      const found: unknown[] = [];
      for (const relationship of tableRels) {
        const target = resolveRelationshipTarget(
          path,
          relationship.target,
          relationship.targetMode
        );
        const tablePart = target === undefined ? undefined : findPart(entries, target);
        if (tablePart === undefined) {
          continue;
        }
        const table = readTablePart(
          tablePart,
          target!,
          iterateInterpretableRecords,
          id => recordSpec(id)?.name,
          // A calculated column's formula is encoded like a cell formula on this sheet, and names its own table.
          (rgce, extra) => {
            const text = formulaText(
              rgce,
              { ...workbookFormulaContext, sheetIndex: index, tables: tableContext },
              target!,
              extra
            );
            // A `PtgExp` has no place in a table part; one is not a formula this column can carry.
            return typeof text === "string" ? text : undefined;
          }
        );
        if (table !== undefined) {
          // `id` is the workbook-unique `idList`, reassigned on the next write, so it does not travel
          // into the model — a model carrying it would let two workbooks merged by a caller collide.
          const { id: _id, ...rest } = table;
          // A table's *data* lives in the worksheet's own cells rather than in the table part, which
          // MS-XLSB 2.1.7.51 states directly — and those cells were applied above. So the model carries no
          // rows and names its extent as `tableRef`, which is how `createTable` knows a table read back:
          // its height is counted from the extent and its body left as the sheet holds it. Reading the rows
          // off the cells instead created a cell for every position of the range, so a table over
          // `A1:XFD1048576` ran the process out of memory (GHSA-cj5w-9m2v-wpvf).
          found.push({
            ...rest,
            // A column's data format index resolved to the style it names and dropped, as a conditional format's is.
            columns: rest.columns.map(column => {
              const { dataDxfId, ...model } = column as ReadTableColumn;
              const style = dataDxfId === undefined ? undefined : styles?.dxfs[dataDxfId];
              return style === undefined ? model : { ...model, style };
            }),
            tableRef: rest.ref,
            rows: []
          });
        }
      }
      // Through `createTable` and `tableSetModel`, keyed by name — the handle holds a
      // `Record<name, TableData>`, not the model's array, and the name also has to be registered with
      // the workbook so a second table cannot take it. Assigning the array put an array where a record
      // belonged and `setModel` then threw reading `.name` off an index.
      for (const model of found as TableModel[]) {
        // `ref` is the full range here — the XLSB reader has no separate `tableRef`.
        adoptLoadedTotals(worksheet, model, model.tableRef ?? model.ref);
        const handle = createTable(worksheet, model);
        tableSetModel(handle, model);
        // Registered under the name it is stored as, with the workbook too, so a second table cannot take it.
        const stored = tableName(handle);
        (worksheet.tables as Record<string, unknown>)[stored] = handle;
        workbook._tableNames.add(excelNameKey(stored));
      }
    }

    // Legacy checkboxes, read from the VML parsed above. An XLSB has no `<controls>` element and therefore
    // nothing tying a ctrlProp part to its shape, so the VML — which carries the state, link, caption and
    // anchor itself — is the whole source; the XLSX reader refines it from the other two where they exist.
    for (const relationship of relationshipsBySource.get(path) ?? []) {
      if (relationship.type !== RelType.VmlDrawing) {
        continue;
      }
      const target = resolveRelationshipTarget(path, relationship.target, relationship.targetMode);
      for (const checkbox of vmlCheckboxes.get(target?.toLowerCase() ?? "") ?? []) {
        worksheet.formControls.push(formCheckboxFromModel(worksheet, checkbox));
      }
      const legacyControls = vmlLegacyControls.get(target?.toLowerCase() ?? "") ?? [];
      if (legacyControls.length > 0) {
        appendAll((worksheet._legacyControls ??= []), legacyControls);
      }
    }

    // Each note's shape, by its cell, from the sheet's VML — what the XLSX reader joins to its notes too.
    const noteShapes = new Map<string, VmlNoteShape>();
    for (const relationship of relationshipsBySource.get(path) ?? []) {
      if (relationship.type !== RelType.VmlDrawing) {
        continue;
      }
      const target = resolveRelationshipTarget(path, relationship.target, relationship.targetMode);
      for (const shape of vmlNotes.get(target?.toLowerCase() ?? "") ?? []) {
        if (typeof shape.row === "number" && typeof shape.col === "number") {
          noteShapes.set(`${shape.row - 1}:${shape.col - 1}`, shape);
        }
      }
    }
    // Measured over the sheet as read: its row heights and default sizes are applied to the worksheet only below.
    const notePixels =
      noteShapes.size === 0
        ? undefined
        : modelSheetPixels({
            cols: columnToModel(worksheet._columns) ?? [],
            rows: [...read.rowHeights].map(([number, height]) => ({ number, height })),
            properties: { ...worksheet.properties, ...read.formatInfo, ...read.sheetProperties }
          });
    for (const comment of comments) {
      // Through the cell rather than the model: a note is attached to a `CellData`, and the setter
      // owns the default margins, protection and `editAs` block that Excel expects alongside the
      // text. Assigning `comment` directly would produce a note Excel renders without a box.
      const cell = getCell(worksheet, comment.ref);
      const { r, c } = decodeCell(comment.ref);
      const shape = noteShapes.get(`${r}:${c}`);
      cellSetComment(
        cell,
        noteAsRead(
          shape === undefined
            ? { texts: [...comment.texts] }
            : withVmlNote({ texts: [...comment.texts] }, shape, { row: r, col: c }, notePixels!)
        )
      );
    }

    // Hyperlinks. `BrtHLink` names a relationship, not a URL: the destination is a
    // `TargetMode="External"` entry in the sheet's own `.rels`, so the record and the relationships have
    // to be resolved together. Applied after the cells, because a hyperlink upgrades a cell's value in
    // place and there has to be a value to upgrade.
    if (read.hyperlinks.length > 0) {
      for (const [index, link] of read.hyperlinks.entries()) {
        const target = hyperlinkTargets[index];
        if (target === undefined) {
          dropFromSheet(
            losses,
            owner,
            `${name}!${encodeCol(link.ref.firstColumn)}${link.ref.firstRow + 1}: ` +
              (link.relId === ""
                ? "hyperlink with no destination"
                : `hyperlink relationship ${link.relId}, which the sheet does not declare`)
          );
          continue;
        }
        // A link annotates a range and leaves the values under it alone. Attached through the rule every reader
        // shares: on a single text or formula cell the value carries it, otherwise the sheet holds it beside the
        // values — so a link over a number is not turned into text, and none is labelled with its own URL.
        attachHyperlink(worksheet, {
          ref: boundsRef({
            top: link.ref.firstRow + 1,
            left: link.ref.firstColumn + 1,
            bottom: link.ref.lastRow + 1,
            right: link.ref.lastColumn + 1
          }),
          ...target,
          ...(link.tooltip === "" ? {} : { tooltip: link.tooltip }),
          ...(link.display === "" ? {} : { display: link.display })
        });
      }
    }

    // After the row styles, which reset a row's height as a side effect of setting its format.
    for (const [row, height] of read.rowHeights) {
      setRowHeight(worksheet, row, height);
    }
    // Hidden, grouped and collapsed rows. `setHidden` exists on the row surface; `outlineLevel` and
    // `collapsed` are plain fields with no setter, so all three go through the row object rather than one
    // going one way and two the other.
    for (const [row, settings] of read.rowSettings) {
      const target = worksheetRow(worksheet, row) as unknown as Record<string, unknown>;
      if (settings.outlineLevel !== undefined) {
        target.outlineLevel = settings.outlineLevel;
      }
      if (settings.collapsed === true) {
        target.collapsed = true;
      }
      if (settings.hidden === true) {
        target.hidden = true;
      }
    }

    // Merged after the cells, because merging clears every covered cell but the master — doing
    // it first would erase values that were about to be written. And last of what the sheet holds, because a merge
    // holds every slot it covers, whether or not the file wrote a cell there: each is counted against `maxRows` /
    // `maxCols` with the rest of the sheet — see `core/read-holdings`.
    const holdings = startWorksheetHoldings(worksheet, options);
    for (const range of read.merges) {
      const { s, e } = decodeRange(range);
      holdCells(holdings, s.r + 1, s.c + 1, e.r + 1, e.c + 1);
      // As the XLSX reader merges: each covered cell keeps the format and any value the file gave it.
      mergeCellsAsRead(worksheet, range);
    }
    finishSheetHoldings(holdings);

    // Page setup and the sheet's own defaults. Merged into whatever the freshly-created worksheet
    // already holds rather than replacing it, so a field this reader does not carry keeps the
    // model's default instead of becoming undefined.
    if (read.pageSetup !== undefined || read.margins !== undefined) {
      worksheet.pageSetup = {
        ...worksheet.pageSetup,
        ...read.pageSetup,
        ...(read.margins === undefined ? {} : { margins: read.margins }),
        // `fitToWidth`/`fitToHeight` only mean anything with fit-to-page on, and the record
        // carries them unconditionally — so the flag is derived rather than read.
        ...(read.pageSetup?.fitToWidth !== undefined || read.pageSetup?.fitToHeight !== undefined
          ? { fitToPage: true }
          : {})
      };
    }
    if (read.headerFooter !== undefined) {
      worksheet.headerFooter = { ...worksheet.headerFooter, ...read.headerFooter };
    }
    if (read.formatInfo !== undefined || read.sheetProperties !== undefined) {
      worksheet.properties = {
        ...worksheet.properties,
        ...read.formatInfo,
        ...read.sheetProperties
      };
    }
    // A setting outside the format's vocabulary is read as absent and kept as read, so that writing the sheet back
    // neither refuses a value the caller never set nor loses one the file had; `unrecognizedValues` reports it.
    for (const entry of setAsideInvalidSheetSettings(name, worksheet)) {
      dropFromSheet(losses, owner, entry);
    }
    while (sharedFormulaSheets.length < sharedFormulaCells.length) {
      sharedFormulaSheets.push(owner);
    }
  }

  // Print areas and print titles, now that the sheets exist. They arrived as `_xlnm.*` defined names
  // and `localSheetId` indexes the sheet order — the same order the writer numbered them in.
  const readSheets = getWorksheets(workbook);
  for (const named of printNames) {
    const worksheet = readSheets[named.localSheetId ?? -1];
    if (worksheet === undefined) {
      dropFromWorkbook(losses, `${named.name}: names a sheet the workbook does not have`);
      continue;
    }
    const setup = (worksheet.pageSetup ?? {}) as PrintSetup;
    applyPrintName(setup, named.name, named.ranges);
    worksheet.pageSetup = setup as never;
  }

  sharedFormulaCells.forEach((address, index) => {
    dropFromSheet(losses, sharedFormulaSheets[index]!, `${address}: shared formula`);
  });
  // What every later write reports again — see `WorkbookCore._droppedWhenRead`.
  workbook._droppedWhenRead = losses.dropped;
  return {
    unreadRecords,
    unknownRecords,
    undecodedFormulas,
    cachedOnlyFormulas,
    sharedFormulaCells,
    lost
  };
}

function applyCell(
  worksheet: Worksheet,
  cell: ReadCell,
  sheetName: string,
  sharedFormulaCells: string[],
  date1904: boolean,
  styles: StyleTable | undefined,
  /** Cells holding a `BrtArrFmla`, keyed `row:column` — see the call site. */
  arrayMasters: ReadonlySet<string> = new Set()
): void {
  const address = `${encodeCol(cell.column)}${cell.row + 1}`;

  if (
    cell.sharedFormulaOrigin !== undefined &&
    arrayMasters.has(`${cell.sharedFormulaOrigin.row}:${cell.sharedFormulaOrigin.column}`)
  ) {
    // **One cell of a multi-cell array formula: a value, and no formula of its own.**
    //
    // A shared follower is a cell with its own formula, spelled as the master's address — which is what the XLSX
    // reader produces for the same cell. A cell inside an array's range is not: it is one cell of one formula, and
    // XLSX gives it a bare `<v>`. Treating the two alike gave an XLSB read back six formulas the XLSX did not
    // have.
    //
    // Note the asymmetry this leaves, because it is the format's and not a defect here: XLSB *requires* a
    // forwarding record in every cell an array's range covers — omitting them makes Excel crash rather than
    // repair — while XLSX carries only the cells the author actually filled. So an XLSB written from a model
    // whose array range has gaps contains cells the XLSX does not, and `parity.node.test.ts` names that case.
    // A member's cached error is the record's `BErr`, read as its text and flagged — `{ error }` in the model, as
    // for any other error cell. Taken as the value alone it read back as the four characters "#N/A".
    setValue(
      worksheet,
      address,
      (cell.isError === true && typeof cell.value === "string"
        ? { error: cell.value }
        : (asDateIfFormatted(cell.value, cell, styles, date1904) ?? cell.value)) as never
    );
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }
  if (cell.sharedFormulaOrigin) {
    // **A real follower, with the master's address.** This used to only *record* the deferral — a loss
    // entry and a bare cached value — on the grounds that "inventing the master's formula here would be a
    // guess". It is not a guess: `sharedFormula` is exactly this field in the model, spelled as an address,
    // and it is what the XLSX reader produces for the same cell. Recording it as a loss meant a workbook
    // read from XLSB and written back lost the sharing and kept only the numbers.
    setValue(worksheet, address, {
      sharedFormula: `${encodeCol(cell.sharedFormulaOrigin.column)}${cell.sharedFormulaOrigin.row + 1}`,
      result:
        cell.isError === true && typeof cell.value === "string"
          ? { error: cell.value }
          : (asDateIfFormatted(cell.value, cell, styles, date1904) ?? undefined)
    } as never);
    markStoredOrdinaryFormula(getCell(worksheet, address)._value.model);
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }

  // Rich text: the runs travel in `value`, which is what the model's rich-text shape is. Placed before the
  // formula branch because a rich string is never a formula's result, and before the plain-value branch
  // because `value` there is the flattened text — writing it would silently drop the formatting again.
  if (cell.richText !== undefined) {
    setValue(worksheet, address, { richText: cell.richText } as never);
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }

  // An error value, which the model nests inside `value` as `{ error }`.
  //
  // **A formula's cached error goes in `result`, and writing it beside `formula` loses it.** The claim here used to be
  // that such a cell "keeps both: the expression and the error it currently evaluates to", and the shape below was
  // `{ formula, error }` — which the cell model does not recognise. Measured: `Cell.setValue` on `{ formula: "1/0",
  // error: "#DIV/0!" }` reads back as `{ formula: "1/0" }`, the error silently gone, while `{ formula: "1/0", result:
  // { error: "#DIV/0!" } }` round-trips intact through both containers. The XLSX reader has always produced the second
  // form, so this was also the two readers disagreeing about one model.
  //
  // Found by `verify:xlsb-corpus` once its fingerprint could see cell values at all: `poi-bug66682`'s `test2!C7` held
  // `#DIV/0!` and came back as a formula with no result, then rebuilt to a cached `0`.
  if (cell.isError === true && typeof cell.value === "string") {
    setValue(
      worksheet,
      address,
      (cell.formula === undefined
        ? { error: cell.value }
        : {
            formula: cell.formula,
            result: { error: cell.value },
            // A master with a cached error is still a master: dropping these read an array or dynamic-array formula
            // whose value was `#REF!` back as an ordinary one, which Excel then intersects.
            ...formulaRange(cell)
          }) as never
    );
    if (cell.formula !== undefined && cell.shareType !== "array" && cell.isDynamicArray !== true) {
      markStoredOrdinaryFormula(getCell(worksheet, address)._value.model);
    }
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }

  if (cell.formula !== undefined) {
    setValue(worksheet, address, {
      formula: cell.formula,
      result: asDateIfFormatted(cell.value, cell, styles, date1904) ?? undefined,
      ...formulaRange(cell)
    } as never);
    if (cell.shareType !== "array" && cell.isDynamicArray !== true) {
      markStoredOrdinaryFormula(getCell(worksheet, address)._value.model);
    }
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }
  if (cell.value === null) {
    // A blank cell with a format still carries information — a formatted-but-empty cell is how
    // a template says "put a date here" — so the format is applied and the value is not.
    applyCellFormat(worksheet, address, cell, styles);
    return;
  }
  setValue(worksheet, address, asDateIfFormatted(cell.value, cell, styles, date1904));
  applyCellFormat(worksheet, address, cell, styles);
}

/**
 * A serial number wearing a date format is a date.
 *
 * BIFF12 stores a date as a number and says so only through the format, exactly as XLSX does —
 * so this uses the same `showsDate` and `excelToDate` the XLSX cell reader uses. A second
 * opinion about which formats mean "date" would make the same workbook read back differently
 * depending on which container it arrived in, which is the one thing two readers of the same
 * document must not do.
 */
function asDateIfFormatted(
  value: string | number | boolean | null,
  cell: ReadCell,
  styles: StyleTable | undefined,
  date1904: boolean
): string | number | boolean | Date | null {
  return typeof value === "number" && formatsDate(cell, styles)
    ? excelToDateIfInRange(value, date1904)
    : value;
}

/** Whether the cell's number format shows a date: its code, or a built-in id, for a format with none (`num-fmt-id.ts`). */
function formatsDate(cell: ReadCell, styles: StyleTable | undefined): boolean {
  // The default format's built-in id included: it is the format a cell naming index 0 shows.
  return showsDate(cell.numberFormat, styles?.numberFormatIds[cell.styleIndex]);
}

/**
 * Apply the formatting a cell's `BrtXF` named.
 *
 * Applied through `Cell.setStyle` rather than assigned to the model, so the same invariants hold
 * as for a caller setting it — and so formatting that arrives for a cell with no value still
 * lands somewhere the writer will find it again.
 *
 * Written as one call rather than three because `setStyle` merges: three calls would each read
 * and rewrite the style, and the last would win on any field the earlier ones also touched.
 */
/**
 * The model fields of a shared or array formula's master — the kind and the range from the `BrtShrFmla`/`BrtArrFmla`
 * that followed it, and whether it is a dynamic array — which is what the XLSX reader puts on such a cell.
 */
function formulaRange(cell: ReadCell): {
  shareType?: "shared" | "array";
  ref?: string;
  isDynamicArray?: true;
} {
  return {
    ...(cell.shareType === undefined ? {} : { shareType: cell.shareType }),
    ...(cell.ref === undefined ? {} : { ref: cell.ref }),
    ...(cell.isDynamicArray === true ? { isDynamicArray: true as const } : {})
  };
}

/**
 * Apply the style a cell's format index names.
 *
 * Resolved here rather than carried on the cell. `ReadCell` used to hold all five fields, which made a
 * sheet of fifty thousand cells sharing one format carry fifty thousand copies of it — of references
 * into a table the caller already has. The index is what the record contains, so the index is what
 * travels; this is where it means something.
 */
function applyCellFormat(
  worksheet: Worksheet,
  address: string,
  cell: ReadCell,
  styles: StyleTable | undefined
): void {
  // **Built on `styleAt`, which serves rows and columns, so the facet list exists once.**
  //
  // These were two parallel lists of the same six facets in the same order, kept in step by hand — and the comment that
  // used to sit here recorded what that costs: "adding a facet to one and not the other is exactly how borders came back
  // on a row and not on a cell". That had already happened. A convention plus a parity suite is a weaker guarantee than
  // not having two lists.
  //
  // The one real difference is where the number format comes from. `styleAt` reads it from the style table by index,
  // which is right for a row or a column; a *cell* carries an already-resolved `numberFormat` — the reader put it there —
  // and that takes precedence. `readStyles` normalises `General` to undefined, so presence is the only check needed.
  // **A cell the sheet holds has its own format, whole.** Its `iStyleRef` names a complete format — format 0, the
  // default, included — and Excel shows it as it is, whatever its row or column is formatted with: a row's or a
  // column's format is what a cell the sheet does *not* hold shows. Getting the cell gave it its row's or column's
  // style, which merging the cell's format into let the facets its format leaves plain show the row's instead.
  //
  // One frozen object per format is shared by every cell naming it — as the XLSX and `.xls` readers' cells do.
  // `Cell.setStyle` copies at the public boundary, which cost an object per cell: about 140 bytes of retained heap
  // each on a 1.3M-cell workbook.
  const target = getCell(worksheet, address);
  shareCellStyle(target, cell.styleIndex === 0 ? undefined : sharedCellFormat(styles, cell));
}

/**
 * The whole style a cell naming format `cell.styleIndex` with `cell.numberFormat` has — what {@link applyCellFormat}
 * gives a cell with nothing inherited — built once per format and number format, or `undefined` for none.
 */
function sharedCellFormat(
  styles: StyleTable | undefined,
  cell: ReadCell
): Partial<Style> | undefined {
  const table = styles ?? NO_STYLES;
  let byIndex = sharedCellFormats.get(table);
  if (byIndex === undefined) {
    byIndex = new Map();
    sharedCellFormats.set(table, byIndex);
  }
  const key = `${cell.styleIndex}\u0000${cell.numberFormat ?? ""}`;
  if (!byIndex.has(key)) {
    const style: Partial<Style> = {
      ...styleAt(styles, cell.styleIndex),
      ...(cell.numberFormat === undefined ? {} : { numFmt: cell.numberFormat })
    };
    const builtInId =
      cell.numberFormat === undefined ? numberFormatIdAt(styles, cell.styleIndex) : undefined;
    if (builtInId !== undefined) {
      delete style.numFmt;
      assignNumFmtId(style, builtInId);
    }
    byIndex.set(
      key,
      Object.keys(style).length === 0 && builtInId === undefined ? undefined : style
    );
  }
  return byIndex.get(key);
}

const sharedCellFormats = new WeakMap<object, Map<string, Partial<Style> | undefined>>();
const NO_STYLES = {};

/**
 * The workbook's own relationship table, by id: read once, so the sheet resolver, the external links and the
 * pivot-cache bindings cannot disagree about what an id points at.
 */
function workbookRelationships(
  entries: Awaited<ReturnType<typeof extractAll>>,
  partNames: PackagePartNames
): ReadonlyMap<string, { readonly path: string; readonly type: string }> {
  const rels = findPart(entries, "xl/_rels/workbook.bin.rels");
  const byId = new Map<string, { path: string; type: string }>();
  if (rels === undefined) {
    return byId;
  }
  const document = tryParseXml(partText(rels), () => {
    // A malformed rels file leaves the map empty; each caller has its own fallback, which is better than reading
    // nothing at all.
  });
  if (document === undefined) {
    return byId;
  }
  for (const element of findChildrenLocal(document.root, "Relationship")) {
    const id = attrByLocalName(element, "Id");
    const target = attrByLocalName(element, "Target");
    const type = attrByLocalName(element, "Type");
    if (id === undefined || target === undefined || type === undefined) {
      continue;
    }
    // Targets are relative to the directory the package put the workbook part in — and name the entry whatever its
    // case, under the name it is read as.
    byId.set(id, {
      path: partNames.resolveTarget(WORKBOOK_PART, target) ?? target,
      type
    });
  }
  return byId;
}

/**
 * Which package part holds each sheet, resolved through `xl/_rels/workbook.bin.rels`.
 *
 * The part path used to be computed as `xl/worksheets/sheet${index + 1}.bin`, which is what a
 * writer that names its own parts produces and therefore always correct for this library's own
 * output — and wrong for real files. `any_sheets.xlsb` declares four sheets whose fourth is a
 * *chartsheet* at `xl/chartsheets/sheet1.bin`, so the numbering has a hole in it. With the
 * chartsheet last the arithmetic costs only that sheet; with one in the middle every sheet after
 * it reads the previous sheet's data, which is silent misplacement rather than a missing part.
 *
 * `BrtBundleSh` already carries the `relId`, so the mapping is available; it was simply not used.
 * Relationships are unordered in the XML, so this builds a map rather than reading positionally.
 */
function resolveSheetParts(
  byId: ReadonlyMap<string, { readonly path: string; readonly type: string }>,
  relIds: readonly (string | undefined)[]
): (SheetPart | undefined)[] {
  return relIds.map(relId => {
    const rel = relId === undefined ? undefined : byId.get(relId);
    if (rel === undefined) {
      return undefined;
    }
    return { path: rel.path, isChartsheet: rel.type.endsWith("/chartsheet") };
  });
}

/** Where a declared sheet's records live, and whether it is a chartsheet rather than a grid. */
interface SheetPart {
  readonly path: string;
  readonly isChartsheet: boolean;
}

/**
 * A VML drawing, through the same xform the XLSX reader uses. `parseStream` takes an async iterable, and
 * the bytes are already in hand — so a one-chunk iterable is the adapter, rather than a second VML parser
 * appearing here.
 */
/** An anchor of a drawing, start tag to end tag, whatever prefix the part gives the namespace. */
const DRAWING_ANCHOR =
  /<((?:\w+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor))\b[\s\S]*?<\/\1>/g;

/**
 * Whether a drawing can be carried by the model: `"bridges"` when every anchor is the hidden bridge of
 * one of `controlIds`, `"pictures"` when every other anchor is a plain picture whose every relationship
 * (`pictureTarget`) is in hand, and `undefined` when anything else is in it. Text-level, and conservative
 * on purpose: an anchor it cannot place keeps the whole part preserved, which is what happened before.
 */
function classifyDrawing(
  xml: string,
  controlIds: ReadonlySet<number>,
  pictureTarget: (relationshipId: string) => boolean
): "bridges" | "pictures" | undefined {
  const anchors = [...xml.matchAll(DRAWING_ANCHOR)].map(match => match[0]);
  const opened = xml.match(/<(?:\w+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b/g) ?? [];
  if (anchors.length === 0 || anchors.length !== opened.length) {
    return undefined;
  }
  let pictures = 0;
  for (const anchor of anchors) {
    const isPicture = /<(?:\w+:)?pic\b/.test(anchor);
    const bridge = /<(?:\w+:)?compatExt\b[^>]*\bspid="_x0000_s(\d+)"/.exec(anchor);
    if (bridge && !isPicture && controlIds.has(parseInt(bridge[1], 10))) {
      continue;
    }
    if (
      !isPicture ||
      /<(?:\w+:)?(?:sp|grpSp|cxnSp|graphicFrame|contentPart|AlternateContent)\b/.test(anchor) ||
      // Every relationship the picture names — the blip, an SVG companion, a hyperlink — must be one the
      // reader can follow, or the rebuilt picture would lose it.
      [...anchor.matchAll(/\br:(?:embed|link|id)="([^"]*)"/g)].some(([, id]) => !pictureTarget(id))
    ) {
      return undefined;
    }
    pictures++;
  }
  return pictures === 0 ? "bridges" : "pictures";
}

/**
 * Whether the drawing relationship `id` is one a picture can be rebuilt from: an image in the package,
 * whose file name no other image of the drawing shares (the media are matched by it), or a hyperlink.
 */
function pictureTarget(
  drawingPath: string,
  relationships: readonly { id: string; type: string; target: string; targetMode?: string }[],
  id: string,
  entries: Awaited<ReturnType<typeof extractAll>>
): boolean {
  const relationship = relationships.find(entry => entry.id === id);
  if (relationship === undefined) {
    return false;
  }
  if (relationship.type === RelType.Hyperlink) {
    return true;
  }
  // The drawing reconcile finds a picture's medium by the name after `/media/`.
  if (
    relationship.type !== RelType.Image ||
    relationship.targetMode === "External" ||
    !/\/media\/[^/]+[.][a-zA-Z]{3,4}$/.test(relationship.target)
  ) {
    return false;
  }
  const target = resolveRelationshipTarget(
    drawingPath,
    relationship.target,
    relationship.targetMode
  );
  const name = target?.split("/").pop()?.toLowerCase();
  return (
    target !== undefined &&
    findPart(entries, target) !== undefined &&
    relationships.filter(
      entry => entry.type === RelType.Image && entry.target.split("/").pop()?.toLowerCase() === name
    ).length === 1
  );
}

/**
 * Read a drawing of pictures into the sheet's media, through the XLSX reader's own drawing xform and
 * the media helper it uses, so a picture read from XLSB is the same model a picture read from XLSX is.
 * Each image part becomes one workbook medium, shared by every sheet whose drawing names it.
 */
async function readDrawingPictures(
  workbook: WorkbookData,
  worksheet: WorksheetData,
  drawing: { path: string; xml: string },
  relationships: readonly { id: string; type: string; target: string; targetMode?: string }[],
  entries: Awaited<ReturnType<typeof extractAll>>,
  workbookImageOf: (target: string, bytes: Uint8Array) => number
): Promise<void> {
  const { DrawingXform } = await import("@excel/xlsx/xform/drawing/drawing-xform");
  const xform = new DrawingXform();
  const parsed = (await parseXformStream(xform, [drawing.xml])) as {
    anchors: {
      picture?: {
        rId?: string;
        svgRId?: string;
        hyperlinks?: { rId?: string; hyperlink?: string };
      };
    }[];
  };
  // Only the images a picture draws become workbook media: one the part merely lists would be written
  // with nothing referencing it.
  const drawn = new Set(
    parsed.anchors.flatMap(anchor => [anchor.picture?.rId, anchor.picture?.svgRId])
  );
  // Media matched by file name, as the XLSX reconcile matches them; `index` is the workbook medium.
  const media: { index: number; svgMediaId?: number }[] = [];
  const mediaIndex: Record<string, number> = {};
  const rels: Record<string, { Target?: string; TargetMode?: string }> = {};
  for (const relationship of relationships) {
    rels[relationship.id] = {
      Target: relationship.target,
      ...(relationship.targetMode ? { TargetMode: relationship.targetMode } : {})
    };
    if (
      relationship.type !== RelType.Image ||
      relationship.targetMode === "External" ||
      !drawn.has(relationship.id)
    ) {
      continue;
    }
    const target = resolveRelationshipTarget(
      drawing.path,
      relationship.target,
      relationship.targetMode
    );
    const bytes = target === undefined ? undefined : findPart(entries, target);
    if (bytes === undefined) {
      continue;
    }
    const id = workbookImageOf(target!, bytes);
    // Keyed as the reconcile reads a target: the file name after `/media/`.
    mediaIndex[relationship.target.replace(/^.*\/media\//, "")] = media.length;
    media.push({ index: id });
  }
  for (const anchor of parsed.anchors) {
    const hyperlinks = anchor.picture?.hyperlinks;
    if (hyperlinks?.rId !== undefined && rels[hyperlinks.rId]) {
      hyperlinks.hyperlink = rels[hyperlinks.rId].Target;
      delete hyperlinks.rId;
    }
  }
  xform.reconcile(parsed as never, { rels, media, mediaIndex } as never);
  // An SVG companion is recorded on the raster medium by its index *here*; the workbook wants its id.
  for (const medium of media) {
    if (medium.svgMediaId !== undefined) {
      (workbook.media[medium.index] as { svgMediaId?: number }).svgMediaId =
        media[medium.svgMediaId].index;
    }
  }
  for (const model of mediaFromDrawingAnchors(parsed.anchors as never)) {
    worksheet._media.push(imageCreate(worksheet as never, model as never));
  }
}

async function parseCtrlProp(bytes: Uint8Array, part: string) {
  const { CtrlPropXform } = await import("@excel/xlsx/xform/drawing/ctrl-prop-xform");
  const xform = new CtrlPropXform();
  await asPartError(part, () => parseXformStream(xform, [bytes]));
  return xform.parsed;
}

async function parseVmlDrawing(bytes: Uint8Array, part: string) {
  const { VmlDrawingXform } = await import("@excel/xlsx/xform/drawing/vml-drawing-xform");
  // Bytes, decoded as every part is: from its first `<`, and refused if they are not UTF-8.
  return asPartError(part, () => parseXformStream(new VmlDrawingXform(), [bytes]));
}

/** `parse`, with a part that is not well-formed reported as the package's error, naming the part. */
async function asPartError<T>(part: string, parse: () => Promise<T>): Promise<T> {
  try {
    return await parse();
  } catch (error) {
    if (error instanceof XmlError) {
      throw new XlsbParseError(part, error.message, { cause: error });
    }
    throw error;
  }
}

/**
 * Move every part a relationship identifies as a kind this reader looks up by name to the name Excel gives that kind —
 * see `utils/conventional-part-names.ts`: a package may name its parts anything, and one that did was refused as no workbook, or
 * read without its shared strings or styles. A part's relationships move with it; their targets go on resolving from
 * where the package put it. Returns the declarations it read when it moved nothing, so they are not read twice.
 */
function moveToConventionalNames(
  entries: Awaited<ReturnType<typeof extractAll>>,
  partNames: PackagePartNames
): PackageDeclarations | undefined {
  const relationshipsBySource = readRelationshipsBySource(entries, partNames);
  const declared = [...relationshipsBySource].map(([source, relationships]) => ({
    source,
    relationships: relationships.map(relationship => ({
      Type: relationship.type,
      Target: relationship.target,
      TargetMode: relationship.targetMode
    }))
  }));
  const contentTypes = readContentTypes(entries, partNames);
  const contentTypeOf = contentTypeLookup(contentTypes.overrides, contentTypes.defaults);
  const renames = conventionalNames(declared, partNames, "xlsb", { contentTypeOf });
  if (renames.length === 0) {
    return { contentTypes, relationshipsBySource };
  }
  for (const [part, name] of renames) {
    const ownRelationships = partNames.resolve(relationshipsPartOf(part));
    const relationships = entries.has(ownRelationships) ? ownRelationships : undefined;
    entries.set(name, entries.get(part)!);
    entries.delete(part);
    partNames.rename(part, name);
    if (relationships !== undefined) {
      entries.set(relationshipsPartOf(name), entries.get(relationships)!);
      entries.delete(relationships);
      partNames.rename(relationships, relationshipsPartOf(name));
    }
  }
  // Read again by the caller: what the targets resolve to changed with the names.
  return undefined;
}

/** The package's declarations as read: its content types, and every `.rels` by the part that declares it. */
interface PackageDeclarations {
  readonly contentTypes: ReturnType<typeof readContentTypes>;
  readonly relationshipsBySource: ReturnType<typeof readRelationshipsBySource>;
}

/** `xl/drawings/drawing1.xml` → `xl/drawings/_rels/drawing1.xml.rels`. */
function relationshipsPartOf(path: string): string {
  const slash = path.lastIndexOf("/");
  return `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
}

function findPart(
  entries: Awaited<ReturnType<typeof extractAll>>,
  path: string
): Uint8Array | undefined {
  const direct = entries.get(path);
  if (direct) {
    return direct.data;
  }
  // OPC part names are compared case-insensitively, and producers do vary the casing.
  const lower = path.toLowerCase();
  for (const [candidate, file] of entries) {
    if (candidate.toLowerCase() === lower) {
      return file.data;
    }
  }
  return undefined;
}

/**
 * Document properties, from the two parts that carry them.
 *
 * **Read rather than preserved, and both halves of that are deliberate.** They are excluded from the
 * opaque set because both writers *author* them from `WorkbookModel` — preserving the bytes as well
 * produced a package declaring each part twice, which Excel rejects. But excluding them from
 * preservation while never reading them meant every property was silently replaced by a fresh
 * workbook's defaults: `creator` came back as `"Unknown"`, and the title, company and dates came back
 * empty. Interpreting a part and then not interpreting it is the one combination that loses data.
 *
 * The XLSX xforms do the parsing. A second reader for `dc:creator` and friends would be a second
 * place for the same schema, and the whole point of these two parts being identical across containers
 * is that neither container needs its own opinion about them.
 */
async function readDocumentProperties(
  workbook: WorkbookData,
  entries: Awaited<ReturnType<typeof extractAll>>
): Promise<void> {
  const core = findPart(entries, "docProps/core.xml");
  const app = findPart(entries, "docProps/app.xml");
  if (core === undefined && app === undefined) {
    return;
  }
  const [{ CoreXform }, { AppXform }] = await Promise.all([
    import("@excel/xlsx/xform/core/core-xform"),
    import("@excel/xlsx/xform/core/app-xform")
  ]);
  if (core !== undefined) {
    Object.assign(workbook, (await parseXformStream(new CoreXform(), bytesAsStream(core))) ?? {});
  }
  if (app !== undefined) {
    Object.assign(workbook, (await parseXformStream(new AppXform(), bytesAsStream(app))) ?? {});
  }
}

/** One chunk of bytes as the async iterable `parseStream` consumes. */
async function* bytesAsStream(bytes: Uint8Array): AsyncGenerator<Uint8Array> {
  yield bytes;
}

/**
 * Paths this reader interpreted, and which therefore must *not* be preserved verbatim.
 *
 * Anything else in the package travels through the opaque mechanism. The list is derived from what
 * was actually read rather than from a pattern, because the sheet parts are named by their
 * relationships and a chartsheet's part does not match `worksheets/sheetN.bin`.
 */
function interpretedPaths(
  resolvedSheets: readonly (
    | { readonly path: string; readonly isChartsheet?: boolean }
    | undefined
  )[],
  entries: Awaited<ReturnType<typeof extractAll>>,
  /** Legacy VML drawings and table parts a writer here will compose again — see the call site. */
  regeneratedVml: ReadonlySet<string> = new Set()
): Set<string> {
  const interpreted = new Set<string>([
    "[content_types].xml",
    WORKBOOK_PART,
    "xl/sharedstrings.bin",
    "xl/styles.bin",
    "xl/metadata.bin",
    // The document properties are *modelled*, by both writers, from `WorkbookModel` — so preserving
    // them verbatim as well produces a package that declares each of them twice. Reading an XLSB and
    // writing it back as XLSX made exactly that file, and Excel rejected it: a duplicate
    // `Override PartName` is a malformed content-types part rather than a redundant one.
    //
    // This is the general shape of the rule and worth stating as such: a part belongs in the opaque
    // set when *no* writer in this library authors it. Membership follows from who writes it, not
    // from which module happens to read it.
    "docprops/core.xml",
    "docprops/app.xml"
  ]);
  // Handed in rather than resolved again. Parsing `workbook.bin.rels` twice was not only wasted work:
  // it meant "the paths this reader interpreted" and "the paths this reader read" were two computations
  // that could disagree, which is the sort of difference that shows up as a part preserved *and*
  // rewritten.
  // **The *effective* path, including the positional fallback the read itself uses.**
  //
  // This marked a sheet interpreted only when its relationship resolved. But the read falls back to
  // `xl/worksheets/sheetN.bin` when the workbook's `BrtBundleSh` cannot be decoded — and then reads the part, models it,
  // and left it in the opaque set. `poi-Simple.xlsb` is that file: all three of its sheet records are undecodable, so all
  // three parts were preserved *and* rewritten, and the writer reported `written twice, one copy dropped` for each.
  //
  // Which is precisely the failure the comment above this loop warns about — "two computations that could disagree" — so
  // the fix is to stop computing it twice. `resolvedSheets` now carries the path the read will use, resolved or not.
  for (const resolved of resolvedSheets) {
    if (resolved !== undefined && !resolved.isChartsheet) {
      interpreted.add(resolved.path.toLowerCase());
    }
  }
  for (const [index, resolved] of resolvedSheets.entries()) {
    // A sheet whose relationship did not resolve is still read, from the conventional path. A chartsheet is the one kind
    // that is *not* interpreted — it is preserved — and an unresolved sheet cannot be identified as one, which is the
    // same assumption the read makes when it treats it as a worksheet.
    if (resolved === undefined) {
      interpreted.add(`xl/worksheets/sheet${index + 1}.bin`);
    }
  }
  // The binary index parts are a rebuildable lookup into the sheet they accompany, not content.
  // Writing a stale one back would describe a stream this library re-serialised from scratch.
  for (const path of entries.keys()) {
    if (/binaryindex\d*\.bin$/i.test(path)) {
      interpreted.add(path.toLowerCase());
    }
  }
  // **The parts this reader parses**, by the rule stated above rather than by a second list of names. See
  // `PARSED_PART` for why this is narrower than "parts a writer here can author" — a first attempt used the
  // wider rule and broke the theme and pivot-table preservation guarantees.
  //
  // Note the asymmetry this closes. The *XLSX* reader never had the problem, because it does not put a part it
  // interprets into the opaque set — so the two containers disagreed about what "preserved" means, which is the
  // shape of defect this module has produced most often.
  for (const path of entries.keys()) {
    if (PARSED_PART.test(path) || regeneratedVml.has(path.toLowerCase())) {
      interpreted.add(path.toLowerCase());
    }
  }
  return interpreted;
}

/**
 * Paths this *reader* parses into the model, so preserving them as well would describe one thing twice.
 *
 * The distinction that matters — and that a first attempt at this got wrong — is between "a writer here can
 * author this part" and "this reader turned it into model state". Only the second belongs here:
 *
 * - **Comments and threaded comments** are parsed (`readCommentsPart`, the threaded-comments xform), so the next
 *   write composes them from the model. Keeping the original too produced a package with both `comments1.xml`
 *   and `comments1.bin`, with the sheet's relationship pointing at the `.bin` — seventeen example workbooks came
 *   out that way, and the self-check reported it as `rels-type-target-mismatch` rather than as duplication.
 * - **External link parts** are parsed into `externalLinks` (`readExternalLinkPart`), which both writers compose
 *   again; kept as well, an XLSX write dropped them (it writes no `.bin` part) and an XLSB write named each twice.
 * - **A theme and a pivot table are not**, even though writers here can produce both. An XLSB theme is preserved
 *   verbatim and the built-in one stands down for it; a pivot table read from an XLSB is carried through as
 *   opaque parts because the binary cache is kept rather than rebuilt. Excluding them broke exactly the tests
 *   that exist to pin those guarantees, which is the right outcome for a rule applied too widely.
 *
 * Everything else — `xl/media/*`, VML, `docProps/custom.xml`, a VBA project, printer settings — passes through
 * because nothing reads it either.
 */
const PARSED_PART =
  /^xl\/(?:comments\d*\.(?:bin|xml)|threadedComments\/|externalLinks\/externalLink\d*\.bin$)/i;

/** Bytes of every entry the reader did not interpret, keyed by path. */
function opaqueCandidates(
  entries: Awaited<ReturnType<typeof extractAll>>,
  interpreted: ReadonlySet<string>
): Map<string, Uint8Array> {
  const candidates = new Map<string, Uint8Array>();
  for (const [path, file] of entries) {
    if (!interpreted.has(path.toLowerCase())) {
      candidates.set(path, file.data);
    }
  }
  return candidates;
}

/**
 * Content types from `[Content_Types].xml`.
 *
 * Both halves are needed. A part with an `Override` carries its type directly; a part with none
 * relies on the `Default` for its extension, and dropping those would leave a preserved image with
 * no declared type at all — which is a package Excel rejects rather than repairs.
 */
function readContentTypes(
  entries: Awaited<ReturnType<typeof extractAll>>,
  partNames: PackagePartNames
): {
  overrides: Map<string, string>;
  defaults: Record<string, string>;
} {
  const overrides = new Map<string, string>();
  const defaults: Record<string, string> = {};
  const part = findPart(entries, "[Content_Types].xml");
  if (part === undefined) {
    return { overrides, defaults };
  }
  const document = tryParseXml(partText(part), () => {
    // A malformed content-types part costs the declarations, not the workbook.
  });
  if (document === undefined) {
    return { overrides, defaults };
  }
  for (const element of findChildrenLocal(document.root, "Override")) {
    const name = attrByLocalName(element, "PartName");
    const contentType = attrByLocalName(element, "ContentType");
    if (name !== undefined && contentType !== undefined) {
      overrides.set(partNames.resolve(name), contentType);
    }
  }
  for (const element of findChildrenLocal(document.root, "Default")) {
    const extension = attrByLocalName(element, "Extension");
    const contentType = attrByLocalName(element, "ContentType");
    if (extension !== undefined && contentType !== undefined) {
      defaults[extension.toLowerCase()] = contentType;
    }
  }
  return { overrides, defaults };
}

/** Every `.rels` file in the package, parsed, keyed by the part that declares it. */
function readRelationshipsBySource(
  entries: Awaited<ReturnType<typeof extractAll>>,
  partNames: PackagePartNames
): Map<string, OpaqueSourceRelationship[]> {
  const bySource = new Map<string, OpaqueSourceRelationship[]>();
  for (const [path, file] of entries) {
    if (!isRelationshipsPart(path)) {
      continue;
    }
    const owner = ownerOfRelationshipsPart(path);
    if (owner === undefined) {
      continue;
    }
    const document = tryParseXml(partText(file.data), () => {
      // A malformed rels file costs its relationships, not the workbook.
    });
    if (document === undefined) {
      continue;
    }
    const relationships: OpaqueSourceRelationship[] = [];
    for (const element of findChildrenLocal(document.root, "Relationship")) {
      const id = attrByLocalName(element, "Id");
      const type = attrByLocalName(element, "Type");
      const target = attrByLocalName(element, "Target");
      if (id === undefined || type === undefined || target === undefined) {
        continue;
      }
      const targetMode = attrByLocalName(element, "TargetMode");
      relationships.push({
        id,
        type,
        // Respelt as the entry it names, so the lookups by path that follow agree with the entries' own names.
        target: partNames.respellTarget(owner, target, targetMode),
        source: owner,
        ...(targetMode === undefined ? {} : { targetMode })
      });
    }
    bySource.set(owner, relationships);
  }
  return bySource;
}

/**
 * Where a `BrtHLink` points, or `undefined` when it points nowhere this read can follow.
 *
 * **An internal link is recovered, not reported.** An empty `relId` means the destination is inside this workbook and
 * `location` says where — which is a legal `BrtHLink`, not a malformed one. Treating the two the same put an absent
 * relationship *and* a deliberate absence of one into the loss branch, so `#Linked!A1` was written correctly by this
 * library and then dropped on the way back in. The model's form for it is the `#`-prefixed fragment, which is exactly
 * what the XLSX reader produces and what `core/hyperlink.ts` recognises. No relationship *and* no location is a link
 * with no destination at all, which stays a loss.
 */
function hyperlinkTarget(
  link: ReadHyperlink,
  targets: ReadonlyMap<string, string>
): { target: string; location?: string } | { location: string } | undefined {
  if (link.relId === "") {
    return link.location === "" ? undefined : { location: link.location };
  }
  const target = targets.get(link.relId);
  if (target === undefined) {
    return undefined;
  }
  // A relationship and a location together are a place inside the external destination, kept apart as XLSX keeps them.
  return link.location === "" ? { target } : { target, location: link.location };
}
