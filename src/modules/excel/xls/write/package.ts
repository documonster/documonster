import { writeCfb } from "@archive/cfb/cfb";
import { themeXmlColors, workbookThemeXml } from "@excel/chart/render/workbook-theme";
import { nearest, writtenSelection } from "@excel/core/active-sheet";
import { keptAttributesOf } from "@excel/core/kept-attributes";
import { readLossItems } from "@excel/core/unsupported";
import type { WorkbookModel } from "@excel/core/workbook-model";
import { encodeCol } from "@excel/utils/address";
import { statedBuiltInThemeVersion } from "@excel/utils/built-in-theme-colors";
import { builtInThemeXml } from "@excel/utils/built-in-themes";
import { definedNameListKey } from "@excel/utils/function-names";
import { isLambdaParameter, toFileFormula } from "@excel/utils/future-functions";
import { parseLegacyPasswordHash } from "@excel/utils/legacy-password";
import { checkSheetSettings } from "@excel/utils/sheet-settings-checks";
import { colorResolver } from "@excel/utils/workbook-colors";
import {
  afterThemeRecords,
  bookExtRecord,
  calcFrtRecords,
  codeNameRecord,
  globalsSettingRecords
} from "@excel/xls/biff/book-settings";
/**
 * A genuine Excel 97–2003 workbook: BIFF8 records in an OLE compound file ([MS-XLS], [MS-CFB]).
 *
 * The counterpart of `writeXlsbPackage`, and deliberately shaped like it — same input, same `unsupported` report —
 * so the workbook entry point can refuse or accept losses the same way for both containers.
 *
 * ## The order things happen in
 *
 * A BIFF8 `Workbook` stream is the globals substream followed by one substream per sheet, and the globals hold
 * tables the sheets point into: the string table (`SST`), the formats (`XF`), the `ExternSheet` table a 3D reference
 * indexes and the defined names a `PtgName` indexes. Each of those grows while the sheets are visited, and the globals
 * also hold each sheet's *offset* (`BoundSheet8.lbPlyPos`). So:
 *
 * 1. every formula is scanned for the macro names and add-in functions it needs, so the name list is final before a
 *    single index is taken;
 * 2. every sheet is visited ({@link prepareWorksheet}) — strings and formats interned, formulas encoded;
 * 3. the defined names are encoded, which may extend the `ExternSheet` table;
 * 4. the formatting records are laid out (the palette is only known now);
 * 5. the globals are written with placeholder sheet offsets, then each sheet at its real offset, then the offsets
 *    are patched.
 *
 * ## Limits, and what happens past them
 *
 * A BIFF8 sheet has 65,536 rows and 256 columns; a cell beyond them is not written and is counted in the report. A
 * string over 32,767 characters is cut to that length and reported (Excel's own cell limit, which an `.xlsx` shares,
 * so this arises only from a model built by hand). Past 4,050 `XF`s the remaining cell formats fall back to the
 * default and are reported. More distinct colours than the 56-entry palette holds are approximated and reported.
 */
import { builtInNameCode } from "@excel/xls/biff/built-in-names";
import { BiffId, BofType } from "@excel/xls/biff/record-ids";
import { themeRecords } from "@excel/xls/biff/theme";
import {
  BiffStreamBuilder,
  bofPayload,
  encodeExtSst,
  encodeSst,
  RECALC_ENGINE_ID,
  shortXlUnicodeString,
  xlUnicodeString,
  xlUnicodeStringNoCch
} from "@excel/xls/biff/writer";
import {
  addinStubName,
  encodeBiff8Formula,
  parseBiff8Formula,
  type Biff8FormulaContext
} from "@excel/xls/formula/ptg-encode";
import { filterRange } from "@excel/xls/write/autofilter";
import { prepareBackground } from "@excel/xls/write/background";
import { encryptWorkbookStream, filePassPlaceholder } from "@excel/xls/write/crypto";
import { DrawingGroup, HEADER_FOOTER_GROUP_PROPERTIES } from "@excel/xls/write/drawing";
import { writeExternalLinks } from "@excel/xls/write/external-links";
import { appendHeaderFooterPicture, headerPictureImages } from "@excel/xls/write/header-pictures";
import { workbookLosses, worksheetLosses } from "@excel/xls/write/losses";
import { Palette } from "@excel/xls/write/palette";
import { preparePictures } from "@excel/xls/write/pictures";
import { prepareWorksheet, type PreparedWorksheet } from "@excel/xls/write/sheet";
import { buildStyleRecords } from "@excel/xls/write/styles";
import { propertySetStreams } from "@excel/xls/write/summary";
import type { SupportingLink } from "@excel/xlsb/formula/ptg";
import { CellFormatTable } from "@excel/xlsb/styles";
import { namesReferenced, sheetLevelFormulas } from "@excel/xlsb/write/future-names";
import { printNamesFromModel, styleFacets } from "@excel/xlsb/write/model-adapter";
import { SharedStringTable } from "@excel/xlsb/write/shared-strings";
import { theme1Xml } from "@excel/xlsx/xml/theme1";
import type { RegisteredFunctions } from "@formula/syntax/array-result";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import { excelNameKey } from "@utils/name-key";

/** What a caller may hand this writer besides the model. */
export interface XlsWriteOptions {
  /** The workbook's registered functions — a formula calling one that returns an array is an array formula. */
  readonly registeredFunctions?: RegisteredFunctions;
  /** A password to open: the workbook stream is encrypted with RC4 CryptoAPI ([MS-OFFCRYPTO] 2.3.5). */
  readonly password?: string;
}

/** The written workbook, and what it could not carry — in the same form `writeXlsbPackage` reports it. */
export interface XlsWriteResult {
  readonly bytes: Uint8Array;
  readonly unsupported: readonly string[];
}

/** Sheet names and defined names are at most this long in BIFF8. */
const MAX_SHEET_NAME = 31;
const MAX_NAME = 255;

interface NameEntry {
  readonly name: string;
  readonly ranges?: readonly string[];
  readonly localSheetId?: number;
  readonly formulaExpression?: string;
  readonly rawText?: string;
  readonly hidden?: boolean;
  readonly kind?: string;
  /** A `_xlfn.` name a formula calls a function through. */
  readonly macro?: boolean;
}

export async function writeXlsPackage(
  model: WorkbookModel,
  options?: XlsWriteOptions
): Promise<XlsWriteResult> {
  const unsupported: string[] = [];
  const worksheets = model.worksheets ?? [];
  // Plain assignable fields reach the writer unchecked; refuse a value outside the format before writing anything,
  // as the XLSX and XLSB writers do. Without it a page break's `NaN` was written as row 0.
  for (const worksheet of worksheets) {
    checkSheetSettings(`Write XLS (worksheet ${JSON.stringify(worksheet.name)})`, worksheet);
  }
  const date1904 = model.properties?.date1904 === true;
  const sheetNames = worksheets.map((worksheet, index) => worksheet.name ?? `Sheet${index + 1}`);
  sheetNames.forEach(name => {
    if (name.length > MAX_SHEET_NAME) {
      unsupported.push(`${name}: sheet name longer than ${MAX_SHEET_NAME} characters, cut to fit`);
    }
  });

  // 1. The names, and the macro names and add-in functions every formula needs.
  const leading: NameEntry[] = [...(model.definedNames ?? [])];
  for (const printName of printNamesFromModel(worksheets)) {
    const key = excelNameKey(printName.name);
    if (
      !leading.some(
        name => excelNameKey(name.name) === key && name.localSheetId === printName.localSheetId
      )
    ) {
      leading.push(printName);
    }
  }
  // An autofilter's range is its sheet's hidden `_FilterDatabase` name in BIFF8.
  worksheets.forEach((worksheet, index) => {
    const range = filterRange(worksheet.autoFilter);
    if (
      range !== undefined &&
      !leading.some(
        name =>
          excelNameKey(name.name) === excelNameKey("_xlnm._FilterDatabase") &&
          name.localSheetId === index
      )
    ) {
      const quoted = `'${sheetNames[index]!.slice(0, MAX_SHEET_NAME).replaceAll("'", "''")}'`;
      leading.push({
        name: "_xlnm._FilterDatabase",
        localSheetId: index,
        hidden: true,
        ranges: [
          `${quoted}!$${encodeCol(range.firstColumn)}$${range.firstRow + 1}:$${encodeCol(range.lastColumn)}$${range.lastRow + 1}`
        ]
      });
    }
  });
  const macroNames = new Set<string>();
  const addinNames = new Set<string>();
  // A name a formula uses that nothing defines (`=Other*2`, `#NAME?` in Excel) is written as Excel writes it: a `Lbl`
  // with no definition, which a `PtgName` can point at and which reads back as the same undefined name.
  const definedKeys = new Set(leading.map(name => definedNameListKey(name.name)));
  const undefinedNames = new Map<string, string>();
  const scan = (text: unknown): void => {
    if (typeof text !== "string" || text === "") {
      return;
    }
    for (const name of namesReferenced(toFileFormula(text), definedKeys).undefinedNames) {
      const key = definedNameListKey(name);
      if (!undefinedNames.has(key)) {
        undefinedNames.set(key, name);
      }
    }
    try {
      const plan = parseBiff8Formula(text.startsWith("=") ? text.slice(1) : text);
      plan.macroNames.forEach(name => macroNames.add(name));
      plan.addinNames.forEach(name => addinNames.add(name));
    } catch {
      // A formula that does not parse is reported when it is encoded.
    }
  };
  for (const worksheet of worksheets) {
    for (const row of worksheet.rows ?? []) {
      for (const cell of row.cells ?? []) {
        scan((cell as { formula?: string }).formula);
      }
    }
    for (const formula of sheetLevelFormulas(worksheet)) {
      scan(formula);
    }
  }
  for (const name of leading) {
    scan(name.formulaExpression ?? name.rawText ?? name.ranges?.join(","));
  }
  const existing = new Set(leading.map(name => excelNameKey(name.name)));
  const names: NameEntry[] = [
    ...leading,
    ...[...macroNames]
      .filter(name => !existing.has(excelNameKey(name)))
      .map(name => ({ name, macro: true })),
    ...[...undefinedNames.values()]
      .filter(name => !existing.has(excelNameKey(name)) && !macroNames.has(name))
      .map(name => ({ name }))
  ];
  const addins = [...addinNames];

  // The formula context. Add-in functions sit after every real name: their entries are never written as `Lbl`s, so
  // they must not shift the index of one that is.
  const externSheets: { first: number; last: number; supportingLink?: number }[] = sheetNames.map(
    (_name, index) => ({ first: index, last: index })
  );
  const addinXti = addins.length === 0 ? -1 : externSheets.length;
  if (addins.length > 0) {
    externSheets.push({ first: -2, last: -2, supportingLink: 1 });
  }
  // Then the other workbooks the formulas read, each named by its ordinal: `[1]Sheet1!A1`.
  const externalLinks = model.externalLinks ?? [];
  const supportingLinks: SupportingLink[] = [
    { kind: "self" },
    ...(addins.length === 0 ? [] : [{ kind: "addin" as const, names: addins }]),
    ...externalLinks.map(link => ({
      kind: "external" as const,
      ordinal: link.index,
      sheetNames: link.sheetNames
    }))
  ];
  const addinIndices = new Map<number, { ixti: number; index: number }>();
  addins.forEach((_name, index) => {
    addinIndices.set(names.length + index + 1, { ixti: addinXti, index: index + 1 });
  });
  const formula: Biff8FormulaContext = {
    ptg: {
      sheetNames,
      externSheets,
      supportingLinks,
      definedNames: [...names.map(name => name.name), ...addins.map(name => addinStubName(name))],
      definedNameScopes: [...names.map(name => name.localSheetId), ...addins.map(() => undefined)]
    },
    addins: addinIndices
  };

  // 2. The sheets.
  const strings = new SharedStringTable();
  const formats = new CellFormatTable();
  const namedStyleKeys = new Set<string>();
  const namedStyles = (model.cellStyles ?? []).filter(style => {
    if (typeof style.name !== "string" || style.name === "") {
      return false;
    }
    const key = excelNameKey(style.name);
    if (namedStyleKeys.has(key)) {
      return false;
    }
    namedStyleKeys.add(key);
    return true;
  });
  const normal = model.normalStyle === undefined ? undefined : styleFacets(model.normalStyle);
  formats.setDefaults(
    model.defaultStyle === undefined ? undefined : styleFacets(model.defaultStyle),
    normal,
    namedStyles.map(named => ({ name: named.name, ...styleFacets(named as never) }))
  );
  // The workbook's theme, wherever its reader kept it — an `.xlsb` read preserves the part rather than parsing it.
  // What its theme colours resolve against, and what the `Theme` record carries.
  // A workbook naming a built-in theme is written as Excel writes one: the version, and that theme's part after it.
  const themeVersion = statedBuiltInThemeVersion(keptAttributesOf(model.properties, "workbookPr"));
  const themeXml =
    themeVersion === undefined
      ? workbookThemeXml(model.themes, model.opaqueParts)
      : builtInThemeXml(themeVersion);
  const palette = new Palette(
    colorResolver(themeXml === undefined ? undefined : themeXmlColors(themeXml), model.colors)
  );
  const drawings = new DrawingGroup();
  const pictures = await preparePictures(model, drawings);
  // The headers' and footers' pictures are a drawing group of their own, with a BLIP store of their own.
  const headerDrawings = new DrawingGroup(HEADER_FOOTER_GROUP_PROPERTIES);
  const headerPictures = await preparePictures(model, headerDrawings, headerPictureImages);
  const workbookPr = keptAttributesOf(model.properties, "workbookPr");
  const calcPr = keptAttributesOf(model.calcProperties, "calcPr");
  const view = model.views?.[0];
  // Decided as the other writers decide it — a hidden or out-of-range active tab is written as the visible one Excel
  // would open on — and then carried from the tab bar, chartsheets included, to the worksheets this format holds.
  const selection = writtenSelection(model.sheets ?? worksheets, view);
  const visible = (worksheet: (typeof worksheets)[number]): boolean =>
    (worksheet.state ?? "visible") === "visible";
  const activeTab = worksheetAtTab(model, worksheets, selection.activeTab, visible);
  const firstSheet = Math.min(
    worksheetAtTab(model, worksheets, selection.firstSheet, () => true),
    activeTab
  );
  const backgrounds = await Promise.all(
    worksheets.map(worksheet => prepareBackground(worksheet, model))
  );
  const prepared: PreparedWorksheet[] = worksheets.map((worksheet, index) => {
    const background = backgrounds[index];
    const sheet = prepareWorksheet({
      worksheet,
      pictures,
      ...(background === undefined ? {} : { background }),
      name: sheetNames[index]!,
      index,
      date1904,
      calc: { kept: calcPr, ...model.calcProperties },
      strings,
      formats,
      formula: { ptg: { ...formula.ptg, sheetIndex: index }, addins: formula.addins },
      active: index === activeTab,
      selected:
        index === activeTab ||
        (visible(worksheet) &&
          (worksheet.views ?? []).some(
            entry => (entry as { tabSelected?: boolean }).tabSelected === true
          )),
      palette,
      drawings,
      headerDrawings,
      headerPictures,
      ...(options?.registeredFunctions === undefined
        ? {}
        : { functions: options.registeredFunctions })
    });
    unsupported.push(...sheet.losses);
    unsupported.push(...worksheetLosses(worksheet).map(entry => `${sheetNames[index]}: ${entry}`));
    return sheet;
  });
  // Sheet states: the hidden flags and the very-hidden one.
  const states = worksheets.map(worksheet =>
    worksheet.state === "veryHidden" ? 2 : worksheet.state === "hidden" ? 1 : 0
  );

  // 3. The defined names.
  const nameRecords: Uint8Array[] = [];
  for (const name of names) {
    const encoded = encodeName(name, formula);
    nameRecords.push(encoded.payload);
    if (encoded.lost !== undefined) {
      unsupported.push(`${name.name}: ${encoded.lost}`);
    }
  }

  // 4. Formatting.
  for (const named of namedStyles) {
    formats.internFont(named.font);
  }
  formats.internFont(normal?.font);
  const styles = buildStyleRecords({
    table: formats,
    ...(model.defaultFont === undefined ? {} : { defaultFont: model.defaultFont }),
    namedStyles,
    ...(normal === undefined ? {} : { normal }),
    palette,
    extraColors: [
      ...prepared.map(sheet => sheet.tabColor).filter((rgb): rgb is string => rgb !== undefined),
      ...prepared.flatMap(sheet => sheet.colors)
    ]
  });
  unsupported.push(...styles.losses);
  unsupported.push(...prepared.flatMap(sheet => sheet.approximatedColors(palette)));

  // 5. The globals.
  const globals = new BiffStreamBuilder();
  globals.append(BiffId.Bof, bofPayload(BofType.Globals));
  const password = options?.password;
  if (password !== undefined) {
    globals.append(BiffId.FilePass, filePassPlaceholder());
  }
  globals.append(BiffId.InterfaceHdr, u16(1200));
  globals.append(BiffId.Mms, u16(0));
  globals.append(BiffId.InterfaceEnd);
  globals.append(BiffId.WriteAccess, writeAccess(model.lastModifiedBy ?? model.creator ?? ""));
  globals.append(BiffId.CodePage, u16(1200));
  globals.append(BiffId.DSF, u16(0));
  globals.append(
    BiffId.TabId,
    concatUint8Arrays(worksheets.map((_worksheet, index) => u16(index + 1)))
  );
  const codeName = codeNameRecord(workbookPr?.codeName);
  if (codeName !== undefined) {
    globals.append(BiffId.CodeName, codeName);
  }
  const protection = model.protection;
  globals.append(BiffId.WinProtect, u16(protection?.lockWindows === true ? 1 : 0));
  globals.append(BiffId.Protect, u16(protection?.lockStructure === true ? 1 : 0));
  globals.append(BiffId.Password, u16(parseLegacyPasswordHash(protection?.workbookPassword) ?? 0));
  globals.append(BiffId.Prot4Rev, u16(protection?.lockRevision === true ? 1 : 0));
  globals.append(
    BiffId.Prot4RevPass,
    u16(parseLegacyPasswordHash(protection?.revisionsPassword) ?? 0)
  );
  globals.append(
    BiffId.Window1,
    new BinaryWriter()
      .writeUint16(clampWord(view?.x ?? 0))
      .writeUint16(clampWord(view?.y ?? 0))
      .writeUint16(clampWord(view?.width ?? 0x4000))
      .writeUint16(clampWord(view?.height ?? 0x2000))
      .writeUint16(view?.visibility === "hidden" ? 0x0039 : 0x0038)
      .writeUint16(activeTab)
      .writeUint16(firstSheet)
      .writeUint16(1)
      .writeUint16(600)
      .toUint8Array()
  );
  for (const [id, payload] of globalsSettingRecords(workbookPr, calcPr, date1904)) {
    globals.append(id, payload);
  }
  styles.write(globals);
  globals.append(BiffId.UsesELFs, u16(0));
  const boundSheetAt: number[] = [];
  worksheets.forEach((_worksheet, index) => {
    boundSheetAt.push(
      globals.append(
        BiffId.BoundSheet8,
        concatUint8Arrays([
          new BinaryWriter().writeUint32(0).writeUint8(states[index]!).writeUint8(0).toUint8Array(),
          shortXlUnicodeString(sheetNames[index]!.slice(0, MAX_SHEET_NAME))
        ])
      )
    );
  });
  for (const [id, payload] of calcFrtRecords(calcPr)) {
    globals.append(id, payload);
  }
  globals.append(BiffId.Country, new BinaryWriter().writeUint16(1).writeUint16(1).toUint8Array());
  // The links: this workbook, then the add-in book whose `ExternName`s the ToolPak functions are.
  globals.append(
    BiffId.SupBook,
    new BinaryWriter().writeUint16(worksheets.length).writeUint16(0x0401).toUint8Array()
  );
  if (addins.length > 0) {
    globals.append(
      BiffId.SupBook,
      new BinaryWriter().writeUint16(1).writeUint16(0x3a01).toUint8Array()
    );
    for (const name of addins) {
      globals.append(
        BiffId.ExternName,
        concatUint8Arrays([
          new BinaryWriter().writeUint16(0).writeUint32(0).toUint8Array(),
          shortXlUnicodeString(name),
          // The unused definition Excel writes for an add-in function: `#REF!`.
          Uint8Array.of(0x02, 0x00, 0x1c, 0x17)
        ])
      );
    }
  }
  writeExternalLinks(globals, externalLinks, item => unsupported.push(item));
  const externSheet = new BinaryWriter().writeUint16(externSheets.length);
  for (const entry of externSheets) {
    externSheet
      .writeUint16(entry.supportingLink ?? 0)
      .writeUint16(entry.first & 0xffff)
      .writeUint16(entry.last & 0xffff);
  }
  globals.append(BiffId.ExternSheet, externSheet.toUint8Array());
  for (const payload of nameRecords) {
    globals.append(BiffId.Lbl, payload);
  }
  globals.append(
    BiffId.RecalcId,
    new BinaryWriter()
      .writeUint16(BiffId.RecalcId)
      .writeUint16(0)
      .writeUint32(RECALC_ENGINE_ID)
      .toUint8Array()
  );
  const headerGroup = headerDrawings.container();
  if (headerGroup !== undefined) {
    appendHeaderFooterPicture(globals, headerGroup, "group");
  }
  drawings.write(globals);
  const sstStart = globals.position;
  const sst = encodeSst(
    strings.entries.map(entry => ({
      text: entry.text,
      ...(entry.runs === undefined
        ? {}
        : { runs: entry.runs.map(run => ({ at: run.at, font: styles.fontIndexOf(run.font) })) })
    })),
    strings.occurrences
  );
  globals.appendBytes(sst.bytes);
  globals.append(BiffId.ExtSST, encodeExtSst(sst.positions, sstStart));
  // The theme the `XFExt` and `CFEx` colours name, after the strings as Excel writes it. Without it Excel 2007+ reads
  // them against its own current theme, and a theme colour shows as another; the default one when the model has none,
  // as the XLSX writer writes it and the palette resolves it.
  const bookExt = bookExtRecord(workbookPr);
  if (bookExt !== undefined) {
    globals.append(BiffId.BookExt, bookExt);
  }
  for (const [id, payload] of themeRecords(themeXml ?? theme1Xml, themeVersion)) {
    globals.append(id, payload);
  }
  for (const [id, payload] of afterThemeRecords(workbookPr)) {
    globals.append(id, payload);
  }
  globals.append(BiffId.Eof);

  const workbook = new BiffStreamBuilder();
  const globalsBytes = globals.toUint8Array();
  workbook.appendBytes(globalsBytes);
  prepared.forEach((sheet, index) => {
    const base = workbook.position;
    workbook.patchUint32(boundSheetAt[index]!, base);
    workbook.appendBytes(sheet.write(base, styles));
  });

  unsupported.push(...workbookLosses(model), ...readLossItems(model));

  const bytes = writeCfb([
    {
      name: "Workbook",
      data:
        password === undefined
          ? workbook.toUint8Array()
          : encryptWorkbookStream(workbook.toUint8Array(), password)
    },
    ...propertySetStreams(model, what => unsupported.push(what))
  ]);
  return { bytes, unsupported };
}

/** A `Lbl` record payload, and the reason its definition was lost when it was. */
function encodeName(
  name: NameEntry,
  context: Biff8FormulaContext
): { readonly payload: Uint8Array; readonly lost?: string } {
  const builtIn = name.name.toLowerCase().startsWith("_xlnm.")
    ? builtInNameCode(name.name.slice("_xlnm.".length))
    : undefined;
  let lost: string | undefined;
  let rgce: Uint8Array = new Uint8Array(0);
  let extra: Uint8Array = new Uint8Array(0);
  let flags = name.hidden === true ? 0x0001 : 0;
  if (name.macro === true) {
    // A function Excel 97–2003 has no id for: a hidden macro name the call goes through, with no definition.
    flags = 0x0001 | 0x0002 | 0x0008;
  } else {
    const definition =
      name.ranges !== undefined && name.ranges.length > 0
        ? name.ranges.length === 1
          ? name.ranges[0]
          : `(${name.ranges.join(",")})`
        : (name.formulaExpression ?? name.rawText);
    if (isLambdaParameter(name.name)) {
      lost = "LET/LAMBDA parameter name";
    } else if (definition !== undefined && definition !== "") {
      try {
        const encoded = encodeBiff8Formula(
          definition.startsWith("=") ? definition.slice(1) : definition,
          {
            ptg: {
              ...context.ptg,
              ...(name.localSheetId === undefined ? {} : { sheetIndex: name.localSheetId })
            },
            addins: context.addins
          },
          `name ${name.name}`,
          "name"
        );
        rgce = encoded.rgce;
        extra = encoded.extra;
      } catch (cause) {
        lost = `defined name definition (${cause instanceof Error ? ((cause as { reason?: string }).reason ?? cause.message) : "not expressible in BIFF8"})`;
      }
    } else if (name.kind === "opaque") {
      lost = "opaque defined name definition";
    }
  }
  if (builtIn !== undefined) {
    flags |= 0x0020;
  }
  const text = builtIn === undefined ? name.name.slice(0, MAX_NAME) : String.fromCharCode(builtIn);
  if (builtIn === undefined && name.name.length > MAX_NAME) {
    lost = `name longer than ${MAX_NAME} characters, cut to fit`;
  }
  const payload = concatUint8Arrays([
    new BinaryWriter()
      .writeUint16(flags)
      .writeUint8(0) // chKey
      .writeUint8(text.length)
      .writeUint16(rgce.length)
      .writeUint16(0) // reserved
      .writeUint16(name.localSheetId === undefined ? 0 : name.localSheetId + 1)
      .writeZeros(4)
      .toUint8Array(),
    xlUnicodeStringNoCch(text),
    rgce,
    extra
  ]);
  return lost === undefined ? { payload } : { payload, lost };
}

/** `WriteAccess`: the user name, padded with spaces to the record's fixed 112 bytes. */
function writeAccess(user: string): Uint8Array {
  const name = xlUnicodeString(user.slice(0, 54));
  const bytes = new Uint8Array(112).fill(0x20);
  bytes.set(name.subarray(0, Math.min(name.length, 112)));
  return bytes;
}

function u16(value: number): Uint8Array {
  return new BinaryWriter().writeUint16(value).toUint8Array();
}

function clampWord(value: number): number {
  return Math.max(0, Math.min(0xffff, Math.round(value)));
}

/**
 * The position among `worksheets` of the sheet at tab position `tab`, or of the nearest `eligible` worksheet to it.
 *
 * `activeTab` and `firstSheet` count the tab bar, chartsheets included, and this format is written without the
 * chartsheets — so a position is read through `model.sheets`, the tab order, rather than used as a worksheet index.
 * Used as one, a chartsheet before the active sheet made its neighbour active. A position this format cannot open on —
 * a chartsheet's, or for the active tab a hidden worksheet's — gives way to the next eligible worksheet after it, or
 * the last before it, which is the tab Excel shows when a sheet is gone.
 */
function worksheetAtTab(
  model: WorkbookModel,
  worksheets: NonNullable<WorkbookModel["worksheets"]>,
  tab: number,
  eligible: (worksheet: NonNullable<WorkbookModel["worksheets"]>[number]) => boolean
): number {
  const tabs: readonly unknown[] = model.sheets?.length ? model.sheets : worksheets;
  const indexAt = (at: number): number => {
    const index = worksheets.indexOf(tabs[at] as never);
    return index >= 0 && eligible(worksheets[index]!) ? index : -1;
  };
  const at = nearest(
    Math.min(tab, Math.max(0, tabs.length - 1)),
    tabs.length,
    at => indexAt(at) >= 0
  );
  return Math.max(0, indexAt(at));
}
