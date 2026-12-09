/**
 * The workbook and calculation settings BIFF8 states in records of their own, and the `<workbookPr>` and `<calcPr>`
 * attributes each is.
 *
 * Only the epoch is a field of the workbook model; the rest are attributes an XLSX read keeps as the file spelt them
 * (`@excel/core/kept-attributes`), and the calculation's iteration is `calcProperties`. This writer used to write each
 * record at Excel's default and its reader to skip them, so a workbook that iterates came back from an XLS without
 * iterating — with nothing reported — and a backup flag, a manual calculation mode or a code name went the same way.
 *
 * The globals hold `Backup`, `HideObj`, `Precision`, `RefreshAll`, `BookBool` and `CodeName`; every sheet holds the
 * calculation records (`CalcCount`, `CalcMode`, `RefMode`, `Iteration`, `Delta`, `CalcSaveRecalc`), Excel writing the
 * workbook's settings into each, and its own reading them from the first.
 */
import { keepAttributes, type KeptAttributes } from "@excel/core/kept-attributes";
import { readXlUnicodeString, type BiffCursor } from "@excel/xls/biff/reader";
import { BiffId } from "@excel/xls/biff/record-ids";
import { xlUnicodeString } from "@excel/xls/biff/writer";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** The settings read from a workbook's records, as the attributes and fields an XLSX read gives them. */
export interface XlsBookSettings {
  /** `<workbookPr>` attributes. */
  readonly workbookPr: Record<string, string>;
  /** `<calcPr>` attributes, besides those {@link calc} holds. */
  readonly calcPr: Record<string, string>;
  /** `calcProperties`' iteration, when the workbook iterates. */
  calc?: { iterate: true; iterateCount: number; iterateDelta: number };
}

/** A new, empty {@link XlsBookSettings}, for a reader to fill. */
export function createBookSettings(): XlsBookSettings {
  return { workbookPr: {}, calcPr: {} };
}

/** `HideObj`'s codes, as `<workbookPr showObjects>` spells them. */
const SHOW_OBJECTS: readonly string[] = ["all", "placeholders", "none"];
/** `BookBool`'s `grUpdateLinks` codes ([MS-XLS] 2.4.22), as `<workbookPr updateLinks>` spells them. */
const UPDATE_LINKS: readonly string[] = ["userSet", "never", "always"];
/** `CalcMode`'s codes, as `<calcPr calcMode>` spells them: -1 is automatic except tables. */
const CALC_MODES: Readonly<Record<number, string>> = {
  0: "manual",
  1: "auto",
  [-1]: "autoNoTable"
};

/**
 * `BookBool`'s `fHideBorderUnselLists`: bit 7, where Excel for Mac puts it — an XLSX with `showBorderUnselectedTables="0"`
 * saved by Excel as XLS sets `0x0080`, nothing else. [MS-XLS] 2.4.22's diagram puts an unused bit before it, which would
 * make it bit 8, and Excel reads bit 8 as nothing.
 */
const HIDE_BORDER_UNSELECTED_LISTS = 0x0080;

const flag = (set: boolean): string => (set ? "1" : "0");

/**
 * Read `record`, when it is one of the globals' settings, into `settings`; `false` when it is not one. `CodeName` is
 * BIFF8's alone, and its string BIFF8's spelling.
 */
export function readGlobalsSetting(
  id: number,
  cursor: BiffCursor,
  settings: XlsBookSettings
): boolean {
  const book = settings.workbookPr;
  switch (id) {
    case BiffId.Backup:
      book.backupFile = flag(cursor.u16() !== 0);
      return true;
    case BiffId.HideObj: {
      const value = SHOW_OBJECTS[cursor.u16()];
      if (value !== undefined) {
        book.showObjects = value;
      }
      return true;
    }
    case BiffId.RefreshAll:
      book.refreshAllConnections = flag(cursor.u16() !== 0);
      return true;
    case BiffId.BookBool: {
      const bits = cursor.u16();
      book.saveExternalLinkValues = flag((bits & 0x0001) === 0); // fNoSaveSup
      const links = UPDATE_LINKS[(bits >>> 5) & 3];
      if (links !== undefined) {
        book.updateLinks = links;
      }
      book.showBorderUnselectedTables = flag((bits & HIDE_BORDER_UNSELECTED_LISTS) === 0);
      return true;
    }
    case BiffId.CodeName: {
      const name = readXlUnicodeString(cursor);
      if (name !== "") {
        book.codeName = name;
      }
      return true;
    }
    case BiffId.Precision:
      settings.calcPr.fullPrecision = flag(cursor.u16() !== 0);
      return true;
    case BiffId.BookExt: {
      cursor.skip(FRT_HEADER);
      const size = cursor.u32();
      const bits = cursor.u32();
      book.hidePivotFieldList = flag((bits & 0x02) !== 0);
      book.filterPrivacy = flag((bits & 0x04) !== 0);
      // `grbit1` and `grbit2` are there only when the record is long enough to hold them.
      if (size >= BOOK_EXT_SIZE - 1) {
        const grbit1 = cursor.u8();
        book.promptedSolutions = flag((grbit1 & 0x01) !== 0);
        book.showInkAnnotation = flag((grbit1 & 0x02) !== 0);
      }
      if (size >= BOOK_EXT_SIZE) {
        const grbit2 = cursor.u8();
        book.publishItems = flag((grbit2 & 0x02) !== 0);
        book.showPivotChartFilter = flag((grbit2 & 0x04) !== 0);
      }
      return true;
    }
    case BiffId.CompressPictures:
      cursor.skip(FRT_HEADER);
      book.autoCompressPictures = flag(cursor.u32() !== 0);
      return true;
    case BiffId.Compat12:
      cursor.skip(FRT_HEADER);
      book.checkCompatibility = flag(cursor.u32() === 0); // fNoCompatChk
      return true;
    case BiffId.ForceFullCalculation:
      cursor.skip(FRT_HEADER);
      if (cursor.u32() !== 0) {
        settings.calcPr.forceFullCalc = "1";
      }
      return true;
    case BiffId.MTRSettings: {
      cursor.skip(FRT_HEADER);
      settings.calcPr.concurrentCalc = flag(cursor.u32() !== 0);
      const userSet = cursor.u32() !== 0;
      const threads = cursor.u32();
      if (userSet) {
        settings.calcPr.concurrentManualCount = String(threads);
      }
      return true;
    }
    default:
      return false;
  }
}

/** A future record's `FrtHeader`: its own id, `grbitFrt` and eight reserved bytes ([MS-XLS] 2.5.135). */
const FRT_HEADER = 12;
/** `BookExt`'s `cb` as Excel writes it: the header, the size, the flags and both optional flag bytes. */
const BOOK_EXT_SIZE = 22;

/** A future record's payload: its `FrtHeader`, then `body`. */
function frt(id: number, body: BinaryWriter): Uint8Array {
  return concatUint8Arrays([
    new BinaryWriter().writeUint16(id).writeUint16(0).writeZeros(8).toUint8Array(),
    body.toUint8Array()
  ]);
}

/** The calculation records of a sheet substream, as read into {@link readSheetCalcSetting}. */
export interface XlsSheetCalc {
  mode?: number;
  count?: number;
  refA1?: boolean;
  iterate?: boolean;
  delta?: number;
  saveRecalc?: boolean;
}

/** Read `record`, when it is one of a sheet's calculation records, into `calc`; `false` when it is not one. */
export function readSheetCalcSetting(id: number, cursor: BiffCursor, calc: XlsSheetCalc): boolean {
  switch (id) {
    case BiffId.CalcMode:
      calc.mode = cursor.i16();
      return true;
    case BiffId.CalcCount:
      calc.count = cursor.u16();
      return true;
    case BiffId.RefMode:
      calc.refA1 = cursor.u16() !== 0;
      return true;
    case BiffId.Iteration:
      calc.iterate = cursor.u16() !== 0;
      return true;
    case BiffId.Delta:
      calc.delta = cursor.f64();
      return true;
    case BiffId.CalcSaveRecalc:
      calc.saveRecalc = cursor.u16() !== 0;
      return true;
    default:
      return false;
  }
}

/** `calc`, the first sheet's calculation records, put into `settings`. */
export function applySheetCalc(settings: XlsBookSettings, calc: XlsSheetCalc): void {
  const mode = calc.mode === undefined ? undefined : CALC_MODES[calc.mode];
  if (mode !== undefined) {
    settings.calcPr.calcMode = mode;
  }
  if (calc.refA1 !== undefined) {
    settings.calcPr.refMode = calc.refA1 ? "A1" : "R1C1";
  }
  if (calc.saveRecalc !== undefined) {
    settings.calcPr.calcOnSave = flag(calc.saveRecalc);
  }
  // The count and the delta only mean anything when iteration is on, as the XLSB reader reads them.
  if (calc.iterate === true) {
    settings.calc = {
      iterate: true,
      iterateCount: calc.count ?? 100,
      iterateDelta: calc.delta ?? 0.001
    };
  }
}

/** The attributes of `settings` an XLSX read would keep: those off their schema default. */
export function keptBookSettings(settings: XlsBookSettings): {
  readonly workbookPr?: KeptAttributes;
  readonly calcPr?: KeptAttributes;
} {
  return {
    workbookPr:
      keepAttributes(settings.workbookPr, new Set(), KEPT_ATTRIBUTE_DEFAULTS.workbookPr) ?? {},
    calcPr: keepAttributes(settings.calcPr, new Set(), KEPT_ATTRIBUTE_DEFAULTS.calcPr) ?? {}
  };
}

/** The `<workbookPr>` attributes the globals' records hold, which an XLS write therefore does not report as lost. */
export const XLS_WORKBOOK_PROPERTIES_HELD: ReadonlySet<string> = new Set([
  "backupFile",
  "showObjects",
  "refreshAllConnections",
  "saveExternalLinkValues",
  "updateLinks",
  "showBorderUnselectedTables",
  "codeName",
  "hidePivotFieldList",
  "filterPrivacy",
  "promptedSolutions",
  "showInkAnnotation",
  "publishItems",
  "showPivotChartFilter",
  "autoCompressPictures",
  "checkCompatibility"
]);

/** The `<calcPr>` attributes the calculation records hold. */
export const XLS_CALC_PROPERTIES_HELD: ReadonlySet<string> = new Set([
  "fullPrecision",
  "calcMode",
  "refMode",
  "calcOnSave",
  "forceFullCalc",
  "concurrentCalc",
  "concurrentManualCount"
]);

function bookFlag(
  kept: KeptAttributes | undefined,
  tag: "workbookPr" | "calcPr",
  name: string
): boolean {
  return parseXsdBoolean(kept?.[name] ?? KEPT_ATTRIBUTE_DEFAULTS[tag]![name]) === true;
}

const u16 = (value: number): Uint8Array => new BinaryWriter().writeUint16(value).toUint8Array();

/** The globals' settings records, in the order Excel writes them, from what the workbook keeps. */
export function globalsSettingRecords(
  workbookPr: KeptAttributes | undefined,
  calcPr: KeptAttributes | undefined,
  date1904: boolean
): readonly (readonly [number, Uint8Array])[] {
  const showObjects = SHOW_OBJECTS.indexOf(workbookPr?.showObjects ?? "all");
  const updateLinks = UPDATE_LINKS.indexOf(workbookPr?.updateLinks ?? "userSet");
  const bookBool =
    (bookFlag(workbookPr, "workbookPr", "saveExternalLinkValues") ? 0 : 0x0001) |
    ((updateLinks < 0 ? 0 : updateLinks) << 5) |
    (bookFlag(workbookPr, "workbookPr", "showBorderUnselectedTables")
      ? 0
      : HIDE_BORDER_UNSELECTED_LISTS);
  return [
    [BiffId.Backup, u16(bookFlag(workbookPr, "workbookPr", "backupFile") ? 1 : 0)],
    [BiffId.HideObj, u16(showObjects < 0 ? 0 : showObjects)],
    [BiffId.Date1904, u16(date1904 ? 1 : 0)],
    [BiffId.Precision, u16(bookFlag(calcPr, "calcPr", "fullPrecision") ? 1 : 0)],
    [BiffId.RefreshAll, u16(bookFlag(workbookPr, "workbookPr", "refreshAllConnections") ? 1 : 0)],
    [BiffId.BookBool, u16(bookBool)]
  ];
}

/** The globals' `CodeName`, which goes after `TabId`, or `undefined` when the workbook has none. */
export function codeNameRecord(codeName: string | undefined): Uint8Array | undefined {
  return codeName === undefined || codeName === "" ? undefined : xlUnicodeString(codeName);
}

/** A sheet's calculation records, in the order Excel writes them, from the workbook's settings. */
export function sheetCalcRecords(
  calcPr: KeptAttributes | undefined,
  calc:
    | { readonly iterate?: boolean; readonly iterateCount?: number; readonly iterateDelta?: number }
    | undefined
): readonly (readonly [number, Uint8Array])[] {
  const mode = calcPr?.calcMode === "manual" ? 0 : calcPr?.calcMode === "autoNoTable" ? -1 : 1;
  return [
    [BiffId.CalcCount, u16(calc?.iterateCount ?? 100)],
    [BiffId.CalcMode, u16(mode & 0xffff)],
    [BiffId.RefMode, u16(calcPr?.refMode === "R1C1" ? 0 : 1)],
    [BiffId.Iteration, u16(calc?.iterate === true ? 1 : 0)],
    [BiffId.Delta, new BinaryWriter().writeFloat64(calc?.iterateDelta ?? 0.001).toUint8Array()],
    [BiffId.CalcSaveRecalc, u16(bookFlag(calcPr, "calcPr", "calcOnSave") ? 1 : 0)]
  ];
}

/**
 * The calculation's future records, which go before `Country`: `MTRSettings` and `ForceFullCalculation`. Each only where
 * the workbook states something other than what its absence says.
 */
export function calcFrtRecords(
  calcPr: KeptAttributes | undefined
): readonly (readonly [number, Uint8Array])[] {
  const records: [number, Uint8Array][] = [];
  const threads = Number(calcPr?.concurrentManualCount);
  const userSet = Number.isInteger(threads) && threads > 0;
  const concurrent = bookFlag(calcPr, "calcPr", "concurrentCalc");
  if (userSet || !concurrent) {
    records.push([
      BiffId.MTRSettings,
      frt(
        BiffId.MTRSettings,
        new BinaryWriter()
          .writeUint32(concurrent ? 1 : 0)
          .writeUint32(userSet ? 1 : 0)
          .writeUint32(userSet ? threads : 1)
      )
    ]);
  }
  if (parseXsdBoolean(calcPr?.forceFullCalc) === true) {
    records.push([
      BiffId.ForceFullCalculation,
      frt(BiffId.ForceFullCalculation, new BinaryWriter().writeUint32(1))
    ]);
  }
  return records;
}

/** `BookExt`, which goes before `Theme`, where the workbook states one of its flags off its default. */
export function bookExtRecord(workbookPr: KeptAttributes | undefined): Uint8Array | undefined {
  const on = (name: string): boolean => bookFlag(workbookPr, "workbookPr", name);
  const bits = (on("hidePivotFieldList") ? 0x02 : 0) | (on("filterPrivacy") ? 0x04 : 0);
  const grbit1 = (on("promptedSolutions") ? 0x01 : 0) | (on("showInkAnnotation") ? 0x02 : 0);
  const grbit2 = (on("publishItems") ? 0x02 : 0) | (on("showPivotChartFilter") ? 0x04 : 0);
  if (bits === 0 && grbit1 === 0x02 && grbit2 === 0) {
    return undefined;
  }
  return frt(
    BiffId.BookExt,
    new BinaryWriter()
      .writeUint32(BOOK_EXT_SIZE)
      .writeUint32(bits)
      .writeUint8(grbit1)
      .writeUint8(grbit2)
  );
}

/** `CompressPictures` and `Compat12`, which go after `Theme`, where the workbook states them off their defaults. */
export function afterThemeRecords(
  workbookPr: KeptAttributes | undefined
): readonly (readonly [number, Uint8Array])[] {
  const records: [number, Uint8Array][] = [];
  if (!bookFlag(workbookPr, "workbookPr", "autoCompressPictures")) {
    records.push([
      BiffId.CompressPictures,
      frt(BiffId.CompressPictures, new BinaryWriter().writeUint32(0))
    ]);
  }
  if (bookFlag(workbookPr, "workbookPr", "checkCompatibility")) {
    records.push([BiffId.Compat12, frt(BiffId.Compat12, new BinaryWriter().writeUint32(0))]);
  }
  return records;
}
