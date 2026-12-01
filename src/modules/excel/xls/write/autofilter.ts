/**
 * Autofilters: `AutoFilterInfo` (the number of columns the filter spans), an `AutoFilter` record per filtered
 * column, `FilterMode` when a criterion is applied, a drop-down shape per column in the drawing, and the sheet's
 * hidden `_FilterDatabase` name, which is where BIFF8 keeps the range ([MS-XLS] 2.4.8, 2.4.6, 2.4.120).
 *
 * The criteria arrive as the XML an XLSX read kept (`autoFilterCriteria`), exactly as the XLSB writer takes them —
 * see `xlsb/filter-criteria.ts`. BIFF8's `AutoFilter` holds at most two comparisons joined by AND or OR, or a top-N,
 * so a `<customFilters>`, a `<top10>` and a `<filters>` of at most two values (an OR of equalities) are written;
 * everything Excel 2007 added (more than two values, dates, colours, icons, dynamic filters) needs `AutoFilter12`
 * and is reported instead.
 */
import type { WorksheetModel } from "@excel/core/worksheet";
import { isCompressible, xlUnicodeStringNoCch } from "@excel/xls/biff/writer";
import { BIFF8_MAX_COLUMNS, BIFF8_MAX_ROWS } from "@excel/xls/formula/ptg-encode";
import { escherProperties, ftCmo, type DrawingShape } from "@excel/xls/write/drawing";
import { tryDecodeRange, type BiffRange } from "@excel/xlsb/binary";
import {
  childrenNamed,
  CUSTOM_FILTER_OPERATOR,
  localName,
  parseFilterCriteria
} from "@excel/xlsb/filter-criteria";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";
import type { XmlElement } from "@xml/types";

/** A sheet's autofilter, visited. */
export interface PreparedAutoFilter {
  readonly range: BiffRange;
  /** `AutoFilter` payloads, one per column with a criterion. */
  readonly columns: readonly Uint8Array[];
  /** One drop-down per column of the range, for the drawing. */
  readonly shapes: readonly DrawingShape[];
}

/** The sheet's autofilter, or `undefined` when it has none (or none on the BIFF8 grid). */
export function prepareAutoFilter(
  worksheet: WorksheetModel,
  lose: (what: string) => void
): PreparedAutoFilter | undefined {
  const range = filterRange(worksheet.autoFilter);
  if (range === undefined) {
    return undefined;
  }
  if (range.lastRow >= BIFF8_MAX_ROWS || range.lastColumn >= BIFF8_MAX_COLUMNS) {
    lose("autofilter beyond the edge of an .xls sheet");
    return undefined;
  }
  const columns: Uint8Array[] = [];
  const xml = (worksheet as { autoFilterCriteria?: { xml?: string } }).autoFilterCriteria?.xml;
  if (xml !== undefined && xml.trim() !== "") {
    const root = parseFilterCriteria(xml);
    if (root === undefined) {
      lose("autofilter criteria (unreadable)");
    }
    for (const column of root === undefined ? [] : childrenNamed(root, "filterColumn")) {
      const colId = Number(column.attributes.colId ?? 0);
      const criterion = column.children.find(
        (child): child is XmlElement => child.type === "element"
      );
      const payload =
        criterion === undefined || colId + range.firstColumn > range.lastColumn
          ? undefined
          : columnPayload(colId, criterion);
      if (payload === undefined) {
        lose(
          `autofilter criterion on column ${colId + 1} (${criterion === undefined ? "empty" : localName(criterion)} has no BIFF8 form)`
        );
      } else {
        columns.push(payload);
      }
    }
  }
  const shapes: DrawingShape[] = [];
  for (let column = range.firstColumn; column <= range.lastColumn; column++) {
    shapes.push(dropDown(range.firstRow, column));
  }
  return { range, columns, shapes };
}

/** The range an autofilter covers, zero-based. */
export function filterRange(filter: WorksheetModel["autoFilter"]): BiffRange | undefined {
  if (filter === undefined || filter === null) {
    return undefined;
  }
  if (typeof filter === "string") {
    return tryDecodeRange(filter);
  }
  const from = corner(filter.from);
  const to = corner(filter.to);
  return from === undefined || to === undefined
    ? undefined
    : {
        firstRow: Math.min(from.row, to.row),
        firstColumn: Math.min(from.column, to.column),
        lastRow: Math.max(from.row, to.row),
        lastColumn: Math.max(from.column, to.column)
      };
}

/** One end of a `{ from, to }` filter, zero-based. */
function corner(
  end: string | { row: number; col: number }
): { row: number; column: number } | undefined {
  if (typeof end === "string") {
    const range = tryDecodeRange(end);
    return range === undefined ? undefined : { row: range.firstRow, column: range.firstColumn };
  }
  return { row: end.row - 1, column: end.col - 1 };
}

/** The `AutoFilter` payload for one column's criterion, or `undefined` when BIFF8 cannot hold it. */
function columnPayload(colId: number, criterion: XmlElement): Uint8Array | undefined {
  let flags = 0;
  let conditions: readonly { operator: number; value: string }[];
  switch (localName(criterion)) {
    case "customFilters": {
      conditions = childrenNamed(criterion, "customFilter").map(filter => ({
        operator: CUSTOM_FILTER_OPERATOR[filter.attributes.operator ?? "equal"] ?? 2,
        value: filter.attributes.val ?? ""
      }));
      flags |= criterion.attributes.and === "1" || criterion.attributes.and === "true" ? 0 : 1;
      break;
    }
    case "filters": {
      if (
        criterion.attributes.blank === "1" ||
        childrenNamed(criterion, "dateGroupItem").length > 0
      ) {
        return undefined;
      }
      conditions = childrenNamed(criterion, "filter").map(filter => ({
        operator: 2,
        value: filter.attributes.val ?? ""
      }));
      flags |= 1; // OR
      if (conditions.length >= 1) {
        flags |= 0x04;
      }
      if (conditions.length === 2) {
        flags |= 0x08;
      }
      break;
    }
    case "top10": {
      const count = Math.trunc(Number(criterion.attributes.val ?? 10));
      if (!(count >= 1 && count <= 500)) {
        return undefined;
      }
      flags |= 0x10;
      flags |= criterion.attributes.top === "0" || criterion.attributes.top === "false" ? 0 : 0x20;
      flags |=
        criterion.attributes.percent === "1" || criterion.attributes.percent === "true" ? 0x40 : 0;
      flags |= count << 7;
      const threshold = Number(criterion.attributes.filterVal);
      return concatUint8Arrays([
        new BinaryWriter().writeUint16(colId).writeUint16(flags).toUint8Array(),
        Number.isFinite(threshold) ? numberDoper(4, threshold) : new Uint8Array(10),
        new Uint8Array(10)
      ]);
    }
    default:
      return undefined;
  }
  if (conditions.length === 0 || conditions.length > 2) {
    return undefined;
  }
  const dopers: Uint8Array[] = [];
  const strings: Uint8Array[] = [];
  for (const condition of conditions) {
    const numeric = condition.value !== "" && Number.isFinite(Number(condition.value));
    if (numeric) {
      dopers.push(numberDoper(condition.operator, Number(condition.value)));
    } else {
      if (condition.value.length > 255) {
        return undefined;
      }
      dopers.push(
        new BinaryWriter()
          .writeUint8(6)
          .writeUint8(condition.operator)
          .writeUint32(0)
          .writeUint8(condition.value.length)
          .writeUint8(isCompressible(condition.value) ? 0 : 1)
          .writeUint8(0)
          .writeUint8(0)
          .toUint8Array()
      );
      strings.push(xlUnicodeStringNoCch(condition.value));
    }
  }
  while (dopers.length < 2) {
    dopers.push(new Uint8Array(10));
  }
  return concatUint8Arrays([
    new BinaryWriter().writeUint16(colId).writeUint16(flags).toUint8Array(),
    ...dopers,
    ...strings
  ]);
}

function numberDoper(operator: number, value: number): Uint8Array {
  return new BinaryWriter().writeUint8(4).writeUint8(operator).writeFloat64(value).toUint8Array();
}

/** The drop-down button Excel draws on a filtered column's header: a combo box object ([MS-XLS] 2.5.147). */
function dropDown(row: number, column: number): DrawingShape {
  return {
    shapeType: 201,
    properties: escherProperties([
      [0x007f, 0x01040104], // locked against grouping, selection, text edit
      [0x00bf, 0x00080008],
      [0x01ff, 0x00080000], // no line
      [0x03bf, 0x00020000] // not printed
    ]),
    anchor: {
      col1: column,
      dx1: 0,
      row1: row,
      dy1: 0,
      col2: Math.min(BIFF8_MAX_COLUMNS - 1, column + 1),
      dx2: 0,
      row2: Math.min(BIFF8_MAX_ROWS - 1, row + 1),
      dy2: 0
    },
    obj: id =>
      concatUint8Arrays([
        ftCmo(0x14, id, 0x2101), // fLocked | fUIObj (an autofilter's) | fRecalcObjAlways
        // `FtSbs`: the scroll bar data a combo box carries, unused here.
        new BinaryWriter().writeUint16(0x000c).writeUint16(0x0014).writeZeros(20).toUint8Array(),
        // `FtLbsData` with the auto-filter marker length 0x1FEE, no formula, then `LbsDropData` (combo, 8 lines,
        // an empty string padded to even length).
        new BinaryWriter()
          .writeUint16(0x0013)
          .writeUint16(0x1fee)
          .writeUint16(0) // cbFmla
          .writeUint16(0) // cLines
          .writeUint16(0) // iSel
          .writeUint16(0x0301) // flags: fUseCB, fValidPlex, lct = autofilter
          .writeUint16(0) // idEdit
          .writeUint16(0x0002) // wStyle: simple drop-down
          .writeUint16(8) // cLine
          .writeUint16(0) // dxMin
          .writeUint16(0)
          .writeUint8(0)
          .writeUint8(0)
          .toUint8Array(),
        new Uint8Array(4) // FtEnd
      ])
  };
}
