/**
 * Converting SpreadsheetML's R1C1 formulas (`ss:Formula="=SUM(R[-2]C:R[-1]C)"`) and references to A1 notation.
 *
 * The formula module does not have a converter to reuse: its R1C1 support resolves a reference *at evaluation time*
 * (`INDIRECT(…, FALSE)`), relative to the evaluating cell, and produces values rather than text. Converting text needs
 * the scan below, which leaves everything that is not a reference exactly as written.
 *
 * A reference is `R`/`C` with an absolute index (`R2`), a relative offset in brackets (`R[-1]`) or nothing (the
 * current row or column), as a cell (`R2C3`), a whole row (`R2`, `R[1]:R[3]`) or a whole column (`C2`). It is
 * recognised only where an identifier could start — not inside a string literal, a quoted sheet name, a function name
 * (`ROUND(`), a defined name (`Rate`) or after a `.` — and only when it is not followed by more identifier characters
 * or `(`. Absolute indices become `$` references; relative ones are resolved against the cell the formula belongs to.
 * A relative reference that leaves the grid wraps around, as Excel's own conversion does. An absolute index outside
 * the grid (`R0C1`, `C20000`) refers to no cell: it becomes `#REF!`, and `onInvalid` is told the reference as written.
 *
 * Brackets that do not belong to a reference — a structured reference (`Tbl[[#This Row],[Amount]]`), an external
 * workbook index (`[1]Sheet1!R1C1`) — are copied through whole, with the `'` escapes structured references use, so
 * a column named `Rate` or `C2` inside them is not converted.
 */

import { encodeCol } from "@excel/utils/address";

const MAX_ROW = 1048576;
const MAX_COL = 16384;

const REFERENCE =
  /(?:R(\[[-+]?\d+\]|\d+)?C(\[[-+]?\d+\]|\d+)?|R(\[[-+]?\d+\]|\d+)?|C(\[[-+]?\d+\]|\d+)?)(?![A-Za-z0-9_.(])/iy;

/** Convert an R1C1 formula or reference to A1, relative to the 1-based cell `row`, `col`. */
export function r1c1ToA1(
  formula: string,
  row: number,
  col: number,
  onInvalid?: (reference: string) => void
): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      // A string literal or a quoted sheet name; a doubled quote is an escaped one.
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "[") {
      const end = closingBracket(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (/[A-Za-z_\\]/.test(ch)) {
      const prev = i > 0 ? formula[i - 1]! : "";
      if (!/[A-Za-z0-9_.]/.test(prev) && (ch === "R" || ch === "r" || ch === "C" || ch === "c")) {
        REFERENCE.lastIndex = i;
        const match = REFERENCE.exec(formula);
        if (match && match[0].length > 0) {
          let converted = convertReference(match, row, col);
          let written = match[0];
          let end = i + match[0].length;
          // A whole-row or whole-column range (`R2:R4`, `C[-1]:C`) is one reference, not two.
          if (converted.kind !== "cell" && formula[end] === ":") {
            REFERENCE.lastIndex = end + 1;
            const second = REFERENCE.exec(formula);
            const other = second ? convertReference(second, row, col) : undefined;
            if (second && other?.kind === converted.kind) {
              converted = {
                kind: converted.kind,
                text: `${converted.part}:${other.part}`,
                part: ""
              };
              written += `:${second[0]}`;
              end += 1 + second[0].length;
            }
          }
          if (converted.text.includes("#REF!")) {
            onInvalid?.(written);
            converted = { kind: converted.kind, text: "#REF!", part: "" };
          }
          out += converted.text;
          i = end;
          continue;
        }
      }
      // An identifier: copied whole, so a reference cannot start inside it.
      let j = i + 1;
      while (j < formula.length && /[A-Za-z0-9_.\\]/.test(formula[j]!)) {
        j++;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

interface Converted {
  readonly kind: "cell" | "row" | "col";
  readonly text: string;
  /** For a row or column, the one index (`$2`, `B`), which a range joins. */
  readonly part: string;
}

function convertReference(match: RegExpExecArray, row: number, col: number): Converted {
  const text = match[0];
  if (match[1] !== undefined || match[2] !== undefined || /^R(?:\[[-+]?\d+\]|\d+)?C/i.test(text)) {
    return { kind: "cell", text: `${colPart(match[2], col)}${rowPart(match[1], row)}`, part: "" };
  }
  if (/^R/i.test(text)) {
    const r = rowPart(match[3], row);
    return { kind: "row", text: `${r}:${r}`, part: r };
  }
  const c = colPart(match[4], col);
  return { kind: "col", text: `${c}:${c}`, part: c };
}

/** The end of the bracketed run starting at `open`: past its matching `]`, or the end of the formula. */
function closingBracket(formula: string, open: number): number {
  let depth = 0;
  for (let i = open; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === "'") {
      i++;
    } else if (ch === "[") {
      depth++;
    } else if (ch === "]") {
      depth--;
      if (depth === 0) {
        return i + 1;
      }
    }
  }
  return formula.length;
}

function rowPart(index: string | undefined, base: number): string {
  if (index === undefined) {
    return String(base);
  }
  if (index.startsWith("[")) {
    return String(wrap(base + Number(index.slice(1, -1)), MAX_ROW));
  }
  const n = Number(index);
  return n >= 1 && n <= MAX_ROW ? `$${n}` : "#REF!";
}

function colPart(index: string | undefined, base: number): string {
  if (index === undefined) {
    return encodeCol(base - 1);
  }
  if (index.startsWith("[")) {
    return encodeCol(wrap(base + Number(index.slice(1, -1)), MAX_COL) - 1);
  }
  const n = Number(index);
  return n >= 1 && n <= MAX_COL ? `$${encodeCol(n - 1)}` : "#REF!";
}

function wrap(value: number, max: number): number {
  return ((((value - 1) % max) + max) % max) + 1;
}
