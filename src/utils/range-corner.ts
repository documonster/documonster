/**
 * The second corner of a range in formula text, after its `:` — shared by the formula tokenizer and the light scanner
 * the writers use (`excel/utils/spill-scan.ts`), which must read an external reference to the same length. At Layer 0
 * so the scanner needs nothing of the formula module: a bundle that only writes a workbook carries none of it.
 */

/** What a range's first corner is: a cell (`$A$1`), a whole column (`$A`) or a whole row (`$1`). */
export function cornerKind(text: string): "cell" | "column" | "row" | undefined {
  return /^\$?[A-Za-z]+\$?\d+$/.test(text)
    ? "cell"
    : /^\$?[A-Za-z]+$/.test(text)
      ? "column"
      : /^\$?\d+$/.test(text)
        ? "row"
        : undefined;
}

/** Where a range's second corner, of `kind`, that starts at `from` ends; `undefined` when there is none there. */
export function rangeCornerEnd(
  text: string,
  from: number,
  length: number,
  kind: "cell" | "column" | "row" | undefined
): number | undefined {
  if (kind === undefined) {
    return undefined;
  }
  let at = from;
  if (at < length && text[at] === "$") {
    at++;
  }
  if (kind !== "row") {
    const start = at;
    while (at < length && /[A-Za-z]/.test(text[at]!)) {
      at++;
    }
    if (at === start) {
      return undefined;
    }
    if (kind === "column") {
      return at;
    }
    if (at < length && text[at] === "$") {
      at++;
    }
  }
  const digits = at;
  while (at < length && text[at]! >= "0" && text[at]! <= "9") {
    at++;
  }
  return at > digits ? at : undefined;
}
