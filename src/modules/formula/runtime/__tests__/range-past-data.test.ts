/**
 * A range that runs past its sheet's data is read as an array of the range's full size that
 * stores only the cells holding data (`ArrayValue.fill`). Every reader has to give the answer it
 * gives when all of the range is stored, so each formula here is calculated twice over S!A1:E40:
 * once with S's data ending at row 10, column C — most of the range is then left out of the
 * array — and once with a value far below and right of it as well (and of T's), which makes
 * every cell of the ranges a stored one. The two results must be the same. The formulas and the database
 * criteria are on another sheet, so that they do not widen S.
 */
import { calculateFormulas } from "@excel/core/formula-adapter";
import { Cell, Row, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

const FORMULAS = [
  // Aggregates over cells, and over cells computed from them
  "SUM(A1:E40)",
  "SUM(A1:A40*1)",
  "SUM(A1:A40*2+1)",
  "AVERAGE(A1:A40)",
  "AVERAGE(A1:A40+1)",
  "MIN(A1:A40)",
  "MAX(A1:A40-100)",
  "PRODUCT(A1:A10, A11:A40+1)",
  "SUMSQ(A1:A40+1)",
  "COUNT(A1:E40)",
  "COUNT(A1:A40*1)",
  "COUNTA(A1:E40)",
  "COUNTBLANK(A1:E40)",
  'COUNTBLANK(IF(A1:A40>3, A1:A40, ""))',
  "AVERAGEA(A1:C40)",
  "MAXA(B1:B40)",
  "MINA(A1:E40)",
  "MEDIAN(A1:A40)",
  "MEDIAN(A1:A40*1)",
  "LARGE(A1:A40, 3)",
  "SMALL(A1:A40*1, 35)",
  "SUM(LARGE(A1:A40, {1,2,3}))",
  "STDEV(A1:A40)",
  "VAR(A1:A40+0)",
  "GEOMEAN(A1:A40+1)",
  "HARMEAN(A1:A40+1)",
  "MODE(A1:A40*1)",
  "PERCENTILE(A1:A40, 0.25)",
  "QUARTILE(A1:A40*1, 1)",
  "RANK(5, A1:A40)",
  "SUMPRODUCT(A1:A40, A1:A40)",
  "SUMPRODUCT(--(A1:A40>3))",
  'SUMPRODUCT(--(A1:A40=""))',
  'SUMPRODUCT((B1:B40="k3")*A1:A40)',
  "SUMPRODUCT(A1:C40*1)",
  "SUMX2MY2(A1:A40, A1:A40*2)",
  "SUMXMY2(A1:A40, A1:A40)",
  "SUBTOTAL(9, A1:A40)",
  "SUBTOTAL(103, A1:C40)",
  "AGGREGATE(9, 6, C1:C40)",
  "AGGREGATE(4, 6, A1:A40)",
  "CORREL(A1:A40, A1:A40*2)",
  "SLOPE(A1:A40, A1:A40)",
  "SUM(FREQUENCY(A1:A40, {2,5,8}))",
  "SUM(IFERROR(1/A1:A40, 0))",
  "SUM(IFNA(C1:C40, 0))",
  "SUM(IF(A1:A40>3, A1:A40, 0))",
  'SUM(IF(A1:A40="", 1, 0))',
  "SUM(-A1:A40)",
  "SUM(A1:A40%)",
  "SUM(--ISNUMBER(A1:E40))",
  "SUM(--ISBLANK(A1:E40))",
  "SUM(LEN(B1:B40))",
  "SUM(N(A1:A40))",
  // Hidden rows and SUBTOTAL outputs inside the range (row 3 and row 30 are hidden; D2 is a
  // SUBTOTAL), and rows of the range that are hidden past its data
  "SUBTOTAL(109, A1:A40)",
  "SUBTOTAL(9, A1:E40)",
  "AGGREGATE(9, 5, A1:A40)",
  "AGGREGATE(3, 3, A1:E40)",
  // Unions and areas on several sheets, and a range wider than the data
  "SUM((A1:A40, C1:E40))",
  "SUM((A1:A40, D1:E40, B1:B40))",
  "COUNT((A1:A40, B1:E40))",
  "LARGE((A1:A40, C1:E40), 2)",
  "LARGE((A1:A40, D1:E40), 2)",
  "SUM(S:T!A1:B40)",
  "COUNTA(S:T!A1:C40)",
  "SUMPRODUCT(S!A1:AD3*1)",
  "COUNTBLANK(S!A1:AD3)",
  'ARRAYTOTEXT(S!A1:AD2&"")',
  'MATCH("", S!A2:AD2&"", 0)',
  // Which error comes first, where the cells left out lie between stored ones
  "SUM(1/A1:E40)",
  "SUM(1/C1:E40)",
  "SUMPRODUCT(1/C1:E40)",
  "AND(1/C1:E40)",
  "MATCH(TRUE, ISERROR(1/C1:E40), 0)",
  // Criteria functions
  'SUMIF(A1:A40, ">3")',
  'SUMIF(B1:B40, "", A1:A40)',
  'COUNTIF(A1:E40, "")',
  'COUNTIFS(A1:A40, "<>", B1:B40, "k*")',
  'AVERAGEIF(A1:A40, ">=0")',
  'MAXIFS(A1:A40, B1:B40, "<>k2")',
  // Logical
  "AND(A1:A40>0)",
  "AND(A1:A40>=0)",
  "OR(A1:A40>9)",
  "OR(A1:A40=0)",
  "XOR(A1:A40>5)",
  "XOR(A1:A40<1)",
  // Lookups
  "MATCH(7, A1:A40, 0)",
  "MATCH(99, A1:A40, 0)",
  "MATCH(5.5, A1:A40, 1)",
  'MATCH("k*", B1:B40, 0)',
  "MATCH(0, A1:A40*1, 0)",
  "MATCH(FALSE, A1:A40>0, 0)",
  'VLOOKUP("k5", B1:C40, 2, FALSE)',
  'VLOOKUP("zz", B1:C40, 1, FALSE)',
  "VLOOKUP(6, A1:C40, 2, TRUE)",
  'HLOOKUP("x", A1:E40, 2, FALSE)',
  'XLOOKUP("k7", B1:B40, A1:A40)',
  'XLOOKUP(0, A1:A40*1, B1:B40, "none")',
  'XLOOKUP(5.5, A1:A40, A1:A40, "none", -1)',
  'XLOOKUP(5.5, A1:A40, A1:A40, "none", 1)',
  'XLOOKUP(0, A1:A40*1, A1:A40, "none", 0, -1)',
  'XLOOKUP(3, A1:A40, A1:A40, "none", 0, 2)',
  "XMATCH(0, A1:A40*1)",
  "XMATCH(0, A1:A40*1, 0, -1)",
  "XMATCH(20, A1:A40, 1)",
  "XMATCH(-1, A1:A40*1, -1)",
  'XMATCH("k?", B1:B40, 2)',
  'LOOKUP(2, 1/(A1:A40<>""), A1:A40)',
  "LOOKUP(6, A1:A40, B1:B40)",
  "INDEX(A1:C40, 35, 2)",
  "INDEX(A1:C40+0, 35, 2)",
  "SUM(INDEX(A1:C40, 0, 1))",
  "ROWS(A1:C40+0)",
  'COLUMNS(A1:E40&"")',
  // Array-shaped results, as text
  "ARRAYTOTEXT(A1:C40)",
  "ARRAYTOTEXT(A1:B40, 1)",
  "ARRAYTOTEXT(TRANSPOSE(A1:B40))",
  "ARRAYTOTEXT(SORT(A1:A40))",
  "ARRAYTOTEXT(SORT(A1:A40, 1, -1))",
  "ARRAYTOTEXT(SORT(A1:A40*1))",
  "ARRAYTOTEXT(SORT(B1:B40))",
  "ARRAYTOTEXT(SORTBY(B1:B40, A1:A40))",
  "ARRAYTOTEXT(SORTBY(B1:B40, A1:A40*1, -1))",
  "ARRAYTOTEXT(UNIQUE(A1:A40))",
  "ARRAYTOTEXT(UNIQUE(A1:A40, FALSE, TRUE))",
  "ARRAYTOTEXT(UNIQUE(A1:B40))",
  "ARRAYTOTEXT(FILTER(B1:B40, A1:A40>3))",
  'ARRAYTOTEXT(FILTER(A1:A40, A1:A40=""))',
  'ROWS(FILTER(A1:C40, A1:A40=""))',
  "ARRAYTOTEXT(FILTER(A1:E40, {1,0,1,0,1}))",
  "ARRAYTOTEXT(TOCOL(A1:C40, 1))",
  "ARRAYTOTEXT(TOCOL(A1:C40, 1, TRUE))",
  "ROWS(TOCOL(A1:C40))",
  "ARRAYTOTEXT(TOROW(A1:B40, 3))",
  "ARRAYTOTEXT(TAKE(A1:B40, 12))",
  "ARRAYTOTEXT(TAKE(A1:B40, -3))",
  "ARRAYTOTEXT(DROP(A1:B40, 8))",
  "ARRAYTOTEXT(DROP(A1:E40, 2, 2))",
  "ARRAYTOTEXT(CHOOSECOLS(A1:E40, 2, 5))",
  "ARRAYTOTEXT(CHOOSEROWS(A1:C40, 3, 30))",
  "ARRAYTOTEXT(VSTACK(A1:B3, A1:B40))",
  "ARRAYTOTEXT(VSTACK(A1:A40, A1:B3))",
  "ARRAYTOTEXT(VSTACK(A1:A40, A1:A40, A1:A40))",
  "ARRAYTOTEXT(LET(x, +A1:A40, VSTACK(x, x)))",
  "CORREL(A1:A40, C1:C40)",
  "CORREL(A1:A40 * 1, A1:A40 * 2)",
  "COVARIANCE.P(A1:A40, A1:A40 + 1)",
  "SUMX2PY2(A1:A40, A1:A40 * 1)",
  "CHISQ.TEST(A1:A10 + 1, A1:A10 + 2)",
  "ARRAYTOTEXT(SORT(A1:C40, 1, 1, TRUE))",
  "ARRAYTOTEXT(HSTACK(A1:A40, B1:C40))",
  "ARRAYTOTEXT(HSTACK(A1:A40, B1:C20))",
  "ARRAYTOTEXT(EXPAND(A1:B40, 42, 3, 0))",
  "ARRAYTOTEXT(WRAPROWS(A1:A40, 7))",
  "ARRAYTOTEXT(MMULT(TRANSPOSE(A1:A40*1), A1:A40*1))",
  'ARRAYTOTEXT(A1:C40="")',
  "ARRAYTOTEXT(A1:A40&B1:B40)",
  "ARRAYTOTEXT(A1:A40*{1,2})",
  "ARRAYTOTEXT(A1:E1 + A1:A40)",
  "ARRAYTOTEXT(A1:A40 + A1:A3)",
  'ARRAYTOTEXT(MAP(A1:B40, C1:D40, LAMBDA(x, y, IFERROR(x + y, "e"))))',
  "ARRAYTOTEXT(BYROW(A1:C40, LAMBDA(r, COUNTA(r))))",
  "ARRAYTOTEXT(BYCOL(A1:E40, LAMBDA(c, COUNT(c))))",
  "REDUCE(0, A1:C40, LAMBDA(a, v, IFERROR(a + v, a)))",
  "REDUCE(1, A1:A40, LAMBDA(a, v, a * 2 + LEN(v)))",
  "ARRAYTOTEXT(SCAN(0, A1:B40, LAMBDA(a, v, IFERROR(a + v, a))))",
  'ARRAYTOTEXT(SCAN("", A1:A40, LAMBDA(a, v, a & v)))',
  "ARRAYTOTEXT(A1:B40 * A1:C2)",
  "ARRAYTOTEXT(IF(A1:A40 > 3, {1,2,3}, B1:B40))",
  "ARRAYTOTEXT(IF(A1:C1 > 1, A1:A40, 0))",
  "CHISQ.TEST(IFERROR(C1:E40, 1) + 1, IFERROR(C1:E40, 1) + 2)",
  "SUMX2MY2(IFERROR(C1:E40, 0) + 1, IFERROR(C1:E40, 0) * 2)",
  'ARRAYTOTEXT(IF(A1:A40>3, "y", B1:B40))',
  "ARRAYTOTEXT(IF({1,0}, A1:A40, B1:B40))",
  'ARRAYTOTEXT(IFERROR(C1:C40, "e"))',
  "ARRAYTOTEXT(ABS(A1:A40))",
  "ARRAYTOTEXT(ROUND(A1:A40/3, {0,1}))",
  "ARRAYTOTEXT(MAP(A1:A40, LAMBDA(x, x+1)))",
  "ARRAYTOTEXT(BYROW(A1:B40, LAMBDA(r, COUNTA(r))))",
  "ARRAYTOTEXT(BYCOL(A1:E40, LAMBDA(c, COUNTA(c))))",
  "ARRAYTOTEXT(SCAN(0, A1:A40, LAMBDA(a, v, a+v)))",
  "REDUCE(0, A1:A40, LAMBDA(a, v, a+v))",
  "ARRAYTOTEXT(INDEX(A1:C40, 0, 2))",
  // Text
  "CONCAT(A1:C40)",
  'TEXTJOIN(",", TRUE, A1:C40)',
  'TEXTJOIN(",", FALSE, A1:B40)',
  'TEXTJOIN("-", FALSE, A1:A40*1)',
  // Database, financial, date, engineering
  "DSUM(A1:C40, 1, H1:H2)",
  "DCOUNTA(A1:C40, 2, H1:H2)",
  "DGET(A1:C40, 1, I1:I2)",
  "DGET(A1:C40, 2, H1:H2)",
  "DCOUNT(A1:C40, 1, J1:J2)",
  "NPV(0.1, A1:A40)",
  "IRR(A1:A40-5)",
  "FVSCHEDULE(1, A1:A40/100)",
  "NETWORKDAYS(1, 40, A1:A40)",
  "IMSUM(A1:A40)"
];

/** `formula` with its ranges on sheet S: the formulas are written over A1:E40 for brevity. */
function onSheetS(formula: string): string {
  // A range that already names its sheet keeps it; the prefix is consumed rather than looked
  // behind for, so that it cannot swallow a match.
  return formula.replace(/(^|[^!A-Z])([A-E]\d+:[A-E]\d+)\b/g, "$1S!$2");
}

function workbook(dense: boolean): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  // A: numbers with a gap; B: text with an empty string; C: numbers with an error. Row 1 is
  // also the database's header row.
  const a = [1, 2, 3, null, 5, 6, 7, 8, 9, 10];
  const b = ["k1", "k2", "k3", "", "k5", "k6", "k7", "k3", "k9", "k10"];
  a.forEach((v, i) => Cell.setValue(ws, `A${i + 1}`, v));
  b.forEach((v, i) => Cell.setValue(ws, `B${i + 1}`, v));
  for (let row = 1; row <= 10; row++) {
    Cell.setValue(ws, `C${row}`, row === 6 ? { formula: "NA()" } : row * 10);
  }
  const f = Workbook.addWorksheet(wb, "F");
  // Criteria ranges for the database functions.
  Cell.setValue(f, "H1", 1);
  Cell.setValue(f, "I1", "k1");
  Cell.setValue(f, "I2", "k5");
  Cell.setValue(f, "J1", 1);
  Cell.setValue(f, "J2", ">4");
  Row.setHidden(ws, 3, true);
  Row.setHidden(ws, 30, true);
  Cell.setValue(ws, "D2", { formula: "SUBTOTAL(9, A1:A2)" });
  // T sits between S and the formulas' sheet F, for the references spanning S:T.
  const t = Workbook.addWorksheet(wb, "T");
  Cell.setValue(t, "A1", 100);
  Cell.setValue(t, "B2", "x");
  if (dense) {
    Cell.setValue(ws, "AF60", 0);
    Cell.setValue(t, "AF60", 0);
  }
  FORMULAS.forEach((formula, i) => Cell.setValue(f, `L${i + 1}`, { formula: onSheetS(formula) }));
  calculateFormulas(wb);
  return wb;
}

describe("evaluator: a range read past its sheet's data", () => {
  it("gives every reader what it gives when all of the range is stored", () => {
    const results = [false, true].map(dense => {
      const ws = Workbook.getWorksheet(workbook(dense), "F")!;
      return FORMULAS.map((formula, i) => [formula, Cell.getResult(ws, `L${i + 1}`)] as const);
    });
    expect(results[0]).toEqual(results[1]);
  });

  it("gives what Excel gives, worked out by hand", () => {
    const ws = Workbook.getWorksheet(workbook(false), "F")!;
    const result = (formula: string) => Cell.getResult(ws, `L${FORMULAS.indexOf(formula) + 1}`);
    // A1:A10 hold 1…10 but for A4: 51. B1:B10 hold k1…k10, B4 "" and B8 "k3". C has #N/A in C6.
    expect(result("SUM(A1:A40*2+1)")).toBe(2 * 51 + 40);
    expect(result("MAX(A1:A40-100)")).toBe(-90);
    expect(result("COUNT(A1:E40)")).toBe(9 + 9 + 1);
    expect(result("COUNTBLANK(A1:E40)")).toBe(200 - 29);
    expect(result('COUNTIF(A1:E40, "")')).toBe(200 - 29);
    expect(result("MATCH(0, A1:A40*1, 0)")).toBe(4);
    expect(result("MATCH(FALSE, A1:A40>0, 0)")).toBe(4);
    expect(result("SUM(A1:E40)")).toEqual({ error: "#N/A" });
  });
});
