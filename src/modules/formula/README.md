# Formula Module

[中文](README_zh.md)

Excel-compatible formula tokenizer, parser, compiler, evaluator, dependency graph, dynamic-array spill materialiser, and 467 built-in functions. Zero runtime dependencies.

## Usage

Workbook recalculation is exposed by `documonster/excel/formula`. Syntax
inspection is exposed by `documonster/formula`. Both are direct calls with
**no install or registration step**.

| Task                          | Entry point                                                   |
| ----------------------------- | ------------------------------------------------------------- |
| Recalculate an Excel workbook | `ExcelFormula.calculate(wb)` from `documonster/excel/formula` |
| Tokenize / parse syntax       | `Formula.tokenize` / `Formula.parse` from `/formula`          |

## Features

- **Full expression pipeline** — tokenizer → AST → binder → compiled form → evaluator → writeback plan
- **Dependency graph** — topological evaluation, circular-ref detection, iterative calculation
- **Dynamic arrays with spill** — `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, spill-error detection, ghost-cell cleanup
- **Higher-order functions** — `LAMBDA`, `LET`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`
- **Array semantics** — implicit intersection, broadcasting, CSE array formulas
- **Structured references** — Tables, `[#This Row]`, `[@Column]`, `[#Totals]`
- **Shared formulas** — read, translate, recalculate
- **Defined names** — scoped, formula-based, range unions
- **Cross-sheet references** — `Sheet2!A1`, 3D ranges `Sheet1:Sheet3!A1`
- **R1C1 addressing** — both A1 and R1C1 modes via `INDIRECT`
- **467 built-in Excel functions** across 11 categories
- **Zero runtime dependencies** — no npm deps, no polyfills

## Function Coverage

| Category      | Count | Highlights                                                                              |
| ------------- | ----- | --------------------------------------------------------------------------------------- |
| Math & Trig   | ~70   | `SUM`, `PRODUCT`, `ROUND`, `CEILING`, `POWER`, `MMULT`, `MDETERM`, `SIN`, `ATAN2`       |
| Text          | ~55   | `CONCAT`, `TEXTJOIN`, `TEXT`, `LEFT`, `MID`, `SUBSTITUTE`, `REGEXTEST`, `REGEXEXTRACT`  |
| Logical       | ~15   | `IF`, `IFS`, `AND`, `OR`, `SWITCH`, `IFERROR`, `XOR`                                    |
| Date & Time   | ~30   | `TODAY`, `DATEDIF`, `EDATE`, `NETWORKDAYS`, `WEEKNUM`, `ISOWEEKNUM`, `WORKDAY.INTL`     |
| Lookup & Ref  | ~25   | `VLOOKUP`, `XLOOKUP`, `XMATCH`, `INDEX`, `OFFSET`, `INDIRECT`, `ADDRESS`, `CHOOSE`      |
| Statistical   | ~90   | `AVERAGE`, `STDEV`, `NORM.DIST`, `T.TEST`, `PERCENTILE`, `QUARTILE`, `CORREL`, `LINEST` |
| Financial     | ~50   | `PMT`, `IRR`, `NPV`, `XIRR`, `RATE`, `PRICE`, `DURATION`, `COUPNUM`, `ACCRINT`          |
| Dynamic Array | ~25   | `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `TAKE`, `DROP`, `VSTACK`, `TEXTSPLIT`, `LAMBDA` |
| Database      | ~12   | `DSUM`, `DCOUNT`, `DAVERAGE`, `DMAX`, `DMIN`, `DSTDEV`, `DPRODUCT`                      |
| Engineering   | ~45   | `DEC2BIN`, `BITAND`, `COMPLEX`, `IMSUM`, `ERF`, `BESSELJ`                               |
| Information   | ~20   | `ISNUMBER`, `ISBLANK`, `ISREF`, `N`, `TYPE`, `CELL`, `FORMULA`                          |

See `functions/` for the full list; `runtime/function-registry.ts` is the registration site.

## Quick Start

### Paired with `Workbook` (most common)

```typescript
import { Workbook, Cell } from "documonster/excel";
import { ExcelFormula } from "documonster/excel/formula";

const wb = Workbook.create();
const ws = Workbook.addWorksheet(wb, "Sheet1");
Cell.setValue(ws, "A1", 10);
Cell.setValue(ws, "A2", 20);
Cell.setValue(ws, "A3", 30);
Cell.setValue(ws, "A4", { formula: "SUM(A1:A3)" });

ExcelFormula.calculate(wb);
console.log(Cell.getResult(ws, "A4")); // 60
```

### Recalculating a loaded workbook

Load an XLSX with the excel module, then recalculate its formulas
functionally. There is no install or registration step.

```typescript
import { Workbook } from "documonster/excel";
import { ExcelFormula } from "documonster/excel/formula";

const wb = await Workbook.read(buffer);
ExcelFormula.calculate(wb); // defined names classified and formulas recalculated
```

### Tokenise / parse without evaluating

```typescript
import { Formula } from "documonster/formula";

const tokens = Formula.tokenize("SUM(A1:B10) + VLOOKUP(key, table, 2, FALSE)");
const ast = Formula.parse(tokens); // throws on syntax errors
```

## Why separate subpaths?

The formula engine is ~200 KB minified. Most callers of `documonster`
only read and write XLSX files and let Excel recalculate on open — pulling
the engine into those bundles unconditionally would be a large, invisible
cost.

The subpaths give you these tree-shaking outcomes:

| Imports                                        | Excel module | Formula engine |
| ---------------------------------------------- | ------------ | -------------- |
| `Workbook` from `/excel` only                  | ✓            | ✗              |
| `Formula.tokenize` from `/formula`             | ✗            | syntax only    |
| `ExcelFormula.calculate` from `/excel/formula` | ✓            | ✓              |

Keeping recalculation on its own subpath — rather than as a member of the
`Workbook` namespace — is what makes "no engine unless you ask for it"
hold in **every** output format, not just the ones with member-level
dead-code elimination. Measured: hanging it off `Workbook` added approximately
200 KB to the script-tag excel IIFE for every CDN consumer, because an IIFE
must keep all of an entry's exports.
`pnpm verify:treeshake` (`scripts/treeshake-verify.ts`) asserts the current
split on rolldown and rspack.

> **IIFE note:** No script-tag IIFE bundle ships the calculation engine.
> `dist/iife/documonster.formula.iife.min.js` contains the tokenizer and parser
> only, and `dist/iife/documonster.excel.iife.min.js` is unchanged by this
> subpath. Script-tag users who need to recalculate a workbook must switch to
> ESM/CJS and import `ExcelFormula.calculate` from `documonster/excel/formula`.

## Examples

Runnable examples live in `src/modules/formula/examples/`:

| File                          | What it demonstrates                                           |
| ----------------------------- | -------------------------------------------------------------- |
| `formula-math.ts`             | Arithmetic, rounding, trig, matrix, power & log                |
| `formula-text.ts`             | Slicing, search/replace, concat, formatting, regex             |
| `formula-logical.ts`          | `IF`/`IFS`, boolean ops, `IFERROR`, `SWITCH`, `CHOOSE`         |
| `formula-date.ts`             | Date construction, extract, duration, business days, format    |
| `formula-lookup.ts`           | `VLOOKUP`, `XLOOKUP`, `INDEX/MATCH`, `OFFSET`, `INDIRECT`      |
| `formula-statistical.ts`      | Descriptive stats, conditional aggregates, regression, dists   |
| `formula-financial.ts`        | Loans, TVM, NPV/IRR, depreciation                              |
| `formula-dynamic-array.ts`    | `FILTER`/`SORT`/`UNIQUE`, spill, `SEQUENCE`, `LAMBDA`/`REDUCE` |
| `formula-database.ts`         | `DSUM`/`DCOUNT`/`DAVERAGE` with criteria ranges                |
| `formula-engineering.ts`      | Base conversions, bitwise, complex numbers, ERF/BESSELJ        |
| `formula-information.ts`      | `ISNUMBER`/`ISBLANK`/`CELL`/`TYPE` and friends                 |
| `formula-custom-functions.ts` | Registering, shadowing and unregistering custom functions      |
| `formula-standalone.ts`       | Recalculation + `tokenize`/`parse` without evaluation          |
| `formula-pdf-integration.ts`  | Automatic recalc during `Pdf.fromExcel()`                      |

Run any example:

```bash
pnpm example --filter formula-math
pnpm example --filter formula-dynamic-array
pnpm example --filter formula-pdf-integration
# Output: tmp/formula-examples/formula-pdf-integration.pdf
```

## Architecture

The engine is a six-layer pipeline (see `AGENTS.md` Layer 3 for where
it sits in the overall module graph):

```
┌─ syntax/        tokenizer → parser → AST
├─ compile/       binder, dependency analysis, compiled form
├─ runtime/       evaluator, function registry, RuntimeValue
├─ functions/     467 function implementations (11 category files)
├─ materialize/   spill engine, ghost-cell tracking, writeback plan
└─ integration/   immutable snapshot, calculate pipeline
```

The calculation core is a pure `WorkbookSnapshot + FormulaCalculationState →
WritebackPlan` transform and never imports Excel. The Excel-side adapter owns
both effects: it captures `Workbook.Handle` before calculation and applies the
plan afterward. Persistent AST/spill state is explicit and is committed only
after every write operation succeeds.

## API Surface

### `ExcelFormula.calculate(workbook: Workbook.Handle): void`

From `documonster/excel/formula`. Captures an immutable snapshot, runs the
engine, and writes results back into the real cells. This is the sole public
evaluation entry, including for workbooks loaded from XLSX.

### PDF export recalculation

`Pdf.fromExcel` does not depend on the formula engine. To recompute
formulas before rendering, inject `ExcelFormula.calculate` via the
`recalculate` option — only opt-in callers pull the ~200 KB engine into
their bundle. Without it, the cached XLSX results are used (the safe
default for files written by Excel itself).

```typescript
import { ExcelFormula } from "documonster/excel/formula";
import { Pdf } from "documonster/pdf";

const bytes = await Pdf.fromExcel(wb, { recalculate: ExcelFormula.calculate });
```

### Custom functions

Custom functions receive and return tagged `FormulaValue`s. Both the types and
the tag map are published by the same bridge entry:

```typescript
import { Workbook } from "documonster/excel";
import { FormulaValueKind } from "documonster/excel/formula";
import type { FormulaValue } from "documonster/excel/formula";

const wb = Workbook.create();

Workbook.registerFunction(
  wb,
  "TAX",
  (args: FormulaValue[]): FormulaValue => {
    const [amount, rate] = args;
    if (amount?.kind !== FormulaValueKind.Number || rate?.kind !== FormulaValueKind.Number) {
      return { kind: FormulaValueKind.Error, code: "#VALUE!" };
    }
    return { kind: FormulaValueKind.Number, value: amount.value * rate.value };
  },
  { minArity: 2, maxArity: 2 }
);
```

A thrown error surfaces as `#VALUE!`. `Workbook.unregisterFunction(wb, name)`
removes the override and restores any shadowed built-in.

A function receives an array argument whole — every cell of `A:A`, the rows past
the data included. It is assumed to answer the same for the same arguments while
one calculation lasts: a LAMBDA helper calls it once for all the positions past an
array's data (`MAP(A:A, LAMBDA(x, TAX(x, 0.2)))`), and `REDUCE` / `SCAN` stop
calling it there once a step leaves the accumulator as it was. `volatile: true`
recalculates it on every calculation and, like `RAND()`, has it called for every
element; add `repeatable: true` for a volatile function that answers the same
within a calculation — one that reads an external table, say.

### Defined-name syntax classification

When the excel module loads an XLSX, it classifies defined names using a
built-in syntax probe that reuses this engine's `tokenize` + `parse`.
This is automatic — no setup required, and a `Workbook` that never loads
XLSX never pulls the tokenizer/parser in. To override classification per
instance (e.g. for a custom host), pass your own probe — a
`(text: string) => boolean` — to `Workbook.create({ formulaSyntaxProbe })`.
You can build one from this module's primitives:

```typescript
import { Workbook } from "documonster/excel";
import { Formula } from "documonster/formula";

const probe = (text: string): boolean => {
  try {
    Formula.parse(text);
    return true;
  } catch {
    return false;
  }
};

const wb = Workbook.create({ formulaSyntaxProbe: probe });
```

### `Formula.tokenize(source: string): FormulaToken[]`

Pure lexer — accepts a formula string (with or without leading `=`) and
returns a flat token stream. Throws a `FormulaParseError` on a character no
token starts with and on an error value Excel does not have (`#FOOBAR!`). The
spill-range operator `A1#` is an `Operator` token with the value `"#"`; it is
recognised straight after a cell reference only.

### `Formula.parse(source: string | FormulaToken[]): FormulaAstNode`

Pratt parser — builds a typed AST from formula text (tokenized for you) or
from a token stream. Throws on structural errors. `A1#` is a `UnaryOp` with
`op: "#"` around the cell reference; `_xlfn.ANCHORARRAY(A1)`, the form a file
stores, stays a function call. Each prints back as written, and the
calculation engine evaluates both as the range the anchor spills into.

### `Formula.format(ast: FormulaAstNode): string`

The inverse of `parse`: prints an AST back to formula text (no leading `=`),
with minimal parentheses.

### Errors

`FormulaError` (base), `FormulaParseError` (carries the 0-based character
offset `position` when the source was text; given tokens, the message names the
token instead), and the `isFormulaError` type guard. An argument of the wrong
type, or a tree `Formula.format` cannot print, is a `FormulaError`.

### Exported types

From `documonster/formula`, every one with the `Formula` prefix: `FormulaToken`,
`FormulaTokenType`, `FormulaAstNode`, `FormulaNodeType`, and every member of the
two unions (`FormulaCellRefNode`, `FormulaFunctionCallNode`, `FormulaCellRefToken`, …).

From `documonster/excel/formula`: `FormulaFunction`, `FormulaValue`, and the
`FormulaValueKind` tag map used to build custom-function values.

## Compatibility Notes

- **Date system** — honours the workbook's 1900 / 1904 setting, including
  the 1900 leap-year bug.
- **Error propagation** — matches Excel's precedence (`#N/A > #VALUE! > ...`).
- **Implicit intersection** — an ordinary (non-array) formula in a workbook is
  computed as Excel computes it: each range Excel intersects with the
  formula's row or column is intersected, and outside the range the answer is
  `#VALUE!`. A formula set through the API that Excel would compute
  differently that way is written as a dynamic array instead, and computed
  over arrays.
- **Which formulas spill** — a formula spills when it produces an array: a call
  to a function that returns one (`SEQUENCE`, `FILTER`, `TRANSPOSE`, `MAP`, …,
  from the function table's return classes), a multi-element array constant
  (`={1,2,3}`), the spill operator `A1#`, or what a `LET` / invoked `LAMBDA`
  returns — directly or through an operator or value parameter
  (`=SEQUENCE(3)*2`). Where only the evaluation can tell (`XLOOKUP` returning
  one column or two), it counts as an array: a dynamic array with one value is
  that value. A reference at the root (`=A1:A3`, `=INDEX(A1:C3,0,1)`) does not
  spill; it is intersected, as Excel intersects it in an ordinary formula. A
  host decides per cell with `isDynamicArray` — `false` keeps an ordinary
  formula ordinary even when it produces an array, which is how a file's
  ordinary `=SEQUENCE(3)` computes its top-left value, as in Excel. The Excel
  writers store a formula as a dynamic array exactly when the engine spills it.
  A host function (`FormulaFunction`, `Workbook.registerFunction`) returns an
  array when it says so with `returnsArray: true`; its declaration wins over a
  built-in of the same name, and one that does not say so returns one value.
- **Empty results are 0** — a formula whose result is an empty cell holds 0, as
  Excel stores and shows it: `=A9` over an empty A9, `=INDEX(A1:A3,2)`, and each
  empty element of a spilled array (`=A1:A3` with A2 empty spills `1, 0, 3`).
  This is the cell's value, so another formula reading that cell sees 0 too:
  `ISBLANK` is FALSE, `=""` is FALSE, and `COUNTBLANK` does not count it.
  Inside an expression an empty cell stays empty: `A9=""`, `A9=0` and
  `ISBLANK(A9)` are TRUE, `LEN(A9)` is 0, and `A9&"x"` is `"x"`. A formula
  that returns the empty string `""` keeps it. The engine converts the result
  where it becomes the cell's value, so the writeback plan carries 0 and every
  host receives Excel's value without converting it.
- **Element-wise functions** — a function of one value given an array
  (`LEN(B1:B5)`, `ABS(A1:A5)`, `ROUND(A1:A5,{0,1})`) is applied to each
  element, as in Excel; which arguments take one value follows Excel's
  operand classes.
- **Iterative calc** — disabled by default; enable via
  `workbook.calcProperties = { iterate: true, iterateCount: 100, iterateDelta: 0.001 }`.
- **External references** — `[book.xlsx]Sheet!A1` is parsed as an `#REF!`
  error node that keeps the reference text in `externalReference`, so
  `Formula.format` writes it back unchanged; cached values are not followed.
- **References to a deleted sheet** — `#REF!A1`, `#REF!$A$1:$B$2`, what Excel
  shows once a referenced sheet is gone, evaluate as `#REF!`; the error node
  keeps the reference in `missingSheetReference`, so `Formula.format` writes it
  back unchanged.
