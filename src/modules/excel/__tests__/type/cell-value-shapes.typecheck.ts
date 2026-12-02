// This file is typechecked by `pnpm type` but is NOT executed by Vitest.
//
// It pins that the value a shared formula's first cell holds is part of the public cell-value vocabulary. That value
// is what `Cell.getValue` returns for a filled formula read from a file or made by `Worksheet.fillFormula`, and the
// README sets one to declare a fill — yet `CellValue` had no member for it, so reading the value back and writing it
// again needed a cast, and so did the README's own example.

import { Cell } from "@excel/index";
import type {
  CellSharedFormulaMasterValue,
  CellValue,
  CellValueInput,
  Worksheet
} from "@excel/index";

declare const ws: Worksheet.Handle;

// The README's example compiles as written.
Cell.setValue(ws, "A1", { formula: "B1*2", shareType: "shared", ref: "A1:A10" });

// A value read back can be written back, and edited on the way.
Cell.setValue(ws, "B2", Cell.getValue(ws, "B2"));
const read: CellValue = Cell.getValue(ws, "B2");
if (
  typeof read === "object" &&
  read !== null &&
  "shareType" in read &&
  read.shareType === "shared"
) {
  const master: CellSharedFormulaMasterValue = read;
  // `ref` is always there: a fill names its range.
  const ref: string = master.ref;
  Cell.setValue(ws, "B2", { ...master, formula: "A2*3", ref });
}

// It is a member of both unions.
const _asValue: CellValue = { formula: "A1", shareType: "shared", ref: "A1:A2" };
const _asInput: CellValueInput = { formula: "A1", shareType: "shared", ref: "A1:A2" };

// The fill needs its range.
// @ts-expect-error a shared formula's first cell names the range it is filled over
const _noRef: CellSharedFormulaMasterValue = { formula: "A1", shareType: "shared" };
