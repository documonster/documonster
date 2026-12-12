import { NodeType, type AstNode } from "@formula/syntax/ast";
import { parse } from "@formula/syntax/parser";
import { tokenize } from "@formula/syntax/tokenizer";

/**
 * Whether a formula's text names a sheet — `Other!A1`, `SUM(S1:S3!B2)`, `#REF!A1`, `[1]Book!A1` — and so needs a 3D
 * token in a binary file. One question with one answer for everything that asks it: where a conditional-formatting
 * rule or a validation is written, and which formulas a shared formula cannot hold.
 *
 * Such a formula cannot be a *classic template*: `SharedParsedFormula`, `CFParsedFormula` and `DVParsedFormula` forbid
 * `PtgRef3d` and `PtgArea3d` (MS-XLSB 2.5.98.98, 2.5.98.6, 2.5.98.7), and Excel 2007 could not refer to another sheet
 * from a rule at all — which is why Excel keeps such a rule and such a validation in the `x14` extension. A formula
 * that does not parse names no sheet here; its writer reports it.
 */
export function namesAnotherSheet(formula: string): boolean {
  try {
    return referencesAnotherSheet(
      parse(tokenize(formula.startsWith("=") ? formula.slice(1) : formula))
    );
  } catch {
    return false;
  }
}

/** {@link namesAnotherSheet} of a parsed formula. */
function referencesAnotherSheet(node: AstNode): boolean {
  switch (node.type) {
    case NodeType.Error:
      // `#REF!A1`, `Other!#REF!` and `[1]Book!A1` are written as 3D tokens, as a reference to another sheet is.
      return (
        node.sheet !== undefined ||
        node.missingSheetReference !== undefined ||
        node.externalReference !== undefined
      );
    case NodeType.CellRef:
    case NodeType.RangeRef:
    case NodeType.ColRangeRef:
    case NodeType.RowRangeRef:
    case NodeType.Name:
      return node.sheet !== undefined;
    case NodeType.BinaryOp:
      return referencesAnotherSheet(node.left) || referencesAnotherSheet(node.right);
    case NodeType.UnaryOp:
    case NodeType.Percent:
      return referencesAnotherSheet(node.operand);
    case NodeType.FunctionCall:
      return (
        node.args.some(referencesAnotherSheet) ||
        (node.invocations ?? []).some(args => args.some(referencesAnotherSheet))
      );
    case NodeType.UnionRef:
      return node.areas.some(referencesAnotherSheet);
    default:
      return false;
  }
}
