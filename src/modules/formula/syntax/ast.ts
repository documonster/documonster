/**
 * AST Node Types for Formula Parser
 *
 * Defines the Abstract Syntax Tree node types as a proper discriminated union.
 * Each node variant carries only the data relevant to its type.
 */

// ============================================================================
// Node Type Enum
// ============================================================================

export enum NodeType {
  Number = 1,
  String = 2,
  Boolean = 3,
  Error = 4,
  CellRef = 5,
  RangeRef = 6,
  BinaryOp = 7,
  UnaryOp = 8,
  FunctionCall = 9,
  Array = 10,
  Percent = 11,
  Name = 12,
  ColRangeRef = 13,
  RowRangeRef = 14,
  StructuredRef = 15,
  Missing = 16,
  UnionRef = 17
}

// ============================================================================
// Individual Node Interfaces
// ============================================================================

export interface NumberNode {
  type: NodeType.Number;
  value: number;
}

export interface StringNode {
  type: NodeType.String;
  value: string;
}

export interface BooleanNode {
  type: NodeType.Boolean;
  value: boolean;
}

export interface ErrorNode {
  type: NodeType.Error;
  value: string;
  /**
   * The text of an external-workbook reference (`[1]Sheet1!A1`). It evaluates as `value`
   * (`#REF!`) because other workbooks are not loaded; `Formula.format` writes this text back,
   * so a parse → format round trip does not turn the reference into `#REF!`.
   */
  externalReference?: string;
  /**
   * The sheet a `#REF!` was qualified with — `Sheet2!#REF!`, which is what a reference becomes once the cells it
   * named are deleted. The value is still the error; the sheet is kept so the text survives.
   */
  sheet?: string;
  /**
   * The reference of `#REF!A1`, `#REF!$A$1:$B$2`, `#REF!A:A` or `#REF!1:1`: a reference whose sheet cannot be found,
   * which is what Excel shows once the sheet a reference named is deleted. It evaluates as `value` (`#REF!`); the
   * reference, which names no sheet, is kept so `Formula.format` writes the text back and a file format that stores
   * the coordinates (XLSB and XLS do) can store them again.
   */
  missingSheetReference?: CellRefNode | RangeRefNode | ColRangeRefNode | RowRangeRefNode;
}

export interface CellRefNode {
  type: NodeType.CellRef;
  /** Uppercase column letters, e.g. "A" */
  col: string;
  /** Row number as string, e.g. "1" */
  row: string;
  colAbsolute: boolean;
  rowAbsolute: boolean;
  /** Optional sheet name for cross-sheet references */
  sheet?: string;
  /** Optional end sheet name for 3D references (e.g. Sheet1:Sheet3!A1) */
  endSheet?: string;
}

export interface RangeRefNode {
  type: NodeType.RangeRef;
  /** Top-left cell */
  start: CellRefNode;
  /** Bottom-right cell */
  end: CellRefNode;
  /** Sheet name — both start and end share same sheet */
  sheet?: string;
  /** Optional end sheet name for 3D references (e.g. Sheet1:Sheet3!A1:B2) */
  endSheet?: string;
}

export interface BinaryOpNode {
  type: NodeType.BinaryOp;
  op: string;
  left: AstNode;
  right: AstNode;
}

export interface UnaryOpNode {
  type: NodeType.UnaryOp;
  op: string;
  operand: AstNode;
}

export interface FunctionCallNode {
  type: NodeType.FunctionCall;
  name: string;
  args: AstNode[];
  /**
   * Argument lists applied, in order, to the call's result — `LAMBDA(n,n*2)(3)` is the `LAMBDA` call with
   * `[[3]]`, and the curried `LAMBDA(x,LAMBDA(y,x+y))(1)(2)` has `[[1], [2]]`. Excel accepts this after any call whose
   * result is a lambda, including one through a `LET`-bound name. Absent when nothing is applied, which is almost
   * always: a consumer that reads `name` and `args` alone is reading the inner call, not the whole expression.
   */
  invocations?: AstNode[][];
}

export interface ArrayNode {
  type: NodeType.Array;
  /** rows[i][j] = element */
  rows: AstNode[][];
}

export interface PercentNode {
  type: NodeType.Percent;
  operand: AstNode;
}

export interface NameNode {
  type: NodeType.Name;
  name: string;
  /**
   * The sheet a name was qualified with — `Sheet2!Total`, which names the name scoped to that sheet (or the
   * workbook's own, when the sheet defines none).
   */
  sheet?: string;
}

export interface ColRangeRefNode {
  type: NodeType.ColRangeRef;
  /** Start column (e.g. "A") */
  startCol: string;
  /** End column (e.g. "B") */
  endCol: string;
  /** `$` before the start column: the column does not move when the formula is copied. */
  startAbsolute?: boolean;
  /** `$` before the end column. */
  endAbsolute?: boolean;
  /** Optional sheet name */
  sheet?: string;
  /** Optional end sheet name for 3D references */
  endSheet?: string;
}

export interface RowRangeRefNode {
  type: NodeType.RowRangeRef;
  /** Start row (1-based) */
  startRow: number;
  /** End row (1-based) */
  endRow: number;
  /** `$` before the start row: the row does not move when the formula is copied. */
  startAbsolute?: boolean;
  /** `$` before the end row. */
  endAbsolute?: boolean;
  /** Optional sheet name */
  sheet?: string;
  /** Optional end sheet name for 3D references */
  endSheet?: string;
}

export interface StructuredRefNode {
  type: NodeType.StructuredRef;
  /** Table name (empty string for implicit [@Col] syntax) */
  tableName: string;
  /** Column references (e.g. ["Column1", "Column2"] for a column range) */
  columns: string[];
  /** Special items (e.g. ["#Headers", "#Data", "#Totals", "#All", "#This Row"]) */
  specials: string[];
}

/** Represents an omitted/missing argument in a function call (e.g., the middle arg in IF(A1,,0)). */
export interface MissingNode {
  type: NodeType.Missing;
}

/**
 * A reference union produced by the comma operator inside
 * parentheses — `(A1:B2, D4:E5)`. Each member is itself a
 * reference-producing sub-expression. INDEX's `area_num` parameter
 * selects which element of the union to read.
 */
export interface UnionRefNode {
  type: NodeType.UnionRef;
  /** The union members, in syntactic order. */
  areas: AstNode[];
}

// ============================================================================
// Discriminated Union
// ============================================================================

/**
 * A node of a parsed formula, as `Formula.parse` returns it: a union discriminated by `type`
 * ({@link NodeType}). `Formula.format` turns one back into formula text.
 */
export type AstNode =
  | NumberNode
  | StringNode
  | BooleanNode
  | ErrorNode
  | CellRefNode
  | RangeRefNode
  | BinaryOpNode
  | UnaryOpNode
  | FunctionCallNode
  | ArrayNode
  | PercentNode
  | NameNode
  | ColRangeRefNode
  | RowRangeRefNode
  | StructuredRefNode
  | MissingNode
  | UnionRefNode;
