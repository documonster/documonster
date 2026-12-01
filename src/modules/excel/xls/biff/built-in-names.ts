/**
 * Built-in defined names ([MS-XLS] 2.4.150, 2.5.73): a `Lbl` record stores one of these as a one-character code,
 * which the model spells `_xlnm.<name>`. Shared by the `.xls` reader and writer.
 */

import { excelNameKey } from "@utils/name-key";

/** Built-in names by `Lbl` character code. */
export const BUILT_IN_NAMES: readonly string[] = [
  "Consolidate_Area",
  "Auto_Open",
  "Auto_Close",
  "Extract",
  "Database",
  "Criteria",
  "Print_Area",
  "Print_Titles",
  "Recorder",
  "Data_Form",
  "Auto_Activate",
  "Auto_Deactivate",
  "Sheet_Title",
  "_FilterDatabase"
];

let codes: ReadonlyMap<string, number> | undefined;

/** The `Lbl` character code of a built-in name (without its `_xlnm.` prefix), or `undefined` for any other name. */
export function builtInNameCode(name: string): number | undefined {
  codes ??= new Map(BUILT_IN_NAMES.map((builtIn, code) => [excelNameKey(builtIn), code]));
  return codes.get(excelNameKey(name));
}
