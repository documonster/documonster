/**
 * Filling in a legacy `.xls` template and sending it back as `.xls`.
 *
 * The flow a supplier meets with an RFP: the form arrives as an Excel 97–2003 workbook, the answers go into some
 * cells, and the file must go back in the same format with everything else — styles, widths, merged cells, the
 * hidden lookup sheet behind a drop-down — untouched. The template is made here first so the example runs anywhere.
 *
 * It also reads the two text formats that commonly carry a `.xls` name: an HTML table export and a bare fragment.
 *
 * Run: pnpm example --filter xls-template
 */

import { mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";

import { Cell, Column, DataValidation, DefinedNames, Workbook } from "@excel/index";

const outDir = process.argv[2] ?? join(process.cwd(), "tmp", "xls-template");
await mkdir(outDir, { recursive: true });

// The template, as the issuer would send it.
const template = Workbook.create();
const form = Workbook.addWorksheet(template, "Form");
const lists = Workbook.addWorksheet(template, "Lists", { state: "hidden" });
["Yes", "No", "Partially"].forEach((answer, index) =>
  Cell.setValue(lists, `A${index + 1}`, answer)
);
DefinedNames.add(Workbook.getDefinedNames(template), "Lists!$A$1:$A$3", "Answers");
Cell.setValue(form, "A1", "Supplier");
Cell.setValue(form, "A2", "Meets requirement 1");
Cell.setFont(form, "A1", { bold: true });
Cell.setFont(form, "A2", { bold: true });
Cell.setFill(form, "B1", { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } });
Column.setWidth(form, "A", 28);
Column.setWidth(form, "B", 24);
DataValidation.add(form, "B2", { type: "list", allowBlank: true, formulae: ["Answers"] });
const templatePath = join(outDir, "rfp-template.xls");
await Workbook.writeFile(template, templatePath);

// The supplier's side: read, fill in, write back as .xls — the extension picks the format both ways.
const received = await Workbook.readFile(templatePath);
const sheet = Workbook.getWorksheet(received, "Form")!;
Cell.setValue(sheet, "B1", "Acme Supplies Ltd.");
Cell.setValue(sheet, "B2", "Yes");
const answerPath = join(outDir, "rfp-answer.xls");
await Workbook.writeFile(received, answerPath);

const reopened = await Workbook.readFile(answerPath);
const answered = Workbook.getWorksheet(reopened, "Form")!;
console.log("supplier:", Cell.getValue(answered, "B1"));
console.log("answer:", Cell.getValue(answered, "B2"));
console.log("fill kept:", JSON.stringify(Cell.getFill(answered, "B1")));
console.log("lookup sheet:", Workbook.getWorksheet(reopened, "Lists")!.state);
const dropDown = DataValidation.find(answered, "B2");
console.log("drop-down:", dropDown?.type === "list" ? dropDown.formulae : undefined);

// A bank statement "saved as .xls" that is really an HTML fragment starting at <thead>.
const statementPath = join(outDir, "statement.xls");
await writeFile(
  statementPath,
  "<thead><tr><th>Date</th><th>Amount</th><th>Account</th></tr></thead>" +
    "<tr><td>2026-11-30</td><td>-12.50</td><td>0012345678</td></tr>"
);
const statement = Workbook.listWorksheets(await Workbook.readFile(statementPath))[0]!;
console.log(
  "statement row:",
  Cell.getValue(statement, "A2"),
  Cell.getValue(statement, "B2"),
  Cell.getValue(statement, "C2")
);
