/**
 * Driving Microsoft Excel for Mac from a fixture script, through AppleScript: open a workbook, wait for it, save it in
 * a format, close it. Shared by the scripts that measure what Excel reads (`generate-style-inheritance-fixture.ts`,
 * `generate-kept-attributes-fixture.ts`).
 *
 * Excel is sandboxed, so the files it opens and saves live under its container, `excelSandbox(name)`.
 */
import { execFileSync } from "node:child_process";
import { homedir } from "node:os";
import { join } from "node:path";

/** A directory in Excel's sandbox container, where it may open and save files. */
export function excelSandbox(name: string): string {
  return join(homedir(), "Library/Containers/com.microsoft.Excel/Data", name);
}

export function osascript(script: string, timeout = 600_000): string {
  return execFileSync("osascript", ["-e", script], { timeout, encoding: "utf8" }).trim();
}

/**
 * Wait until Excel, launched or relaunched, answers and has `name` open. A command sent while it is still starting
 * fails with "Connection is invalid" rather than waiting.
 */
export function waitForWorkbook(name: string): void {
  for (let attempt = 0; attempt < 120; attempt++) {
    try {
      if (
        osascript(
          `tell application "Microsoft Excel" to get name of workbook "${name}"`,
          10_000
        ) === name
      ) {
        return;
      }
    } catch {
      // Not yet.
    }
    execFileSync("sleep", ["1"]);
  }
  throw new Error(`Excel did not open ${name}`);
}

export function saveAs(name: string, target: string, format: string): void {
  osascript(
    `tell application "Microsoft Excel" to save workbook as (workbook "${name}") filename "${target}" file format ${format}`
  );
}

export function close(name: string): void {
  osascript(`tell application "Microsoft Excel"
  try
    close (workbook "${name}") saving no
  end try
end tell`);
}

/** Open `path` in Excel and wait until it is open as `name`. */
export function openInExcel(path: string, name: string): void {
  execFileSync("open", ["-a", "Microsoft Excel", path]);
  waitForWorkbook(name);
}

/** The `file format` AppleScript names for each format Excel saves. */
export const EXCEL_FILE_FORMATS = {
  xlsx: "workbook normal file format",
  xlsb: "Excel binary file format",
  xls: "Excel98to2004 file format"
} as const;

/**
 * Open `source` (a file in Excel's sandbox) in Excel, save it as `target` in `format`, and close both. A workbook Excel
 * had to repair would not open under its own name, so the wait in {@link openInExcel} fails for one.
 */
export function saveWithExcel(
  source: string,
  target: string,
  format: keyof typeof EXCEL_FILE_FORMATS
): void {
  const name = source.slice(source.lastIndexOf("/") + 1);
  openInExcel(source, name);
  try {
    saveAs(name, target, EXCEL_FILE_FORMATS[format]);
  } finally {
    close(target.slice(target.lastIndexOf("/") + 1));
    close(name);
  }
}
