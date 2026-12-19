/**
 * A file the streaming reader is given by path is opened once, and both its reads go through that handle: the read
 * ahead of `[Content_Types].xml` and the walk. Opened by its path twice, the two could read two different files, if
 * it were replaced in between — the read ahead telling the walk what the parts of another package are.
 */
import type * as Fs from "node:fs";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import type * as FsPromises from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { Cell, Stream, Workbook } from "@excel/index";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";

const opened = vi.hoisted(() => [] as string[]);

vi.mock("node:fs/promises", async original => {
  const actual = await original<typeof FsPromises>();
  return {
    ...actual,
    open: (path: Parameters<typeof actual.open>[0], ...rest: unknown[]) => {
      opened.push(String(path));
      return (actual.open as (...args: unknown[]) => ReturnType<typeof actual.open>)(path, ...rest);
    }
  };
});

vi.mock("node:fs", async original => {
  const actual = await original<typeof Fs>();
  const createReadStream = (
    path: Parameters<typeof actual.createReadStream>[0],
    ...rest: unknown[]
  ) => {
    opened.push(String(path));
    return (
      actual.createReadStream as (...args: unknown[]) => ReturnType<typeof actual.createReadStream>
    )(path, ...rest);
  };
  return { ...actual, default: { ...actual, createReadStream }, createReadStream };
});

let directory: string;
let file: string;

beforeAll(async () => {
  directory = mkdtempSync(join(tmpdir(), "documonster-open-once-"));
  file = join(directory, "book.xlsx");
  const wb = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", "x");
  writeFileSync(file, await Workbook.toBuffer(wb));
});

afterAll(() => {
  rmSync(directory, { recursive: true, force: true });
});

describe("Stream.WorkbookReader over a file path", () => {
  it("opens the file once, for the read ahead and the walk both", async () => {
    opened.length = 0;
    const names: string[] = [];
    for await (const sheet of new Stream.WorkbookReader(file)) {
      for await (const _row of sheet) {
        // read it whole
      }
      names.push(sheet.name!);
    }
    expect(names).toEqual(["S"]);
    expect(opened.filter(path => path === file)).toHaveLength(1);
  });
});
