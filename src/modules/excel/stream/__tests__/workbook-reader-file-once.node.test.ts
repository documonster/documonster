/**
 * A file the streaming reader is given by path is opened once, and both its reads go through that handle: the read
 * ahead of `[Content_Types].xml` and the walk. Opened by its path twice, the two read two different files when it was
 * replaced in between — the read ahead telling the walk what the parts of another package are.
 *
 * Windows does not let a file that is open be replaced, so the race this guards against cannot happen there.
 */
import { mkdtempSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import type { RandomAccessReader } from "@archive/io/random-access";
import { Cell, Workbook } from "@excel/index";
import { WorkbookReader } from "@excel/stream/workbook-reader";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

let directory: string;

beforeAll(() => {
  directory = mkdtempSync(join(tmpdir(), "documonster-open-once-"));
});

afterAll(() => {
  rmSync(directory, { recursive: true, force: true });
});

async function workbookOf(sheet: string): Promise<Uint8Array> {
  const wb = Workbook.create();
  Cell.setValue(Workbook.addWorksheet(wb, sheet), "A1", sheet);
  return Workbook.toBuffer(wb);
}

describe.skipIf(process.platform === "win32")("Stream.WorkbookReader over a file path", () => {
  it("reads the file it read ahead, though the path is given another as the walk begins", async () => {
    const file = join(directory, "book.xlsx");
    const replacement = join(directory, "replacement.xlsx");
    writeFileSync(file, await workbookOf("Original"));
    writeFileSync(replacement, await workbookOf("Replacement"));

    /** Puts the replacement at the path the moment the read ahead is done, before the walk reads anything. */
    class Replacing extends WorkbookReader {
      protected override async _contentTypesFrom(reader: RandomAccessReader) {
        const read = await super._contentTypesFrom(reader);
        renameSync(replacement, file);
        return read;
      }
    }

    const names: string[] = [];
    for await (const sheet of new Replacing(file)) {
      for await (const _row of sheet) {
        // read it whole
      }
      names.push(sheet.name!);
    }
    expect(names).toEqual(["Original"]);
  });
});
