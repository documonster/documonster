import { readFileSync } from "node:fs";
import { join } from "node:path";

import { unpackZipSync } from "@archive/zip-one-shot";
import { EXPECTED } from "@excel/__tests__/helpers/kept-attributes-oracle";
import { Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * What an XLSX read keeps of what the model gives no field, as Excel reads it once this library has written it back:
 * `written.xlsx` is this library's reading and writing of `source.xlsx`, and `written.excel.xlsx` is Microsoft Excel
 * for Mac's saving of it (`scripts/generate-kept-attributes-fixture.ts`). Excel opened it without repairing it — a
 * workbook it repairs does not open under its own name, and the script waits for that — and kept each of these.
 */
const DIR = join(import.meta.dirname, "data/kept-attributes");
const read = (file: string) => unpackZipSync(new Uint8Array(readFileSync(join(DIR, file))));
const text = (parts: ReturnType<typeof read>, part: string) =>
  parts.get(part) === undefined ? "" : new TextDecoder().decode(parts.get(part)!.data);

describe("what an XLSX read keeps, as Excel reads it written back", () => {
  it("written.xlsx is what the writer writes now, so Excel was shown this writer's output", async () => {
    const fresh = unpackZipSync(
      await Workbook.toBuffer(
        await Workbook.read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))))
      )
    );
    const committed = read("written.xlsx");
    for (const [path, entry] of fresh) {
      if (!path.startsWith("docProps/")) {
        expect(
          new TextDecoder().decode(entry.data),
          `${path} changed: run scripts/generate-kept-attributes-fixture.ts`
        ).toBe(text(committed, path));
      }
    }
  });

  it.each(EXPECTED.map(entry => [entry.what, entry] as const))(
    "Excel keeps %s",
    (_what, { part, pattern }) => {
      expect(text(read("written.excel.xlsx"), part)).toMatch(pattern);
    }
  );
});
