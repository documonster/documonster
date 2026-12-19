/**
 * A stream read of a package that names a sheet as Excel never would and declares its content types last: the sheet
 * cannot be told until they arrive, so it is held, and read once they have. Carries no `.node` suffix on purpose — the
 * browser reader holds in memory and replays through the browser's own streams, which only a real browser runs.
 */
import { extractAll } from "@archive/unzip/extract";
import { createZip } from "@archive/zip/zip-bytes";
import { cellGetValue } from "@excel/core/cell";
import { rowGetCell } from "@excel/core/worksheet";
import { Cell, Stream, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

const encoder = new TextEncoder();
const decoder = new TextDecoder();

/** A workbook of one sheet, `rows` long, its sheet at `data/part.xml` and its content types last. */
async function heldSheetPackage(rows: number): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  for (let row = 1; row <= rows; row++) {
    Cell.setValue(ws, `A${row}`, row);
  }
  const parts = await extractAll(await Workbook.toBuffer(wb));
  const respelt = (name: string, text: string): string =>
    name === "xl/_rels/workbook.xml.rels"
      ? text.replace("worksheets/sheet1.xml", "../data/part.xml")
      : name === "[Content_Types].xml"
        ? text.replace("/xl/worksheets/sheet1.xml", "/data/part.xml")
        : text;
  const entries = [...parts]
    .filter(([name]) => !name.startsWith("xl/worksheets/"))
    .map(([name, { data }]) => ({
      name,
      data: /\.(?:rels|xml)$/.test(name)
        ? encoder.encode(respelt(name, decoder.decode(data)))
        : data
    }));
  return createZip(
    [
      ...entries.filter(entry => entry.name !== "[Content_Types].xml"),
      { name: "data/part.xml", data: parts.get("xl/worksheets/sheet1.xml")!.data },
      ...entries.filter(entry => entry.name === "[Content_Types].xml")
    ],
    { noSort: true }
  );
}

function streamOf(bytes: Uint8Array): ReadableStream<Uint8Array> {
  return new ReadableStream({
    start(controller) {
      controller.enqueue(bytes);
      controller.close();
    }
  });
}

describe("a sheet held until its content types arrive", () => {
  it("is read once they have", async () => {
    const values: unknown[] = [];
    const names: string[] = [];
    for await (const ws of new Stream.WorkbookReader(streamOf(await heldSheetPackage(30)))) {
      names.push(ws.name);
      for await (const row of ws) {
        values.push(cellGetValue(rowGetCell(row, 1)));
      }
    }
    expect(names).toEqual(["S"]);
    expect(values).toEqual(Array.from({ length: 30 }, (_, i) => i + 1));
  });

  it("is refused past maxBufferedWorksheetBytes rather than lost or left hanging", async () => {
    const read = async (): Promise<void> => {
      const reader = new Stream.WorkbookReader(streamOf(await heldSheetPackage(400)), {
        maxBufferedWorksheetBytes: 500
      });
      for await (const ws of reader) {
        for await (const _row of ws) {
          // drained
        }
      }
    };
    await expect(read()).rejects.toThrow(/exceeds limit/);
  });

  it("can be left part-way", async () => {
    let rows = 0;
    for await (const ws of new Stream.WorkbookReader(streamOf(await heldSheetPackage(400)))) {
      for await (const _row of ws) {
        rows++;
        break;
      }
      break;
    }
    expect(rows).toBe(1);
  });
});
