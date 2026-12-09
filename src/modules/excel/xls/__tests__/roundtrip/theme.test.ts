import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { Cell, Workbook } from "@excel/index";
import { BiffId, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { readTheme, themeRecords } from "@excel/xls/biff/theme";
import { theme1Xml } from "@excel/xlsx/xml/theme1";
import { describe, expect, it } from "vitest";

/**
 * The workbook theme in an `.xls` (`Theme`, [MS-XLS] 2.4.326). Excel 2007+ resolves every theme colour an `XFExt` or a
 * conditional format names against it, so an `.xls` written without one showed each theme colour as Excel's own
 * current theme has it — measured with Excel for Mac 16.115 by `style-inheritance.node.test.ts`.
 */
describe("the theme of an .xls", () => {
  /** An XLSX whose theme is `theme`, with one theme-coloured cell. */
  async function xlsxWithTheme(theme: string): Promise<Uint8Array> {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", 1);
    Cell.setFont(ws, "A1", { color: { theme: 4 } });
    const parts = unpackZipSync(await Workbook.toBuffer(wb));
    return packZipSync(
      new Map(
        [...parts].map(([path, entry]) => [
          path,
          path === "xl/theme/theme1.xml" ? theme : entry.data
        ])
      )
    );
  }
  const custom = theme1Xml.replace('<a:srgbClr val="4472C4"/>', '<a:srgbClr val="123456"/>');

  it("is written, and read back as the workbook's theme", async () => {
    const wb = await Workbook.read(await xlsxWithTheme(custom));
    const back = await Workbook.read(await Workbook.toBuffer(wb, { format: "xls" }));
    const roundTripped = await Workbook.read(await Workbook.toBuffer(back));
    const theme = unpackZipSync(await Workbook.toBuffer(roundTripped)).get("xl/theme/theme1.xml");
    expect(new TextDecoder().decode(theme!.data)).toBe(custom);
  });

  it("is the default theme when the model has none, as the XLSX writer writes it", () => {
    const records = themeRecords(theme1Xml);
    expect(records[0]![0]).toBe(BiffId.Theme);
    expect(readTheme(records.map(([, payload]) => payload))).toEqual({
      kind: "theme",
      xml: theme1Xml
    });
  });

  it("continues in ContinueFrt records when it is longer than one record", () => {
    // Text that does not compress, so the package outgrows a record.
    let seed = 1;
    const noise = Array.from({ length: 40_000 }, () => {
      seed = (seed * 48271) % 2147483647;
      return String.fromCharCode(97 + (seed % 26));
    }).join("");
    const long = custom.replace("<a:themeElements>", `<!--${noise}--><a:themeElements>`);
    const records = themeRecords(long);
    expect(records.length).toBeGreaterThan(1);
    expect(records.slice(1).every(([id]) => id === BiffId.ContinueFrt)).toBe(true);
    expect(records.every(([, payload]) => payload.length <= MAX_RECORD_DATA)).toBe(true);
    expect(readTheme(records.map(([, payload]) => payload))).toEqual({ kind: "theme", xml: long });
  });

  it("names a built-in theme, or carries something unreadable, as such rather than as a theme", () => {
    const header = new Uint8Array(12);
    const builtIn = new Uint8Array([...header, 0x42, 0xe5, 0x01, 0x00]);
    expect(readTheme([builtIn])).toEqual({ kind: "builtIn", version: 124226 });
    expect(readTheme([new Uint8Array([...header, 0, 0, 0, 0, 1, 2, 3])]).kind).toBe("unreadable");
  });
});
