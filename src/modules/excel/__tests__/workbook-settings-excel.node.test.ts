import { readFileSync } from "node:fs";
import { join } from "node:path";

import { readCfb } from "@archive/cfb/cfb";
import { unpackZipSync } from "@archive/zip-one-shot";
import {
  QUOTED_CELL,
  SETTINGS,
  type SettingsFormat
} from "@excel/__tests__/helpers/workbook-settings-oracle";
import { xlsStreamContent } from "@excel/__tests__/helpers/xls-stream-content";
import { Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * The workbook and calculation settings in every format, against Microsoft Excel for Mac
 * (`scripts/generate-workbook-settings-fixture.ts`): `excel.*` is Excel's saving of `source.xlsx` in each format,
 * `written.*` this library's, and `written-*.excel.xlsx` Excel's saving of those as XLSX.
 *
 * XLSB and XLS used to write each setting at Excel's default and their readers to skip them, so an XLS of a workbook
 * that iterates came back not iterating, with nothing reported, and a manual calculation mode, a backup flag or a code
 * name went the same way.
 */
const DIR = join(import.meta.dirname, "data/workbook-settings");
const FORMATS = ["xlsx", "xlsb", "xls"] as const;
const bytes = (file: string) => new Uint8Array(readFileSync(join(DIR, file)));
const decode = (data: Uint8Array) => new TextDecoder().decode(data);

/** The attribute as an XLSX of the workbook spells it, or `undefined`. */
function attributeIn(
  xlsx: Uint8Array,
  part: string,
  element: string,
  attribute: string
): string | undefined {
  const xml = decode(unpackZipSync(xlsx).get(part)?.data ?? new Uint8Array());
  const tag = new RegExp(`<${element}\\b[^>]*>`).exec(xml)?.[0] ?? "";
  return new RegExp(`\\s${attribute}="([^"]*)"`).exec(tag)?.[1];
}

/** Whether {@link QUOTED_CELL}'s format in an XLSX says `quotePrefix`. */
function quotePrefixOf(xlsx: Uint8Array): boolean {
  const parts = unpackZipSync(xlsx);
  const sheet = decode(parts.get("xl/worksheets/sheet1.xml")!.data);
  const index = Number(new RegExp(`<c r="${QUOTED_CELL}"[^>]* s="(\\d+)"`).exec(sheet)?.[1] ?? 0);
  const styles = decode(parts.get("xl/styles.xml")!.data);
  const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? "";
  return /quotePrefix="1"/.test(xfs.match(/<xf\b[^>]*>/g)?.[index] ?? "");
}

/** What a reading of `file` writes back as XLSX, which is how its settings show as attributes. */
async function asXlsx(file: string, format: SettingsFormat): Promise<Uint8Array> {
  return Workbook.toBuffer(await Workbook.read(bytes(file), format === "xlsx" ? {} : { format }));
}

describe("workbook and calculation settings, against Excel", () => {
  it.each(FORMATS)("reads every setting from Excel's %s", async format => {
    const read = await asXlsx(`excel.${format}`, format);
    for (const { part, element, attribute, value } of SETTINGS) {
      expect(attributeIn(read, part, element, attribute), `${element} ${attribute}`).toBe(value);
    }
  });

  it.each(FORMATS)("writes every setting into %s where Excel reads it", format => {
    const excel = bytes(`written-${format}.excel.xlsx`);
    for (const { part, element, attribute, value, excelIgnores } of SETTINGS) {
      if (!excelIgnores?.includes(format)) {
        expect(attributeIn(excel, part, element, attribute), `${element} ${attribute}`).toBe(value);
      }
    }
  });

  // `quotePrefix` is an XF flag, not a setting: `f123Prefix` in XLSB's `BrtXF` and XLS's `XF`.
  it.each(FORMATS)(
    "keeps %s's quotePrefix, read from Excel's file and in Excel's reading of this library's",
    async format => {
      for (const file of [
        await asXlsx(`excel.${format}`, format),
        bytes(`written-${format}.excel.xlsx`)
      ]) {
        expect(quotePrefixOf(file), format).toBe(true);
      }
    }
  );

  it.each(["xlsb", "xls"] as const)("reports none of them as lost writing %s", async format => {
    const source = await Workbook.read(bytes("source.xlsx"));
    await expect(Workbook.toBuffer(source, { format })).resolves.toBeInstanceOf(Uint8Array);
  });

  // The files Excel was shown are the writer's output when the script ran; a writer that writes something else now has
  // not been shown to Excel. Only the parts a save stamps with its time are left out.
  it.each(FORMATS)("written.%s is what the writer writes now", async format => {
    const fresh = await Workbook.toBuffer(
      await Workbook.read(bytes("source.xlsx")),
      format === "xlsx" ? {} : { format, unsupported: "ignore" }
    );
    const parts = (file: Uint8Array): Record<string, string> =>
      format === "xls"
        ? Object.fromEntries(
            readCfb(file)
              .filter(entry => !/SummaryInformation$/.test(entry.name))
              // The Workbook stream without what the runtime's DEFLATE decides — see `xlsStreamContent`.
              .map(entry => [
                entry.name,
                /Workbook$/.test(entry.name)
                  ? xlsStreamContent(entry.data).join("\n")
                  : [...entry.data].join(",")
              ])
          )
        : Object.fromEntries(
            [...unpackZipSync(file)]
              .filter(([path]) => !path.startsWith("docProps/"))
              .map(([path, entry]) => [path, [...entry.data].join(",")])
          );
    expect(
      parts(fresh),
      "the writer changed since Excel was shown written.*: run scripts/generate-workbook-settings-fixture.ts"
    ).toEqual(parts(bytes(`written.${format}`)));
  });
});
