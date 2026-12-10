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

  it("carries something unreadable as such rather than as a theme", () => {
    const header = new Uint8Array(12);
    expect(readTheme([new Uint8Array([...header, 0, 0, 0, 0, 1, 2, 3])]).kind).toBe("unreadable");
    expect(readTheme([new Uint8Array([...header, 0, 0])]).kind).toBe("unreadable");
  });

  /** A `Theme` record's payloads naming `version`, followed by the package of `xml`. */
  function namingVersion(version: number, xml = custom): Uint8Array[] {
    const payloads = themeRecords(xml).map(([, payload]) => payload.slice());
    new DataView(payloads[0]!.buffer).setUint32(12, version, true);
    return payloads;
  }

  /**
   * What Excel for Mac 16.115.3 shows for theme indexes 0–11, untinted, in an `.xls` naming each version, whatever
   * package follows it — issue #291 and `built-in-themes.ts`.
   */
  const SHOWN: Readonly<Record<number, string>> = {
    123820: "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080",
    124226: "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080",
    166925: "FFFFFF 000000 E7E6E6 44546A 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72",
    202300: "FFFFFF 000000 E8E8E8 0E2841 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D",
    // A version Excel does not know is the package's, as 0 is: here `accent1` is `123456`.
    153222: "FFFFFF 000000 E7E6E6 44546A 123456 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72"
  };

  it.each(Object.keys(SHOWN).map(Number))(
    "resolves the theme colours of a record naming %i as Excel shows them, and saves them",
    async version => {
      const xls = await Workbook.toBuffer(await Workbook.read(await xlsxWithTheme(custom)), {
        format: "xls"
      });
      const bytes = new Uint8Array(xls);
      const at = themeVersionOffset(bytes);
      new DataView(bytes.buffer, bytes.byteOffset).setUint32(at, version, true);
      const wb = await Workbook.read(bytes);
      const shown = Array.from(
        { length: 12 },
        (_, theme) => Workbook.resolveColor(wb, { theme }) ?? ""
      ).join(" ");
      expect(shown).toBe(SHOWN[version]);
      // Nothing was lost, so a save is not refused, and it keeps the theme.
      for (const format of ["xlsx", "xls"] as const) {
        const back = await Workbook.read(await Workbook.toBuffer(wb, { format }));
        const again = Array.from(
          { length: 12 },
          (_, theme) => Workbook.resolveColor(back, { theme }) ?? ""
        ).join(" ");
        expect(again).toBe(SHOWN[version]);
      }
    }
  );

  it("is the built-in theme a record names, whatever package follows the version", () => {
    for (const version of [123820, 124226, 166925, 202300]) {
      const theme = readTheme(namingVersion(version));
      expect(theme.kind).toBe("theme");
      expect(theme.kind === "theme" && theme.xml.includes("123456")).toBe(false);
    }
    expect(readTheme(namingVersion(202300))).toEqual(
      readTheme([namingVersion(202300)[0]!.subarray(0, 16)])
    );
  });

  it("is the package for a version Excel does not know, and no theme without one", () => {
    expect(readTheme(namingVersion(99999))).toEqual({ kind: "theme", xml: custom });
    for (const version of [0, 99999]) {
      expect(readTheme([namingVersion(version)[0]!.subarray(0, 16)])).toEqual({ kind: "none" });
    }
  });

  describe("the package, as Excel for Mac 16.115.3 reads it", () => {
    const dec = new TextDecoder();
    /** The package {@link themeRecords} writes for `custom`, as text by path. */
    function packageParts(): Map<string, string> {
      const [[, payload]] = themeRecords(custom) as [[number, Uint8Array]];
      return new Map(
        [...unpackZipSync(payload.subarray(16))].map(([path, entry]) => [
          path,
          dec.decode(entry.data)
        ])
      );
    }
    function recordOf(parts: Map<string, string>): Uint8Array[] {
      const zip = packZipSync(parts);
      const payload = new Uint8Array(16 + zip.length);
      payload.set(zip, 16);
      return [payload];
    }
    /** The theme part moved to `to`, the relationship following it, and its content type declared when `declared`. */
    function moved(to: string, target: string, declared: boolean): Map<string, string> {
      const parts = packageParts();
      parts.delete("theme/theme/theme1.xml");
      parts.set(to, custom);
      parts.set(
        "theme/theme/_rels/themeManager.xml.rels",
        parts
          .get("theme/theme/_rels/themeManager.xml.rels")!
          .replace('Target="theme1.xml"', `Target="${target}"`)
      );
      if (declared) {
        parts.set(
          "[Content_Types].xml",
          parts.get("[Content_Types].xml")!.replace("/theme/theme/theme1.xml", `/${to}`)
        );
      }
      return parts;
    }

    it("is the theme part its relationships reach, wherever it is", () => {
      expect(readTheme(recordOf(moved("theme/theme/theme7.xml", "theme7.xml", true)))).toEqual({
        kind: "theme",
        xml: custom
      });
      expect(readTheme(recordOf(moved("x/y.xml", "../../x/y.xml", true)))).toEqual({
        kind: "theme",
        xml: custom
      });
    });

    it("is no theme Excel shows when the part is not declared a theme, or nothing relates to it", () => {
      expect(readTheme(recordOf(moved("theme/theme/other.xml", "other.xml", false))).kind).toBe(
        "unreadable"
      );
      const unrelated = packageParts();
      unrelated.delete("_rels/.rels");
      unrelated.delete("theme/theme/_rels/themeManager.xml.rels");
      expect(readTheme(recordOf(unrelated)).kind).toBe("unreadable");
      expect(readTheme(recordOf(new Map([["theme/theme/theme1.xml", custom]]))).kind).toBe(
        "unreadable"
      );
    });
  });

  it("states the built-in theme a record names as the workbook's defaultThemeVersion, as Excel saves it", async () => {
    const xls = new Uint8Array(
      await Workbook.toBuffer(await Workbook.read(await xlsxWithTheme(custom)), { format: "xls" })
    );
    const dec = new TextDecoder();
    const stated = async (bytes: Uint8Array): Promise<string | undefined> => {
      const xlsx = unpackZipSync(await Workbook.toBuffer(await Workbook.read(bytes)));
      return /defaultThemeVersion="(\d+)"/.exec(dec.decode(xlsx.get("xl/workbook.xml")!.data))?.[1];
    };
    expect(await stated(xls)).toBeUndefined();
    new DataView(xls.buffer, xls.byteOffset).setUint32(themeVersionOffset(xls), 202300, true);
    expect(await stated(xls)).toBe("202300");
  });
});

/** Where an `.xls`'s `Theme` record holds `dwThemeVersion`: after its record header and its `FrtHeader`. */
function themeVersionOffset(xls: Uint8Array): number {
  const header = [0x96, 0x08, -1, -1, 0x96, 0x08, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
  const at = xls.findIndex((_, i) => header.every((byte, j) => byte < 0 || xls[i + j] === byte));
  expect(at).toBeGreaterThan(0);
  return at + header.length;
}
