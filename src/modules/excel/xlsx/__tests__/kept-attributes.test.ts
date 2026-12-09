import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import {
  keepAttributes,
  keptAttributeLosses,
  mergeKeptAttributes,
  withKeptAttributes
} from "@excel/core/kept-attributes";
import { Cell, Workbook, Worksheet } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * What an XLSX says that the model gives no field is kept as read and written back (`@excel/core/kept-attributes`);
 * the attribute sweep (`optional-attributes.node.test.ts`) finds every such place by turning booleans over. These
 * pin the behaviour of the mechanism, and of the fields that were given types instead.
 */
async function workbookXlsx(): Promise<Map<string, string>> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Cell.setValue(ws, "A1", 0);
  Cell.setValue(ws, "B1", "x");
  return new Map(
    [...unpackZipSync(await Workbook.toBuffer(wb))].map(([path, entry]) => [
      path,
      new TextDecoder().decode(entry.data)
    ])
  );
}

/** The package `edit` leaves, read and written again, as text by part. */
async function throughRead(
  edit: (parts: Map<string, string>) => void,
  format: "xlsx" | "xlsb" | "xls" = "xlsx"
): Promise<{ parts: Map<string, string>; wb: Workbook.Handle }> {
  const parts = await workbookXlsx();
  edit(parts);
  const wb = await Workbook.read(packZipSync(parts));
  const bytes =
    format === "xlsx"
      ? await Workbook.toBuffer(wb)
      : await Workbook.toBuffer(wb, { format, unsupported: "ignore" });
  const back = format === "xlsx" ? wb : await Workbook.read(bytes);
  const written = await Workbook.toBuffer(back);
  return {
    wb: back,
    parts: new Map(
      [...unpackZipSync(written)].map(([path, entry]) => [
        path,
        new TextDecoder().decode(entry.data)
      ])
    )
  };
}

function replace(parts: Map<string, string>, path: string, from: RegExp, to: string): void {
  const xml = parts.get(path)!;
  const edited = xml.replace(from, to);
  expect(edited, `${path} was not edited`).not.toBe(xml);
  parts.set(path, edited);
}

const SHEET = "xl/worksheets/sheet1.xml";

describe("the mechanism", () => {
  it("keeps what is not modelled, unprefixed and off its default", () => {
    expect(
      keepAttributes(
        { a: "1", b: "0", c: "true", "x14ac:d": "1", modelled: "1" },
        new Set(["modelled"]),
        { b: "false", c: "1" }
      )
    ).toEqual({ a: "1" });
  });

  it("holds one set per element, so one object can hold several elements' and merging keeps each", () => {
    const holder = withKeptAttributes({}, "pageSetup", { a: "1" });
    mergeKeptAttributes(holder, withKeptAttributes({}, "printOptions", { b: "1" }));
    expect(holder).toEqual({
      _keptAttributes: { pageSetup: { a: "1" }, printOptions: { b: "1" } }
    });
    expect(keptAttributeLosses([["Sheet1", holder]])).toHaveLength(2);
  });
});

describe("an XLSX read and written again", () => {
  it("keeps a row's thickBot, a workbook's backupFile and a sheet's filterMode, which have no field", async () => {
    const { parts } = await throughRead(p => {
      replace(p, SHEET, /<row r="1"/, '<row r="1" thickBot="1"');
      replace(p, SHEET, /<dimension /, '<sheetPr filterMode="1"/><dimension ');
      replace(
        p,
        "xl/workbook.xml",
        /<workbookPr/,
        '<workbookPr backupFile="1" codeName="ThisWorkbook"'
      );
    });
    expect(parts.get(SHEET)).toMatch(/<row [^>]*thickBot="1"/);
    expect(parts.get(SHEET)).toMatch(/<sheetPr [^>]*filterMode="1"/);
    expect(parts.get("xl/workbook.xml")).toMatch(
      /<workbookPr [^>]*backupFile="1"[^>]*codeName="ThisWorkbook"/
    );
  });

  it("reads a sheet's codeName as its properties' typed one", async () => {
    const { wb } = await throughRead(p =>
      replace(p, SHEET, /<dimension /, '<sheetPr codeName="Sheet1"/><dimension ')
    );
    expect(Worksheet.getModel(Workbook.getWorksheet(wb, "S")!).properties.codeName).toBe("Sheet1");
  });

  it("writes a data table's formula back as one, with its input cells", async () => {
    const { parts } = await throughRead(p =>
      replace(
        p,
        SHEET,
        /<c r="A1"><v>0<\/v><\/c>/,
        '<c r="A1"><f t="dataTable" ref="A1" dt2D="1" dtr="1" r1="B1" r2="B2"/><v>0</v></c>'
      )
    );
    expect(parts.get(SHEET)).toMatch(
      /<f t="dataTable" ref="A1" dt2D="1" dtr="1" r1="B1" r2="B2"\/>/
    );
  });

  it("keeps a data validation's showDropDown, which hides a list's arrow", async () => {
    const { parts } = await throughRead(p =>
      replace(
        p,
        SHEET,
        /<\/sheetData>/,
        '</sheetData><dataValidations count="1" disablePrompts="1"><dataValidation type="list" showDropDown="1" sqref="C1"><formula1>"a,b"</formula1></dataValidation></dataValidations>'
      )
    );
    expect(parts.get(SHEET)).toMatch(/<dataValidations [^>]*disablePrompts="1"/);
    expect(parts.get(SHEET)).toMatch(/<dataValidation [^>]*showDropDown="1"/);
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "keeps a format's quotePrefix and pivotButton through %s",
    async format => {
      const { parts } = await throughRead(p => {
        replace(
          p,
          "xl/styles.xml",
          /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/,
          '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix="1" pivotButton="1"/></cellXfs>'
        );
        replace(p, SHEET, /<c r="B1"( s="\d+")?/, '<c r="B1" s="1"');
      }, format);
      expect(parts.get("xl/styles.xml")).toMatch(/<cellXfs [^>]*>[\s\S]*<xf [^>]*quotePrefix="1"/);
      expect(parts.get("xl/styles.xml")).toMatch(/<cellXfs [^>]*>[\s\S]*<xf [^>]*pivotButton="1"/);
    }
  );
});

describe("what an XLSX keeps beyond attributes", () => {
  it("keeps the workbook extensions that stand alone, and only those", async () => {
    const { parts } = await throughRead(p =>
      replace(
        p,
        "xl/workbook.xml",
        /<\/workbook>/,
        '<extLst><ext uri="{79F54976-1DA5-4618-B147-4CDE4B953A38}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:workbookPr defaultImageDpi="220"/></ext><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicerCaches><x14:slicerCache r:id="rId9"/></x14:slicerCaches></ext></extLst></workbook>'
      )
    );
    const workbook = parts.get("xl/workbook.xml")!;
    expect(workbook).toMatch(/defaultImageDpi="220"/);
    expect(workbook).not.toMatch(/slicerCache/);
  });

  it("keeps a workbook's own table styles, whose formats it writes at the indices it read them at", async () => {
    const { parts } = await throughRead(p => {
      replace(
        p,
        "xl/styles.xml",
        /<dxfs count="0"\/>|<dxfs count="0"><\/dxfs>/,
        '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>'
      );
      replace(
        p,
        "xl/styles.xml",
        /<tableStyles[^>]*\/>/,
        '<tableStyles count="1" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"><tableStyle name="Mine" pivot="0" count="1"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles>'
      );
    });
    const styles = parts.get("xl/styles.xml")!;
    expect(styles).toMatch(
      /<tableStyle name="Mine" pivot="0" count="1"><tableStyleElement type="wholeTable" dxfId="0"\/>/
    );
    expect(styles).toMatch(/<dxfs count="1"><dxf><font><b\/><\/font><\/dxf>/);
  });
});

describe("typed in every format", () => {
  for (const format of ["xlsb", "xls"] as const) {
    it(`a sheet view's showZeros and showFormulas, and baseColWidth, through ${format}`, async () => {
      const { parts } = await throughRead(p => {
        replace(
          p,
          SHEET,
          /<sheetFormatPr /,
          '<sheetViews><sheetView showZeros="0" showFormulas="1" workbookViewId="0"/></sheetViews><sheetFormatPr baseColWidth="10" '
        );
      }, format);
      expect(parts.get(SHEET)).toMatch(/<sheetView [^>]*showZeros="0"/);
      expect(parts.get(SHEET)).toMatch(/<sheetView [^>]*showFormulas="1"/);
      expect(parts.get(SHEET)).toMatch(/<sheetFormatPr [^>]*baseColWidth="10"/);
    });
  }
});

describe("a binary format", () => {
  it("writes the workbook and calculation flags XLSB's records hold, rather than reporting them", async () => {
    const parts = await workbookXlsx();
    replace(
      parts,
      "xl/workbook.xml",
      /<workbookPr[^>]*\/>/,
      '<workbookPr codeName="Book" backupFile="1" updateLinks="never"/>'
    );
    replace(parts, "xl/workbook.xml", /<calcPr /, '<calcPr calcMode="manual" fullPrecision="0" ');
    const xlsb = await Workbook.toBuffer(await Workbook.read(packZipSync(parts)), {
      format: "xlsb"
    });
    const workbook = new TextDecoder().decode(
      unpackZipSync(await Workbook.toBuffer(await Workbook.read(xlsb))).get("xl/workbook.xml")!.data
    );
    for (const attribute of ['codeName="Book"', 'backupFile="1"', 'updateLinks="never"']) {
      expect(workbook).toMatch(new RegExp(`<workbookPr [^>]*${attribute}`));
    }
    for (const attribute of ['calcMode="manual"', 'fullPrecision="0"']) {
      expect(workbook).toMatch(new RegExp(`<calcPr [^>]*${attribute}`));
    }
  });

  it("reports what it kept from an XLSX and cannot hold, rather than leaving it behind in silence", async () => {
    const parts = await workbookXlsx();
    replace(parts, SHEET, /<row r="1"/, '<row r="1" thickBot="1"');
    const wb = await Workbook.read(packZipSync(parts));
    await expect(Workbook.toBuffer(wb, { format: "xlsb" })).rejects.toThrow(
      /<row> attributes kept from an XLSX/
    );
    await expect(Workbook.toBuffer(wb, { format: "xls" })).rejects.toThrow(
      /<row> attributes kept from an XLSX/
    );
  });
});
