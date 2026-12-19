import { packagePartNames } from "@excel/utils/package-part-names";
import { describe, expect, it } from "vitest";

describe("packagePartNames", () => {
  it("respells a target as the name its entry is read under, in its own form", () => {
    const names = packagePartNames();
    names.add("xl/workbook.xml");
    // Read as `xl/media/Logo.PNG`: Excel's words in Excel's spelling, the rest as the package spells it.
    names.add("XL/Media/Logo.PNG");
    expect(names.respellTarget("xl/workbook.xml", "MEDIA/logo.png")).toBe("media/Logo.PNG");
    expect(names.respellTarget("xl/workbook.xml", "/xl/media/logo.png")).toBe("/xl/media/Logo.PNG");
  });

  it("keeps a target that names no entry as it is written", () => {
    // A relationship to another file that does not say it is external, or to a part the package lost, is no part's
    // name: respelling it as one of Excel's — `Workbook.xlsx` as `workbook.xlsx` — would change where it points.
    const names = packagePartNames();
    names.add("xl/workbook.xml");
    expect(names.respellTarget("xl/workbook.xml", "Workbook.xlsx")).toBe("Workbook.xlsx");
    expect(names.respellTarget("xl/workbook.xml", "../Book1.xlsx")).toBe("../Book1.xlsx");
  });

  it("rebases a target from a part read under another name", () => {
    const names = packagePartNames();
    names.add("pkg/a/item.xml");
    names.add("pkg/media/pic.png");
    names.rename("pkg/a/item.xml", "xl/worksheets/sheet1.xml");
    expect(names.respellTarget("xl/worksheets/sheet1.xml", "../media/pic.png")).toBe(
      "../../pkg/media/pic.png"
    );
    // One naming nothing keeps its spelling, and still resolves to what it resolved to.
    expect(names.respellTarget("xl/worksheets/sheet1.xml", "../Gone.xml")).toBe(
      "../../pkg/Gone.xml"
    );
  });

  it("names a part as the package spells it", () => {
    const names = packagePartNames();
    names.add("/XL/WORKSHEETS/SHEET1.XML");
    names.add("pkg/Data.xml");
    names.rename("pkg/Data.xml", "xl/worksheets/sheet2.xml");
    expect(names.declaredName("xl/worksheets/sheet1.xml")).toBe("XL/WORKSHEETS/SHEET1.XML");
    expect(names.declaredName("xl/worksheets/sheet2.xml")).toBe("pkg/Data.xml");
    expect(names.declaredName("xl/missing.xml")).toBe("xl/missing.xml");
  });
});
