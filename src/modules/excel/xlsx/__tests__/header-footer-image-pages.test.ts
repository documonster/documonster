/**
 * A header or footer picture is on the pages its `applyTo` says. Excel holds one picture for each section of each
 * page set — the odd (and every) page's, the even pages', the first page's — and names the shape for both: `LH`,
 * `LHEVEN`, `LHFIRST`. The model used to treat the section as the slot, so a picture on the even pages replaced the
 * odd pages' one beside it, and every shape was written under the bare section name, so Excel showed an even-page
 * picture on the odd pages.
 */
import { extractAll } from "@archive/unzip/extract";
import { HeaderFooterImage, Image, Watermark, Workbook, Worksheet } from "@excel/index";
import { describe, expect, it } from "vitest";

const PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

function sheetWithPictures() {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  const imageId = Image.add(wb, { base64: PNG, extension: "png" });
  return { wb, ws, imageId };
}

async function vmlShapeIds(bytes: Uint8Array): Promise<string[]> {
  for (const [name, entry] of await extractAll(bytes)) {
    if (/xl\/drawings\/vmlDrawing.*\.vml$/.test(name)) {
      return [
        ...new TextDecoder().decode(entry.data).matchAll(/<v:shape [^>]*\bid="([A-Z]+)"/g)
      ].map(m => m[1]!);
    }
  }
  return [];
}

const placed = (ws: Parameters<typeof HeaderFooterImage.list>[0]) =>
  HeaderFooterImage.list(ws).map(image => `${image.position}:${image.applyTo ?? "odd"}`);

describe("header and footer pictures on odd, even and first pages", () => {
  it("keeps a picture on the odd pages beside one on the even pages of the same section", () => {
    const { ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "LH" });
    HeaderFooterImage.set(ws, { imageId, position: "LH", applyTo: "even" });
    expect(placed(ws)).toEqual(["LH:odd", "LH:even"]);
    // A second picture for the same pages replaces the first.
    HeaderFooterImage.set(ws, { imageId, position: "LH", applyTo: "even", width: 10 });
    expect(placed(ws)).toEqual(["LH:odd", "LH:even"]);
    expect(HeaderFooterImage.list(ws)[1]!.width).toBe(10);
  });

  it("copies the odd pages' pictures onto the pages it gives the sheet, as their text is copied", () => {
    const { ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CH" });
    HeaderFooterImage.set(ws, { imageId, position: "RF", applyTo: "first" });
    expect(ws.headerFooter.firstHeader).toBe("&C&G");
    expect(placed(ws)).toEqual(["CH:odd", "CH:first", "RF:first"]);
  });

  it("names each shape for its section and pages, and reads them back so (XLSX and XLSB)", async () => {
    const { wb, ws, imageId } = sheetWithPictures();
    ws.headerFooter.differentOddEven = true;
    ws.headerFooter.differentFirst = true;
    HeaderFooterImage.set(ws, { imageId, position: "CH" });
    HeaderFooterImage.set(ws, { imageId, position: "LH", applyTo: "even" });
    HeaderFooterImage.set(ws, { imageId, position: "RF", applyTo: "first" });
    const xlsx = await Workbook.toBuffer(wb);
    expect(await vmlShapeIds(xlsx)).toEqual(["CH", "LHEVEN", "RFFIRST"]);
    for (const bytes of [xlsx, await Workbook.toBuffer(wb, { format: "xlsb" })]) {
      const back = await Workbook.read(bytes);
      expect(placed(Workbook.getWorksheets(back)[0]!)).toEqual(["CH:odd", "LH:even", "RF:first"]);
    }
  });

  it("writes a picture on every page once for each page set the sheet has", async () => {
    const { wb, ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CF", applyTo: "all" });
    expect(await vmlShapeIds(await Workbook.toBuffer(wb))).toEqual(["CF", "CFEVEN", "CFFIRST"]);
  });

  it("keeps a picture on every page on the pages another picture does not replace", () => {
    const { ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CH", applyTo: "all" });
    expect(placed(ws)).toEqual(["CH:odd", "CH:even", "CH:first"]);
    HeaderFooterImage.set(ws, { imageId, position: "CH", applyTo: "even", width: 10 });
    expect(placed(ws).sort()).toEqual(["CH:even", "CH:first", "CH:odd"]);
    expect(HeaderFooterImage.list(ws).find(image => image.applyTo === "even")!.width).toBe(10);
  });

  it("takes a picture off only the pages it is asked to", () => {
    const { ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CH", applyTo: "all" });
    expect(HeaderFooterImage.remove(ws, "CH", { applyTo: "even" })).toBe(true);
    expect(placed(ws)).toEqual(["CH:odd", "CH:first"]);
    expect(ws.headerFooter.evenHeader ?? null).toBeNull();
    expect(ws.headerFooter.oddHeader).toBe("&C&G");
    expect(HeaderFooterImage.remove(ws, "CH", { applyTo: "even" })).toBe(false);
    expect(HeaderFooterImage.remove(ws, "CH")).toBe(true);
    expect(placed(ws)).toEqual([]);
  });

  it("removes a watermark from its own pages, leaving another picture of the section on others", () => {
    const { wb, ws, imageId } = sheetWithPictures();
    const other = Image.add(wb, { base64: PNG, extension: "png" });
    HeaderFooterImage.set(ws, { imageId: other, position: "CH", applyTo: "first" });
    Watermark.set(ws, { imageId, mode: "header" });
    expect(placed(ws)).toEqual(["CH:first", "CH:odd"]);
    expect(Watermark.remove(ws)).toBe(true);
    expect(placed(ws)).toEqual(["CH:first"]);
    expect(ws.headerFooter.firstHeader).toBe("&C&G");
  });

  it("removes a watermark's copy on pages the sheet was given after it", () => {
    const { ws, imageId } = sheetWithPictures();
    Watermark.set(ws, { imageId, mode: "header" });
    // Different even pages, given for another picture, copy the watermark onto them.
    HeaderFooterImage.set(ws, { imageId, position: "RH", applyTo: "even" });
    expect(placed(ws)).toEqual(["CH:odd", "CH:even", "RH:even"]);
    expect(Watermark.remove(ws)).toBe(true);
    expect(placed(ws)).toEqual(["RH:even"]);
    expect(ws.headerFooter.oddHeader ?? null).toBeNull();
    expect(ws.headerFooter.evenHeader).toBe("&R&G");
  });

  it("removes a watermark's copies after the sheet's model is set on another sheet", () => {
    const { wb, ws, imageId } = sheetWithPictures();
    Watermark.set(ws, { imageId, mode: "header" });
    HeaderFooterImage.set(ws, { imageId, position: "RH", applyTo: "even" });
    const copy = Workbook.addWorksheet(wb, "Copy");
    Worksheet.setModel(copy, { ...Worksheet.getModel(ws), name: "Copy" });
    expect(Watermark.remove(copy)).toBe(true);
    expect(placed(copy)).toEqual(["RH:even"]);
    expect(copy.headerFooter.evenHeader).toBe("&R&G");
  });

  it("does not leave two pictures on a page whose text the odd pages' replaces", () => {
    const { ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CH", applyTo: "all" });
    ws.headerFooter.differentOddEven = false;
    ws.headerFooter.evenHeader = null;
    HeaderFooterImage.set(ws, { imageId, position: "LH", applyTo: "even" });
    expect(placed(ws).filter(entry => entry === "CH:even")).toHaveLength(1);
  });

  it("lists a picture on the odd pages the same before and after a save", async () => {
    const { wb, ws, imageId } = sheetWithPictures();
    HeaderFooterImage.set(ws, { imageId, position: "CH", applyTo: "odd", width: 40, height: 20 });
    const back = await Workbook.read(await Workbook.toBuffer(wb));
    expect(HeaderFooterImage.list(Workbook.getWorksheets(back)[0]!)).toEqual(
      HeaderFooterImage.list(ws)
    );
  });

  it("ends a watermark when a picture replaces it on one of its pages", () => {
    const { ws, imageId } = sheetWithPictures();
    Watermark.set(ws, { imageId, mode: "header" });
    HeaderFooterImage.set(ws, { imageId, position: "CH", width: 10 });
    expect(Watermark.get(ws)).toBeUndefined();
    expect(Watermark.remove(ws)).toBe(false);
    expect(HeaderFooterImage.list(ws)[0]!.width).toBe(10);
  });

  it("keeps the text the new pages already had when it gives the sheet them", () => {
    const { ws, imageId } = sheetWithPictures();
    ws.headerFooter.oddHeader = "&COdd";
    ws.headerFooter.evenHeader = "&LEven";
    HeaderFooterImage.set(ws, { imageId, position: "RH", applyTo: "even" });
    expect(ws.headerFooter.evenHeader).toBe("&LEven&R&G");
    expect(placed(ws)).toEqual(["RH:even"]);
  });

  it("reads ampersands and font names as Excel does when it places a picture", () => {
    const { ws, imageId } = sheetWithPictures();
    ws.headerFooter.oddHeader = '&"Arial,Bold"Fish &&G chips&RPage';
    HeaderFooterImage.set(ws, { imageId, position: "CH" });
    // `&&G` is an ampersand and a G, not a picture: the centre section, which the text starts in, gains one.
    expect(ws.headerFooter.oddHeader).toBe('&G&"Arial,Bold"Fish &&G chips&RPage');
    HeaderFooterImage.remove(ws, "CH");
    expect(ws.headerFooter.oddHeader).toBe('&"Arial,Bold"Fish &&G chips&RPage');
  });
});
