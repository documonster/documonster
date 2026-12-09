/**
 * Panes and the auto-filter, through the public surface.
 *
 * Both were model fields with no setter. The only way to freeze a header row was
 * `Worksheet.setModel(sheet, { ...Worksheet.getModel(sheet), views: [{ state: "frozen", xSplit: 1, … }] })`,
 * which asks a caller to know three things that are not obvious:
 *
 * - `xSplit` counts **columns** and `ySplit` **rows**, despite reading like coordinates;
 * - for a *split* view the same two fields are twips, not counts;
 * - `topLeftCell` is not an independent choice — it must be the first cell outside the frozen region, or the
 *   sheet scrolls somewhere the author did not ask for.
 *
 * Two examples in this repository did exactly that and each carried a comment naming the member that would
 * close the gap. These tests are what those comments were owed.
 */
import { Workbook, Worksheet } from "@excel";
import { autoFilter } from "@excel/core/worksheet-core";
import { describe, expect, it } from "vitest";

/**
 * The sheet's first view as the file holds it — `xSplit`, `topLeftCell`, `activePane` — which is what `freeze` and
 * `split` are responsible for. (`Worksheet.getPanes` reports the panes in the setters' own words; see
 * `surface/__tests__/r4-contracts.test.ts`.)
 */
function view(ws: Worksheet.Handle): Record<string, unknown> | undefined {
  return ws.views[0] as Record<string, unknown> | undefined;
}

/** A sheet with a little data, so a pane has something to hold. */
function sheet(): Worksheet.Handle {
  const handle = Workbook.create();
  const created = Workbook.addWorksheet(handle, "S");
  Worksheet.addAoa(created, [
    ["Region", "Units", "Cost"],
    ["APAC", 1, 2],
    ["EMEA", 3, 4]
  ]);
  return created;
}

describe("Worksheet.freeze", () => {
  it("holds the given number of columns and rows", () => {
    const target = sheet();
    Worksheet.freeze(target, { columns: 1, rows: 1 });
    expect(view(target)).toMatchObject({ state: "frozen", xSplit: 1, ySplit: 1 });
  });

  it("derives topLeftCell as the first cell outside the frozen region", () => {
    // Not a parameter, because any other value scrolls the sheet somewhere the author did not ask for.
    const target = sheet();
    Worksheet.freeze(target, { columns: 2, rows: 3 });
    expect(view(target)).toMatchObject({ topLeftCell: "C4", activeCell: "C4" });
  });

  it("omits the axis that is not frozen", () => {
    // `xSplit: 0` and "no horizontal freeze" are the same intent and Excel spells the second by omission.
    const target = sheet();
    Worksheet.freeze(target, { rows: 1 });
    const found = view(target) as Record<string, unknown>;
    expect(found.ySplit).toBe(1);
    expect("xSplit" in found).toBe(false);
  });

  it("treats freezing nothing as unfreezing", () => {
    const target = sheet();
    Worksheet.freeze(target, { columns: 1, rows: 1 });
    Worksheet.freeze(target, {});
    expect(Worksheet.getPanes(target)).toBeUndefined();
    // The selection the freeze made stays, as it does when Excel unfreezes.
    expect(view(target)).toEqual({ activeCell: "B2" });
  });

  it("keeps a selection in the part that scrolls, as Excel does", () => {
    const target = sheet();
    target.views = [{ activeCell: "D5" }];
    Worksheet.freeze(target, { columns: 1, rows: 1 });
    expect(view(target)).toMatchObject({ topLeftCell: "B2", activeCell: "D5" });
  });

  it("moves a selection out of the frozen rows and columns", () => {
    // In a frozen row it would be in another pane than the one the file puts the selection in.
    const target = sheet();
    target.views = [{ activeCell: "C1" }];
    Worksheet.freeze(target, { rows: 1 });
    expect(view(target)).toMatchObject({ activeCell: "A2" });
  });

  it("replaces a previous pane rather than adding one", () => {
    // `views` is a list, and two entries is a workbook with two sheet views — not what a second call means.
    const target = sheet();
    Worksheet.freeze(target, { columns: 1, rows: 1 });
    Worksheet.freeze(target, { columns: 2, rows: 2 });
    expect(view(target)).toMatchObject({ xSplit: 2, ySplit: 2 });
    expect(Worksheet.getModel(target).views).toHaveLength(1);
  });

  it("leaves the rest of the view as it was", () => {
    // `freeze` replaced the whole `views` list, so grid lines turned off before it came back on, and the zoom, the
    // direction and the tab selection were lost with nothing to say so.
    const target = sheet();
    target.views = [{ showGridLines: false, zoomScale: 150, rightToLeft: true, tabSelected: true }];
    Worksheet.freeze(target, { rows: 1 });
    expect(target.views).toEqual([
      {
        showGridLines: false,
        zoomScale: 150,
        rightToLeft: true,
        tabSelected: true,
        state: "frozen",
        ySplit: 1,
        topLeftCell: "A2",
        activeCell: "A2"
      }
    ]);
  });

  it("replaces a split pane whole, leaving none of its fields behind", () => {
    const target = sheet();
    Worksheet.split(target, { x: 2000, y: 1000 });
    Worksheet.freeze(target, { rows: 1 });
    expect(view(target)).toEqual({
      state: "frozen",
      ySplit: 1,
      topLeftCell: "A2",
      activeCell: "A2"
    });
  });

  it("keeps the views of the workbook's other windows", () => {
    const target = sheet();
    target.views = [{ zoomScale: 120 }, { workbookViewId: 1, zoomScale: 80 }];
    Worksheet.freeze(target, { rows: 1 });
    expect(target.views[1]).toEqual({ workbookViewId: 1, zoomScale: 80 });
  });
});

describe("Worksheet.unfreeze", () => {
  it("takes the panes out and keeps the rest of the view", () => {
    // It assigned `views = []`, which reset the zoom and turned the grid lines back on.
    const target = sheet();
    target.views = [{ showGridLines: false, zoomScale: 150 }];
    Worksheet.freeze(target, { columns: 1, rows: 1 });
    Worksheet.unfreeze(target);
    expect(target.views).toEqual([{ showGridLines: false, zoomScale: 150, activeCell: "B2" }]);
    expect(Worksheet.getPanes(target)).toBeUndefined();
  });

  it("reports no panes for a view that sets other things and no pane", () => {
    const target = sheet();
    target.views = [{ zoomScale: 150 }];
    expect(Worksheet.getPanes(target)).toBeUndefined();
    expect(Worksheet.panes(target)).toBeUndefined();
  });

  it.each(["xlsx", "xlsb"] as const)("writes the kept settings in %s", async format => {
    const handle = Workbook.create();
    const created = Workbook.addWorksheet(handle, "S");
    created.views = [{ showGridLines: false, zoomScale: 150 }];
    Worksheet.freeze(created, { rows: 1 });
    Worksheet.unfreeze(created);
    const back = await Workbook.read(await Workbook.toBuffer(handle, { format }));
    expect(view(Workbook.listWorksheets(back)[0]!)).toMatchObject({
      showGridLines: false,
      zoomScale: 150
    });
    expect(Worksheet.getPanes(Workbook.listWorksheets(back)[0]!)).toBeUndefined();
  });
});

describe("Worksheet.split", () => {
  it("is a split view, not a frozen one", () => {
    // A different record and a different behaviour: a split pane can be dragged, a frozen one cannot.
    const target = sheet();
    Worksheet.split(target, { x: 2000, y: 1000 });
    expect(view(target)).toMatchObject({
      state: "split",
      xSplit: 2000,
      ySplit: 1000
    });
  });

  it.each([
    [2000, 1000, "bottomRight"],
    [2000, 0, "topRight"],
    [0, 1000, "bottomLeft"]
  ])("puts the cursor in the pane Excel does for (%i, %i)", (x, y, pane) => {
    const target = sheet();
    Worksheet.split(target, { x, y });
    expect(view(target)).toMatchObject({ activePane: pane });
  });
});

describe("Worksheet.setAutoFilter", () => {
  it("sets and clears the range", () => {
    const target = sheet();
    Worksheet.setAutoFilter(target, "A1:C3");
    expect(autoFilter(target)).toBe("A1:C3");
    Worksheet.setAutoFilter(target, null);
    expect(autoFilter(target)).toBeNull();
  });

  it("reports null rather than undefined for a sheet with none", () => {
    expect(autoFilter(sheet())).toBeNull();
  });
});

describe("through both containers", () => {
  it.each(["xlsx", "xlsb"] as const)("round-trips a frozen pane through %s", async format => {
    const handle = Workbook.create();
    const created = Workbook.addWorksheet(handle, "S");
    Worksheet.addAoa(created, [
      ["a", "b"],
      [1, 2]
    ]);
    Worksheet.freeze(created, { columns: 1, rows: 1 });

    const back = Workbook.create();
    await Workbook.read(back, await Workbook.toBuffer(handle, { format }));
    expect(view(Workbook.listWorksheets(back)[0]!)).toMatchObject({
      state: "frozen",
      xSplit: 1,
      ySplit: 1,
      topLeftCell: "B2"
    });
  });

  it.each(["xlsx", "xlsb"] as const)("round-trips an auto-filter through %s", async format => {
    const handle = Workbook.create();
    const created = Workbook.addWorksheet(handle, "S");
    Worksheet.addAoa(created, [
      ["a", "b"],
      [1, 2]
    ]);
    Worksheet.setAutoFilter(created, "A1:B2");

    const back = Workbook.create();
    await Workbook.read(back, await Workbook.toBuffer(handle, { format }));
    expect(autoFilter(Workbook.listWorksheets(back)[0]!)).toBe("A1:B2");
  });

  it("agrees between the containers about the pane", async () => {
    // The two readers fill in different amounts of surrounding view state — zoom, gridlines — so the
    // comparison is over the fields `freeze` sets, which are the ones it is responsible for.
    const handle = Workbook.create();
    const created = Workbook.addWorksheet(handle, "S");
    Worksheet.addAoa(created, [
      ["a", "b"],
      [1, 2]
    ]);
    Worksheet.freeze(created, { columns: 2, rows: 1 });

    const read = async (format: "xlsx" | "xlsb") => {
      const back = Workbook.create();
      await Workbook.read(back, await Workbook.toBuffer(handle, { format }));
      const found = view(Workbook.listWorksheets(back)[0]!) as Record<string, unknown>;
      return {
        state: found.state,
        xSplit: found.xSplit,
        ySplit: found.ySplit,
        topLeftCell: found.topLeftCell
      };
    };
    expect(await read("xlsb")).toEqual(await read("xlsx"));
  });
});
