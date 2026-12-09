/**
 * `Workbook.getActiveSheet` / `Workbook.setActiveSheet` — the sheet a workbook opens on (issue #287).
 *
 * Choosing it used to mean assigning `wb.views` by hand, and that got two things wrong that nothing reported:
 *
 * - **`activeTab` is a position on the tab bar, chartsheets included.** The examples computed it among the worksheets
 *   only, which names the wrong sheet once a chartsheet comes first.
 * - **A selected tab stays selected.** A file Excel wrote has its active tab selected (`tabSelected`), so moving
 *   `activeTab` alone opened the workbook with two tabs selected — `[Group]` mode, where an edit to one sheet is made
 *   to both.
 *
 * And because the active tab is a position, removing a sheet before it silently made its neighbour active.
 *
 * The writers then disagreed about the same model: XLSB and XLS selected the active sheet's tab, XLSX wrote whatever
 * the model stated — none, for a workbook built here — and all three opened on a sheet hidden after it was made active,
 * which Excel never writes. They now ask one function (`writtenSelection`).
 */
import { extractAll } from "@archive/unzip/extract";
import { Chartsheet, Stream, Workbook, Worksheet } from "@excel";
import { ExcelArgumentError, ExcelStreamStateError } from "@excel/errors";
import { describe, expect, it } from "vitest";

const CHART = {
  chart: {
    type: "bar",
    series: [{ name: "S", categories: "A!$A$1:$A$1", values: "A!$B$1:$B$1" }]
  }
} as never;

/** Worksheet `A`, chartsheet `C`, worksheets `B` and `D`: tab positions 0–3, worksheet positions 0–2. */
function interleaved(): Workbook.Handle {
  const wb = Workbook.create();
  Worksheet.addAoa(Workbook.addWorksheet(wb, "A"), [["x", 1]]);
  Workbook.addChartsheet(wb, "C", CHART);
  Workbook.addWorksheet(wb, "B");
  Workbook.addWorksheet(wb, "D");
  return wb;
}

/** The active sheet's name, whichever kind it is — told apart as a caller would, with `Chartsheet.isChartsheet`. */
function activeName(wb: Workbook.Handle): string | undefined {
  const sheet = Workbook.getActiveSheet(wb);
  if (sheet === undefined) {
    return undefined;
  }
  return Chartsheet.isChartsheet(sheet) ? Chartsheet.getName(sheet) : Worksheet.getName(sheet);
}

/** Each worksheet's `tabSelected` in the first window, by name. */
function selection(wb: Workbook.Handle): Record<string, boolean> {
  return Object.fromEntries(
    Workbook.listWorksheets(wb).map(ws => [
      Worksheet.getName(ws),
      ws.views.some(view => (view.workbookViewId ?? 0) === 0 && view.tabSelected === true)
    ])
  );
}

/** Write `wb` as `format` and read it back. */
async function roundTrip(
  wb: Workbook.Handle,
  format: "xlsx" | "xlsb" | "xls" = "xlsx"
): Promise<Workbook.Handle> {
  return Workbook.read(
    await Workbook.toBuffer(wb, { format, ...(format === "xlsx" ? {} : { unsupported: "ignore" }) })
  );
}

describe("Workbook.getActiveSheet", () => {
  it("is the first tab when the workbook names none, as in Excel", () => {
    expect(activeName(interleaved())).toBe("A");
  });

  it("is undefined for a workbook with no sheet", () => {
    expect(Workbook.getActiveSheet(Workbook.create())).toBeUndefined();
  });

  it("returns the worksheet's own handle", () => {
    const wb = interleaved();
    const b = Workbook.getWorksheet(wb, "B")!;
    Workbook.setActiveSheet(wb, b);
    expect(Workbook.getActiveSheet(wb)).toBe(b);
  });

  it("returns the chartsheet's handle, the same one each time", () => {
    // A chartsheet's handle was rebuilt on every lookup, so no two compared equal.
    const wb = interleaved();
    const c = Workbook.getChartsheet(wb, "C")!;
    Workbook.setActiveSheet(wb, c);
    expect(Workbook.getActiveSheet(wb)).toBe(c);
    expect(Workbook.listChartsheets(wb)[0]).toBe(c);
  });

  it("is the last visible tab when the window names one past the end", () => {
    const wb = interleaved();
    wb.views = [{ activeTab: 9 } as never];
    expect(activeName(wb)).toBe("D");
  });

  it("is the next visible sheet when the active one has been hidden since", () => {
    // `state` is a plain field, so nothing sees the assignment; Excel would have moved on to the next visible tab.
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "B");
    Workbook.getWorksheet(wb, "B")!.state = "hidden";
    expect(activeName(wb)).toBe("D");
    Workbook.getWorksheet(wb, "D")!.state = "veryHidden";
    expect(activeName(wb)).toBe("C");
  });
});

describe("Chartsheet.isChartsheet", () => {
  it("tells a chartsheet from a worksheet", () => {
    const wb = interleaved();
    expect(Chartsheet.isChartsheet(Workbook.getChartsheet(wb, "C"))).toBe(true);
    expect(Chartsheet.isChartsheet(Workbook.getWorksheet(wb, "A"))).toBe(false);
    expect(Chartsheet.isChartsheet(undefined)).toBe(false);
    expect(Chartsheet.isChartsheet({ _model: null })).toBe(false);
  });
});

describe("Workbook.setActiveSheet", () => {
  it("counts chartsheets in the tab position", () => {
    // `B` is the second worksheet but the third tab. Counted among the worksheets, `activeTab` named `C`.
    const wb = interleaved();
    Workbook.setActiveSheet(wb, Workbook.getWorksheet(wb, "B")!);
    expect(wb.views[0]!.activeTab).toBe(2);
    expect(activeName(wb)).toBe("B");
  });

  it("takes a name, compared as Excel compares sheet names", () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "d");
    expect(activeName(wb)).toBe("D");
  });

  it("takes a chartsheet, as a handle or by name", () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, Workbook.getChartsheet(wb, "C")!);
    expect(wb.views[0]!.activeTab).toBe(1);
    expect(activeName(wb)).toBe("C");
    // Selected by hand, then another sheet chosen: the chartsheet's selection is taken off.
    Chartsheet.setTabSelected(Workbook.getChartsheet(wb, "C")!, true);
    Workbook.setActiveSheet(wb, "a");
    expect(Chartsheet.isTabSelected(Workbook.getChartsheet(wb, "C")!)).toBe(false);
  });

  it("leaves only the active sheet's tab selected", async () => {
    const wb = interleaved();
    Workbook.getWorksheet(wb, "A")!.views = [{ tabSelected: true, zoomScale: 150 }];
    Workbook.setActiveSheet(wb, "D");
    // The selection is taken off A — the flag is the only thing that changed in its view — and D needs none: the
    // writers select the active tab.
    expect(Workbook.getWorksheet(wb, "A")!.views).toEqual([{ tabSelected: false, zoomScale: 150 }]);
    expect(Workbook.getWorksheet(wb, "D")!.views).toEqual([]);
    expect(selection(await roundTrip(wb))).toEqual({ A: false, B: false, D: true });
  });

  it("keeps the other settings of the first window, and brings its first tab back to show the active one", async () => {
    const wb = interleaved();
    wb.views = [
      {
        x: 10,
        y: 20,
        width: 30000,
        height: 18000,
        firstSheet: 3,
        activeTab: 3,
        visibility: "visible"
      }
    ];
    Workbook.setActiveSheet(wb, "A");
    // The window keeps its scroll; the file brings it back far enough to show the active tab.
    expect(wb.views[0]).toMatchObject({ firstSheet: 3, activeTab: 0 });
    expect((await roundTrip(wb)).views).toEqual([
      {
        x: 10,
        y: 20,
        width: 30000,
        height: 18000,
        firstSheet: 0,
        activeTab: 0,
        visibility: "visible"
      }
    ]);
  });

  it("refuses a hidden sheet, which Excel cannot open on, and changes nothing", () => {
    const wb = interleaved();
    Workbook.getWorksheet(wb, "B")!.state = "hidden";
    expect(() => Workbook.setActiveSheet(wb, "B")).toThrow(ExcelArgumentError);
    expect(wb.views).toEqual([]);
  });

  it.each([
    ["an unknown name", "Nope"],
    ["another workbook's sheet", Workbook.addWorksheet(Workbook.create(), "A")],
    ["a number", 1],
    ["nothing", undefined]
  ])("refuses %s, naming the argument", (_, sheet) => {
    const wb = interleaved();
    let error: unknown;
    try {
      Workbook.setActiveSheet(wb, sheet as never);
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(ExcelArgumentError);
    expect((error as ExcelArgumentError).field).toBe("sheet");
    expect((error as Error).message).toMatch(/^Workbook\.setActiveSheet: sheet must be/);
  });
});

describe("removing a sheet", () => {
  it("keeps the same sheet active when one before it goes", () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "D");
    Workbook.removeWorksheet(wb, "A");
    expect(activeName(wb)).toBe("D");
    Workbook.removeChartsheet(wb, "C");
    expect(activeName(wb)).toBe("D");
    expect(wb.views[0]!.activeTab).toBe(1);
  });

  it("activates the next visible sheet when the active one goes, and selects it", async () => {
    const wb = interleaved();
    Workbook.getWorksheet(wb, "B")!.state = "hidden";
    Workbook.setActiveSheet(wb, "C");
    Workbook.removeChartsheet(wb, "C");
    expect(activeName(wb)).toBe("D");
    expect(selection(await roundTrip(wb))).toEqual({ A: false, B: false, D: true });
  });

  it("activates the previous one when the active sheet was the last", async () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "D");
    Workbook.removeWorksheet(wb, "D");
    expect(activeName(wb)).toBe("B");
    expect(selection(await roundTrip(wb))).toEqual({ A: false, B: true });
  });

  it("moves the window's first tab with the sheets", () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "D");
    wb.views[0]!.firstSheet = 2;
    Workbook.removeWorksheet(wb, "A");
    expect(wb.views[0]).toMatchObject({ firstSheet: 1, activeTab: 2 });
  });
});

describe("through every container", () => {
  it.each(["xlsx", "xlsb"] as const)(
    "opens on the chosen sheet, alone selected, in %s",
    async format => {
      const wb = interleaved();
      // As a file Excel wrote: its first tab selected.
      Workbook.getWorksheet(wb, "A")!.views = [{ tabSelected: true }];
      const read = await Workbook.read(
        await Workbook.toBuffer(wb, {
          format,
          ...(format === "xlsb" ? { unsupported: "ignore" } : {})
        })
      );
      Workbook.setActiveSheet(read, "B");

      const back = await Workbook.read(
        await Workbook.toBuffer(read, {
          format,
          ...(format === "xlsb" ? { unsupported: "ignore" } : {})
        })
      );
      expect(activeName(back)).toBe("B");
      // Matched rather than equal: the XLSB reader keeps a chartsheet it cannot model as a placeholder worksheet.
      expect(selection(back)).toMatchObject({ A: false, B: true, D: false });
    }
  );

  it("maps the tab position to the worksheet in xls, which has no chartsheets", async () => {
    // The chartsheet is dropped, so the tab position 2 that names `B` is worksheet 1. Used as a worksheet index it
    // named `D`.
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "B");
    const back = await Workbook.read(
      await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" })
    );
    expect(activeName(back)).toBe("B");
    expect(selection(back)).toEqual({ A: false, B: true, D: false });
  });

  it("opens xls on the worksheet after an active chartsheet", async () => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "C");
    const back = await Workbook.read(
      await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" })
    );
    expect(activeName(back)).toBe("B");
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "selects the first tab of a workbook that names none, in %s",
    async format => {
      // As Excel writes every file. XLSX alone wrote no selection, so it opened with no tab highlighted.
      const wb = Workbook.create();
      Workbook.addWorksheet(wb, "A");
      Workbook.addWorksheet(wb, "B");
      expect(selection(await roundTrip(wb, format))).toEqual({ A: true, B: false });
    }
  );

  it("writes exactly one selected sheet view in xlsx", async () => {
    const wb = Workbook.create();
    Workbook.addWorksheet(wb, "A");
    Workbook.addWorksheet(wb, "B");
    Workbook.setActiveSheet(wb, "B");
    const parts = await extractAll(await Workbook.toBuffer(wb));
    const selected = [...parts.keys()]
      .filter(path => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
      .filter(path => new TextDecoder().decode(parts.get(path)!.data).includes('tabSelected="1"'));
    expect(selected).toEqual(["xl/worksheets/sheet2.xml"]);
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "opens on the next visible sheet when the active one was hidden, in %s",
    async format => {
      // The file said "open on a hidden sheet" and kept that sheet selected — a file Excel never writes.
      const wb = interleaved();
      Workbook.setActiveSheet(wb, "B");
      Workbook.getWorksheet(wb, "B")!.state = "hidden";
      const back = await roundTrip(wb, format);
      expect(activeName(back)).toBe("D");
      expect(selection(back)).toMatchObject({ A: false, B: false, D: true });
      // Decided for the file only: the workbook still says what it was told.
      expect(wb.views[0]!.activeTab).toBe(2);
    }
  );

  it.each(["xlsx", "xlsb"] as const)("selects an active chartsheet's tab in %s", async format => {
    const wb = interleaved();
    Workbook.setActiveSheet(wb, "C");
    Workbook.getChartsheet(wb, "C")!._model.tabSelected = undefined;
    const back = await roundTrip(wb, format);
    expect(activeName(back)).toBe("C");
    expect(selection(back)).toMatchObject({ A: false, B: false, D: false });
    if (format === "xlsx") {
      expect(Chartsheet.isTabSelected(Workbook.getChartsheet(back, "C")!)).toBe(true);
    }
  });
});

describe("on a streaming writer", () => {
  /** A writer with sheets `A`, `B` and `C`, each given one row, in `format`. */
  function writer(
    format: "xlsx" | "xlsb",
    options: Record<string, { views?: never; state?: "hidden" }> = {}
  ): Stream.WorkbookWriter {
    const wb = new Stream.WorkbookWriter({ format });
    for (const name of ["A", "B", "C"]) {
      Workbook.addWorksheet(wb, name, options[name] ?? {});
    }
    return wb;
  }

  async function finish(wb: Stream.WorkbookWriter): Promise<Workbook.Handle> {
    for (const ws of Workbook.listWorksheets(wb)) {
      ws.addRow([Worksheet.getName(ws as never)]);
      ws.commit();
    }
    return Workbook.read(await wb.toBuffer());
  }

  it.each(["xlsx", "xlsb"] as const)(
    "opens on the chosen sheet, alone selected, in %s",
    async format => {
      const wb = writer(format);
      const b = Workbook.getWorksheet(wb, "B")!;
      Workbook.setActiveSheet(wb, b);
      expect(Workbook.getActiveSheet(wb)).toBe(b);
      const back = await finish(wb);
      expect(activeName(back)).toBe("B");
      // No sheet is written selected: a streamed sheet cannot know the active one, and Excel selects the active tab of a
      // file that selects none. The XLSB writer marked the first sheet, so `activeTab: 1` opened with A and B selected.
      expect(selection(back)).toEqual({ A: false, B: false, C: false });
    }
  );

  it("can be chosen after the sheets' rows are written, since the window is written last", async () => {
    const wb = writer("xlsx");
    for (const ws of Workbook.listWorksheets(wb)) {
      ws.addRow([1]);
      ws.commit();
    }
    Workbook.setActiveSheet(wb, "C");
    expect(activeName(await Workbook.read(await wb.toBuffer()))).toBe("C");
  });

  it("takes the selection off a sheet not written yet", async () => {
    const wb = writer("xlsb", { A: { views: [{ tabSelected: true }] as never } });
    Workbook.setActiveSheet(wb, "B");
    const back = await finish(wb);
    expect(selection(back)).toMatchObject({ A: false });
  });

  it("refuses when another sheet was written with its tab selected, rather than open with two", () => {
    // An XLSX sheet writes its views as it is added.
    const wb = writer("xlsx", { A: { views: [{ tabSelected: true }] as never } });
    expect(() => Workbook.setActiveSheet(wb, "B")).toThrow(ExcelStreamStateError);
    expect(wb.views).toEqual([]);
  });

  it.each(["xlsx", "xlsb"] as const)(
    "judges a written sheet by what the file says, not by its views since, in %s",
    async format => {
      // Written selected, then its view changed: the file still selects A, so choosing B would open with both.
      const wb = writer(format, { A: { views: [{ tabSelected: true }] as never } });
      const a = Workbook.getWorksheet(wb, "A")!;
      Stream.commitRow(a.addRow([1]));
      a.views[0]!.tabSelected = false;
      expect(() => Workbook.setActiveSheet(wb, "B")).toThrow(ExcelStreamStateError);
    }
  );

  it.each(["xlsx", "xlsb"] as const)(
    "allows a change the file allows, whatever a written sheet's views say since, in %s",
    async format => {
      // Written without a selection, then given one: the file selects nothing, so B can be chosen.
      const wb = writer(format);
      const a = Workbook.getWorksheet(wb, "A")!;
      Stream.commitRow(a.addRow([1]));
      a.views.push({ tabSelected: true });
      Workbook.setActiveSheet(wb, "B");
      const back = await finish(wb);
      expect(activeName(back)).toBe("B");
      expect(selection(back)).toMatchObject({ A: false });
    }
  );

  it("refuses a hidden sheet, a sheet of another writer, and a committed writer", async () => {
    const wb = writer("xlsx", { C: { state: "hidden" } });
    expect(() => Workbook.setActiveSheet(wb, "C")).toThrow(ExcelArgumentError);
    expect(() => Workbook.setActiveSheet(wb, Workbook.getWorksheet(writer("xlsx"), "A")!)).toThrow(
      ExcelArgumentError
    );
    await finish(wb);
    expect(() => Workbook.setActiveSheet(wb, "A")).toThrow(ExcelStreamStateError);
  });

  it.each(["xlsx", "xlsb"] as const)(
    "opens on the next visible sheet when the active one is hidden, in %s",
    async format => {
      const wb = writer(format, { B: { state: "hidden" } });
      wb.views = [{ activeTab: 1 } as never];
      expect(Worksheet.getName(Workbook.getActiveSheet(wb) as never)).toBe("C");
      expect(activeName(await finish(wb))).toBe("C");
    }
  );
});

describe("a workbook with two windows", () => {
  // XLSX only: the XLSB writer writes one `BrtBookView` and reports a second window as a loss.
  it.each(["xlsx"] as const)(
    "writes each window's active tab on a visible sheet, and selects it there, in %s",
    async format => {
      const wb = interleaved();
      wb.views = [{ activeTab: 0 }, { activeTab: 2, firstSheet: 3 }];
      Workbook.getWorksheet(wb, "B")!.state = "hidden";
      for (const name of ["A", "B", "D"]) {
        Workbook.getWorksheet(wb, name)!.views = [
          {},
          { workbookViewId: 1, tabSelected: name === "B" }
        ];
      }
      const back = await Workbook.read(await Workbook.toBuffer(wb, { format }));
      // The second window named the hidden B: it opens on D, the next visible tab, with its bar showing D.
      expect(back.views[1]).toMatchObject({ activeTab: 3, firstSheet: 3 });
      const inSecond = (name: string) =>
        Workbook.getWorksheet(back, name)!.views.find(view => view.workbookViewId === 1)
          ?.tabSelected;
      expect([inSecond("A"), inSecond("B"), inSecond("D")]).toEqual([false, false, true]);
    }
  );
});

describe("a streamed hidden sheet", () => {
  it.each(["xlsx", "xlsb"] as const)("is never written selected, in %s", async format => {
    const wb = new Stream.WorkbookWriter({ format });
    Workbook.addWorksheet(wb, "A");
    Workbook.addWorksheet(wb, "H", { state: "hidden", views: [{ tabSelected: true }] });
    for (const ws of Workbook.listWorksheets(wb)) {
      ws.addRow(["x"]);
      ws.commit();
    }
    const back = await Workbook.read(await wb.toBuffer());
    expect(selection(back)).toMatchObject({ H: false });
  });
});
