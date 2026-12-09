/**
 * The active sheet — the tab a workbook opens on — and the selection flags that have to agree with it.
 *
 * **Three fields say it, in two places, and they must not disagree.** The workbook's first window
 * (`workbookView`, `wb.views[0]`) names the active tab by its *position on the tab bar* (`activeTab`), and names
 * the first tab the bar shows (`firstSheet`). Each sheet separately says whether its tab is selected
 * (`tabSelected`, per window). ECMA-376 §18.3.1.87 asks for the two to be "in synch" and lets `activeTab` win a
 * conflict for which sheet is *active* — but a stale `tabSelected` still selects its sheet, so a file read from
 * Excel with its first tab selected and `activeTab` changed by hand opens with **two** tabs selected: Excel's
 * `[Group]` mode, in which an edit to one sheet is applied to both.
 *
 * **A position, not a sheet.** `activeTab` counts chartsheets as well as worksheets, in tab order
 * (`sheetsInTabOrder`). Counting worksheets alone — what assigning `wb.views` by hand invites, and what two examples
 * here did — names the wrong sheet as soon as a chartsheet sits before the active one. And because it is a position,
 * removing a sheet before it would silently make its neighbour active; {@link followSheetRemoval} moves it as Excel
 * does.
 */
import { sheetsInTabOrder } from "@excel/core/sheet-order";
import type { WorkbookData } from "@excel/core/workbook-core";
import { getWorksheets } from "@excel/core/workbook-core";
import type { Worksheet } from "@excel/core/worksheet";
import type { WorksheetState } from "@excel/types";
import { argumentChecks } from "@excel/utils/arguments";
import type { ChartsheetModel } from "@excel/xlsx/xform/sheet/chartsheet-xform";
import { sheetNameKey } from "@utils/name-key";

/** One tab of the tab bar: a worksheet or a chartsheet's model. */
export type SheetTab =
  | { readonly kind: "worksheet"; readonly worksheet: Worksheet }
  | { readonly kind: "chartsheet"; readonly chartsheet: ChartsheetModel };

/** Every sheet in tab order, chartsheets included — the positions `activeTab` and `firstSheet` count. */
export function listTabs(wb: WorkbookData): SheetTab[] {
  type Ordered = { orderNo?: number; sheetNo?: number; tab: SheetTab };
  const worksheets: Ordered[] = getWorksheets(wb).map(worksheet => ({
    orderNo: worksheet.orderNo,
    tab: { kind: "worksheet", worksheet }
  }));
  const chartsheets: Ordered[] = (wb._chartsheets ?? []).map(chartsheet => ({
    orderNo: chartsheet.orderNo,
    sheetNo: chartsheet.sheetNo,
    tab: { kind: "chartsheet", chartsheet }
  }));
  return sheetsInTabOrder(worksheets, chartsheets).map(entry => entry.tab);
}

/** A tab's name, as the tab bar shows it. */
export function tabName(tab: SheetTab): string {
  return tab.kind === "worksheet" ? tab.worksheet._name : tab.chartsheet.name;
}

/** A tab's visibility. Only a visible sheet can be active: Excel cannot show the tab of a hidden one. */
export function tabState(tab: SheetTab): WorksheetState {
  return (tab.kind === "worksheet" ? tab.worksheet.state : tab.chartsheet.state) ?? "visible";
}

/**
 * What a writer puts in the file for the first window: the tab it opens on, the first tab its bar shows, and which tabs
 * are selected. Every writer asks this one function, so the three containers cannot disagree about a model.
 *
 * **The stated active tab is not always one Excel can open on.** A sheet can be hidden after it was made active (`state`
 * is a plain field, so nothing intercepts the assignment), a removal can leave `activeTab` past the last tab, and a
 * file may say either. Excel itself never writes such a file — hiding the active sheet activates the next visible one —
 * so the written tab is the stated one if it is visible, else the next visible tab after it, else the last before it.
 *
 * **The active tab is always selected, and a hidden tab never is.** Excel marks the active sheet's tab selected in every
 * file it writes, and the XLSB and XLS writers derived it while the XLSX writer wrote whatever the model stated — so an
 * XLSX opened with no tab selected unless something had set the flag by hand. A visible tab that states `true` stays
 * selected beside it: that is a deliberate group, which only {@link activateTab} undoes.
 */
export interface WrittenSelection {
  readonly activeTab: number;
  readonly firstSheet: number;
  /** Whether the tab at `position` is written selected in the first window, given the selection it states. */
  isSelected(position: number, stated: boolean | undefined): boolean;
}

/** {@link WrittenSelection} for `tabs` — anything in tab order that carries a `state` — and the first window `view`. */
export function writtenSelection(
  tabs: readonly { readonly state?: string }[],
  view: { readonly activeTab?: number; readonly firstSheet?: number } | undefined
): WrittenSelection {
  const visible = (position: number): boolean => (tabs[position]?.state ?? "visible") === "visible";
  const last = Math.max(0, tabs.length - 1);
  const activeTab = nearest(Math.min(position(view?.activeTab), last), tabs.length, visible);
  const firstSheet = Math.min(position(view?.firstSheet), activeTab);
  return {
    activeTab,
    firstSheet,
    isSelected: (at, stated) => at === activeTab || (stated === true && visible(at))
  };
}

/** The sheet the workbook opens on, as {@link writtenSelection} decides it — `undefined` only for a workbook with none. */
export function activeSheetTab(wb: WorkbookData): SheetTab | undefined {
  const tabs = listTabs(wb);
  return tabs[
    writtenSelection(
      tabs.map(tab => ({ state: tabState(tab) })),
      wb.views[0]
    ).activeTab
  ];
}

/**
 * The position of `sheet` — a worksheet, a chartsheet or either's name, compared as Excel compares sheet names — among
 * `tabs`, checked as `Workbook.setActiveSheet` takes it: one of these sheets, and a visible one.
 *
 * Shared by the document model and the streaming writer, whose sheets differ in shape, so each says how to read its own.
 */
export function sheetToActivate<Tab>(
  tabs: readonly Tab[],
  sheet: unknown,
  read: {
    readonly name: (tab: Tab) => string;
    readonly state: (tab: Tab) => string | undefined;
    readonly is: (tab: Tab, sheet: object) => boolean;
  }
): number {
  const check = argumentChecks("Workbook.setActiveSheet");
  check.required("sheet", sheet);
  if (typeof sheet !== "string" && typeof sheet !== "object") {
    check.fail("sheet", "a worksheet, a chartsheet or a sheet's name", sheet);
  }
  const index = tabs.findIndex(tab =>
    typeof sheet === "string"
      ? sheetNameKey(read.name(tab)) === sheetNameKey(sheet)
      : read.is(tab, sheet as object)
  );
  if (index < 0) {
    check.fail("sheet", "a sheet of this workbook or the name of one", sheet);
  }
  const state = read.state(tabs[index]!) ?? "visible";
  if (state !== "visible") {
    check.fail("sheet", `a visible sheet ("${read.name(tabs[index]!)}" is ${state})`, sheet);
  }
  return index;
}

/**
 * The windows with the first one's `activeTab` set to `index`. Its `firstSheet` is left as it is: the writers bring it
 * back to show the active tab ({@link writtenSelection}), so the window keeps the author's scroll for every other tab.
 */
export function withActiveTab<View extends { activeTab?: number }>(
  views: readonly View[],
  index: number
): View[] {
  const [first, ...others] = views;
  return [{ ...(first as View), activeTab: index }, ...others];
}

/**
 * Make tab `index` the active one in the first window. Every other tab of that window is deselected; the active one
 * needs nothing, since the writers always select it ({@link writtenSelection}).
 */
export function activateTab(wb: WorkbookData, index: number): void {
  wb.views = withActiveTab(wb.views, index);
  listTabs(wb).forEach((tab, at) => {
    if (at === index) {
      return;
    }
    if (tab.kind === "chartsheet") {
      if ((tab.chartsheet.workbookViewId ?? 0) === 0 && tab.chartsheet.tabSelected === true) {
        tab.chartsheet.tabSelected = false;
      }
      return;
    }
    const views = viewsWithSelection(tab.worksheet.views, false);
    if (views !== tab.worksheet.views) {
      tab.worksheet.views = [...views];
    }
  });
}

/**
 * Keep every window's active tab on the same sheet after the sheet at position `removed` (in the tab order before the
 * removal) has gone, and give a window whose active sheet it was the sheet Excel activates instead: the next visible
 * tab, or the previous one when there is none after it. The new active tab needs no selection — the writers select it
 * — and the removed one took its own with it.
 */
export function followSheetRemoval(wb: WorkbookData, removed: number): void {
  if (removed < 0 || wb.views.length === 0) {
    return;
  }
  const tabs = listTabs(wb);
  if (tabs.length === 0) {
    return;
  }
  const visible = (at: number): boolean => tabState(tabs[at]!) === "visible";
  wb.views = wb.views.map(view => {
    const at = position(view.activeTab);
    const activeTab =
      at > removed
        ? at - 1
        : at === removed
          ? nearest(Math.min(removed, tabs.length - 1), tabs.length, visible)
          : at;
    const first = position(view.firstSheet);
    const firstSheet = Math.min(first > removed ? first - 1 : first, activeTab);
    return activeTab === view.activeTab && firstSheet === view.firstSheet
      ? view
      : { ...view, activeTab, firstSheet };
  });
}

/**
 * A sheet's views with its tab selected — or not — in window `bookView`, which a view belongs to through its
 * `workbookViewId` (0 when it names none). The same array when nothing changes.
 *
 * Selecting marks the sheet's first view for the window; a sheet with no view at all gets one that says only that, as
 * Excel writes it. A sheet whose views are all for other windows keeps them as its author laid them out. Deselecting
 * clears a stated `true`, and leaves a view that states nothing stating nothing.
 */
export function viewsWithSelection<View extends { workbookViewId?: number; tabSelected?: boolean }>(
  views: readonly View[],
  selected: boolean,
  bookView = 0
): readonly View[] {
  const inWindow = (view: View): boolean => (view.workbookViewId ?? 0) === bookView;
  if (selected) {
    if (views.length === 0) {
      return [
        (bookView === 0
          ? { tabSelected: true }
          : { workbookViewId: bookView, tabSelected: true }) as View
      ];
    }
    const first = views.findIndex(inWindow);
    return first < 0 || views[first]!.tabSelected === true
      ? views
      : views.map((view, at) => (at === first ? { ...view, tabSelected: true } : view));
  }
  return views.some(view => inWindow(view) && view.tabSelected === true)
    ? views.map(view =>
        inWindow(view) && view.tabSelected === true ? { ...view, tabSelected: false } : view
      )
    : views;
}

/**
 * {@link WrittenSelection} for each of the workbook's windows, in order — one for a workbook that states none, which
 * has the default window.
 */
export function writtenSelections(
  tabs: readonly { readonly state?: string }[],
  views: readonly { readonly activeTab?: number; readonly firstSheet?: number }[] | undefined
): WrittenSelection[] {
  return (views !== undefined && views.length > 0 ? views : [undefined]).map(view =>
    writtenSelection(tabs, view)
  );
}

/**
 * The workbook's windows as a writer writes them: each one's `activeTab` and `firstSheet` replaced by the written
 * ones. The same list when they already agree, and an empty one stays empty when the first tab is the one written —
 * which is what a window that is not stated means — so a workbook that names nothing is written as it was.
 */
export function writtenWindows<View extends { activeTab?: number; firstSheet?: number }>(
  views: readonly View[] | undefined,
  selections: readonly WrittenSelection[]
): readonly View[] {
  if (views === undefined || views.length === 0) {
    const { activeTab, firstSheet } = selections[0]!;
    return activeTab === 0 ? [] : [{ activeTab, firstSheet } as View];
  }
  let changed = false;
  const written = views.map((view, window) => {
    const { activeTab, firstSheet } = selections[window] ?? selections[0]!;
    if (position(view.activeTab) === activeTab && position(view.firstSheet) === firstSheet) {
      return view;
    }
    changed = true;
    return { ...view, activeTab, firstSheet };
  });
  return changed ? written : views;
}

/**
 * A worksheet's views as a writer writes them, for the tab at `at`, in every window — see
 * {@link WrittenSelection.isSelected}. A window the sheet has no view for gets none, except the first: a sheet with no
 * view at all gets one there when it is selected, as Excel writes it.
 */
export function writtenSheetViews<View extends { workbookViewId?: number; tabSelected?: boolean }>(
  views: readonly View[] | undefined,
  at: number,
  selections: readonly WrittenSelection[]
): readonly View[] {
  let written: readonly View[] = views ?? [];
  selections.forEach((selection, window) => {
    const own = written.find(view => (view.workbookViewId ?? 0) === window);
    if (window > 0 && own === undefined) {
      return;
    }
    written = viewsWithSelection(written, selection.isSelected(at, own?.tabSelected), window);
  });
  return written;
}

/** Whether a chartsheet is written selected: it has one view, in the window its `workbookViewId` names. */
export function chartsheetWrittenSelected(
  selections: readonly WrittenSelection[],
  at: number,
  chartsheet: { readonly workbookViewId?: number; readonly tabSelected?: boolean }
): boolean {
  return (selections[chartsheet.workbookViewId ?? 0] ?? selections[0]!).isSelected(
    at,
    chartsheet.tabSelected
  );
}

/**
 * A sheet's views with no window selecting it when the sheet is hidden — the rule {@link WrittenSelection} applies,
 * for a streamed sheet, whose views are written before the workbook knows its active tab: Excel cannot show a hidden
 * tab, so a selected one is a second selection beside the active sheet's.
 */
export function viewsOfHiddenUnselected<View extends { tabSelected?: boolean }>(
  views: readonly View[],
  state: string | undefined
): readonly View[] {
  return (state ?? "visible") === "visible" || !views.some(view => view.tabSelected === true)
    ? views
    : views.map(view => (view.tabSelected === true ? { ...view, tabSelected: false } : view));
}

/** A stated position, or 0 — Excel's default — for one that is not a whole number of at least 0. */
function position(value: number | undefined): number {
  return typeof value === "number" && Number.isInteger(value) && value >= 0 ? value : 0;
}

/** `from` if it is eligible, else the first eligible position after it, else the last before it, else `from`. */
export function nearest(from: number, length: number, eligible: (at: number) => boolean): number {
  for (let at = from; at < length; at++) {
    if (eligible(at)) {
      return at;
    }
  }
  for (let at = Math.min(from, length) - 1; at >= 0; at--) {
    if (eligible(at)) {
      return at;
    }
  }
  return from;
}
