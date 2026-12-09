import { keepAttributes, keptAttributesOf, withKeptAttributes } from "@excel/core/kept-attributes";
import { colCache } from "@excel/utils/col-cache";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import {
  parseXsdBoolean,
  parseXsdFloatOrText,
  parseXsdIntOrText
} from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

const VIEW_STATES: { [key: string]: string } = {
  frozen: "frozen",
  frozenSplit: "frozen",
  split: "split"
};

/**
 * What a `<sheetView>`'s model holds. The rest — `defaultGridColor`, `colorId`, `topLeftCell`, the page-layout
 * zooms, … — is kept as read (`@excel/core/kept-attributes`).
 */
const MODELLED = new Set([
  "workbookViewId",
  "rightToLeft",
  "tabSelected",
  "showRuler",
  "showRowColHeaders",
  "showGridLines",
  "showZeros",
  "showFormulas",
  "showOutlineSymbols",
  "showWhiteSpace",
  "windowProtection",
  "zoomScale",
  "zoomScaleNormal",
  "view"
]);

/** The view flags that default to true, and the ones that default to false: written only where they differ. */
const ON_BY_DEFAULT = ["showZeros", "showOutlineSymbols", "showWhiteSpace"] as const;
const OFF_BY_DEFAULT = ["showFormulas", "windowProtection"] as const;

interface SheetViewModel {
  workbookViewId?: number;
  showZeros?: boolean;
  showFormulas?: boolean;
  showOutlineSymbols?: boolean;
  showWhiteSpace?: boolean;
  windowProtection?: boolean;
  rightToLeft?: boolean;
  tabSelected?: boolean;
  showRuler?: boolean;
  showRowColHeaders?: boolean;
  showGridLines?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
  style?: string;
  state?: string;
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  activePane?: string;
  activeCell?: string;
}

class SheetViewXform extends BaseXform<SheetViewModel> {
  declare private sheetView:
    | {
        flags: Partial<Record<(typeof ON_BY_DEFAULT | typeof OFF_BY_DEFAULT)[number], boolean>>;
        kept?: Readonly<Record<string, string>>;
        workbookViewId: number;
        rightToLeft: boolean;
        tabSelected: boolean;
        showRuler: boolean;
        showRowColHeaders: boolean;
        showGridLines: boolean;
        zoomScale: number;
        zoomScaleNormal: number;
        style?: string;
      }
    | undefined;
  declare private pane:
    | {
        xSplit: number;
        ySplit: number;
        topLeftCell?: string;
        activePane: string;
        state?: string;
      }
    | undefined;
  declare private selections: Record<string, { pane: string; activeCell?: string }>;

  get tag(): string {
    return "sheetView";
  }

  prepare(model: SheetViewModel): void {
    switch (model.state) {
      case "frozen":
      case "split":
        break;
      default:
        model.state = "normal";
        break;
    }
  }

  render(xmlStream: XmlSink, model: SheetViewModel): void {
    // Build initial attributes with correct order to match Excel output
    const initialAttrs: XmlAttributes = {};
    if (model.tabSelected) {
      initialAttrs.tabSelected = "1";
    }
    initialAttrs.workbookViewId = model.workbookViewId ?? 0;

    xmlStream.openNode("sheetView", initialAttrs);
    const add = function (
      name: string,
      value: string | number | undefined,
      included: unknown
    ): void {
      if (included) {
        xmlStream.addAttribute(name, value as string | number);
      }
    };
    add("rightToLeft", "1", model.rightToLeft === true);
    // tabSelected is now in initialAttrs
    add("showRuler", "0", model.showRuler === false);
    add("showRowColHeaders", "0", model.showRowColHeaders === false);
    add("showGridLines", "0", model.showGridLines === false);
    add("zoomScale", model.zoomScale, model.zoomScale !== undefined && model.zoomScale !== 100);
    add(
      "zoomScaleNormal",
      model.zoomScaleNormal,
      model.zoomScaleNormal !== undefined && model.zoomScaleNormal !== 100
    );
    add("view", model.style, model.style);
    for (const flag of ON_BY_DEFAULT) {
      add(flag, "0", model[flag] === false);
    }
    for (const flag of OFF_BY_DEFAULT) {
      add(flag, "1", model[flag] === true);
    }
    for (const [name, value] of Object.entries(keptAttributesOf(model, "sheetView") ?? {})) {
      add(name, value, true);
    }

    let topLeftCell;
    let xSplit;
    let ySplit;
    let activePane;
    switch (model.state) {
      case "frozen":
        xSplit = model.xSplit ?? 0;
        ySplit = model.ySplit ?? 0;
        topLeftCell =
          model.topLeftCell || colCache.getAddress(Number(ySplit) + 1, Number(xSplit) + 1).address;
        activePane =
          (model.xSplit && model.ySplit && "bottomRight") ||
          (model.xSplit && "topRight") ||
          "bottomLeft";

        xmlStream.leafNode("pane", {
          xSplit: model.xSplit || undefined,
          ySplit: model.ySplit || undefined,
          topLeftCell,
          activePane,
          state: "frozen"
        });
        xmlStream.leafNode("selection", {
          pane: activePane,
          activeCell: model.activeCell,
          sqref: model.activeCell
        });
        break;
      case "split":
        if (model.activePane === "topLeft") {
          model.activePane = undefined;
        }
        xmlStream.leafNode("pane", {
          xSplit: model.xSplit || undefined,
          ySplit: model.ySplit || undefined,
          topLeftCell: model.topLeftCell,
          activePane: model.activePane
        });
        xmlStream.leafNode("selection", {
          pane: model.activePane,
          activeCell: model.activeCell,
          sqref: model.activeCell
        });
        break;
      case "normal":
        if (model.activeCell) {
          xmlStream.leafNode("selection", {
            activeCell: model.activeCell,
            sqref: model.activeCell
          });
        }
        break;
      default:
        break;
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case "sheetView":
        this.sheetView = {
          flags: Object.fromEntries(
            [...ON_BY_DEFAULT, ...OFF_BY_DEFAULT].flatMap(flag => {
              const value = parseXsdBoolean(node.attributes[flag]);
              return value === undefined ? [] : [[flag, value]];
            })
          ),
          kept: keepAttributes(node.attributes, MODELLED, KEPT_ATTRIBUTE_DEFAULTS.sheetView),
          // A number that is not one keeps its text, for the reader to set aside (`sheet-settings-checks`).
          workbookViewId: parseXsdIntOrText(node.attributes.workbookViewId) as number,
          rightToLeft: parseXsdBoolean(node.attributes.rightToLeft) ?? false,
          tabSelected: parseXsdBoolean(node.attributes.tabSelected) ?? false,
          showRuler: parseXsdBoolean(node.attributes.showRuler) ?? true,
          showRowColHeaders: parseXsdBoolean(node.attributes.showRowColHeaders) ?? true,
          showGridLines: parseXsdBoolean(node.attributes.showGridLines) ?? true,
          zoomScale: (parseXsdIntOrText(node.attributes.zoomScale) ?? 100) as number,
          zoomScaleNormal: (parseXsdIntOrText(node.attributes.zoomScaleNormal) ?? 100) as number,
          style: node.attributes.view
        };
        this.pane = undefined;
        this.selections = {};
        return true;

      case "pane":
        this.pane = {
          // `xsd:double`: a split pane's splits are a distance, and only a frozen one's count cells.
          xSplit: (parseXsdFloatOrText(node.attributes.xSplit) ?? 0) as number,
          ySplit: (parseXsdFloatOrText(node.attributes.ySplit) ?? 0) as number,
          topLeftCell: node.attributes.topLeftCell,
          activePane: node.attributes.activePane ?? "topLeft",
          state: node.attributes.state
        };
        return true;

      case "selection": {
        const name = node.attributes.pane ?? "topLeft";
        this.selections[name] = {
          pane: name,
          activeCell: node.attributes.activeCell
        };
        return true;
      }

      default:
        return false;
    }
  }

  parseText(): void {}

  parseClose(name: string): boolean {
    let model;
    let selection;
    switch (name) {
      case "sheetView":
        if (this.sheetView && this.pane) {
          model = this.model = {
            workbookViewId: this.sheetView.workbookViewId,
            rightToLeft: this.sheetView.rightToLeft,
            tabSelected: this.sheetView.tabSelected,
            state: VIEW_STATES[this.pane.state ?? ""] ?? "split", // split is default
            xSplit: this.pane.xSplit,
            ySplit: this.pane.ySplit,
            topLeftCell: this.pane.topLeftCell,
            showRuler: this.sheetView.showRuler,
            showRowColHeaders: this.sheetView.showRowColHeaders,
            showGridLines: this.sheetView.showGridLines,
            zoomScale: this.sheetView.zoomScale,
            zoomScaleNormal: this.sheetView.zoomScaleNormal
          };
          if (this.model.state === "split") {
            model.activePane = this.pane.activePane;
          }
          selection = this.selections[this.pane.activePane];
          if (selection && selection.activeCell) {
            model.activeCell = selection.activeCell;
          }
          if (this.sheetView.style) {
            model.style = this.sheetView.style;
          }
        } else {
          // Reached when there is no <pane>; a <sheetView> has always been
          // parsed by this point.
          const sheetView = this.sheetView!;
          model = this.model = {
            workbookViewId: sheetView.workbookViewId,
            rightToLeft: sheetView.rightToLeft,
            tabSelected: sheetView.tabSelected,
            state: "normal",
            showRuler: sheetView.showRuler,
            showRowColHeaders: sheetView.showRowColHeaders,
            showGridLines: sheetView.showGridLines,
            zoomScale: sheetView.zoomScale,
            zoomScaleNormal: sheetView.zoomScaleNormal
          };
          selection = this.selections.topLeft;
          if (selection && selection.activeCell) {
            model.activeCell = selection.activeCell;
          }
          if (sheetView.style) {
            model.style = sheetView.style;
          }
        }
        Object.assign(model, this.sheetView!.flags);
        withKeptAttributes(model, "sheetView", this.sheetView!.kept);
        return false;
      default:
        return true;
    }
  }

  reconcile(): void {}
}

export { SheetViewXform };
