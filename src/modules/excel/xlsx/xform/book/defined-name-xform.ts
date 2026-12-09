import type { DefinedNameModel } from "@excel/core/defined-names";
import {
  addKeptAttributes,
  keepAttributes,
  withKeptAttributes,
  type KeptAttributes
} from "@excel/core/kept-attributes";
import { fromFileFormula, toFileFormula } from "@excel/utils/future-functions";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { KEPT_ATTRIBUTE_DEFAULTS } from "@excel/xlsx/xform/kept-attribute-defaults";
import {
  formatXstringAttribute,
  formatXstringText,
  parseXsdBoolean,
  parseXstring
} from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlAttributes, XmlSink } from "@xml/types";

/** What a `<definedName>`'s model holds; the rest — `function`, `vbProcedure`, `comment`, … — is kept as read. */
const MODELLED = new Set(["name", "localSheetId", "hidden"]);

class DefinedNamesXform extends BaseXform {
  declare private _parsedName?: string;
  declare private _parsedLocalSheetId?: string;
  declare private _parsedHidden?: string;
  declare private _parsedText: string[];
  declare private _parsedKept?: KeptAttributes;

  constructor() {
    super();
    this._parsedText = [];
  }

  render(xmlStream: XmlSink, model: DefinedNameModel): void {
    // <definedNames>
    //   <definedName name="name">text</definedName>
    //   <definedName name="_xlnm.Print_Area" localSheetId="0">text</definedName>
    //   <definedName name="_xlchart.v1.0" hidden="1">Sheet1!$A$1:$A$3</definedName>
    // </definedNames>
    const attrs: XmlAttributes = {
      name: formatXstringAttribute(model.name),
      localSheetId: model.localSheetId
    };
    if (model.hidden) {
      attrs.hidden = 1;
    }
    xmlStream.openNode("definedName", addKeptAttributes(attrs, model, "definedName"));
    // For opaque names, write the rawText verbatim to preserve round-trip fidelity.
    // For reference/formula names, join the ranges array as before.
    if (model.kind === "opaque" && model.rawText) {
      xmlStream.writeText(formatXstringText(toFileFormula(model.rawText))!);
    } else if (model.formulaExpression !== undefined) {
      xmlStream.writeText(formatXstringText(toFileFormula(model.formulaExpression))!);
    } else {
      xmlStream.writeText(formatXstringText(model.ranges.join(","))!);
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    switch (node.name) {
      case "definedName":
        this._parsedName = parseXstring(node.attributes.name);
        this._parsedLocalSheetId = node.attributes.localSheetId;
        this._parsedHidden = node.attributes.hidden;
        this._parsedKept = keepAttributes(
          node.attributes,
          MODELLED,
          KEPT_ATTRIBUTE_DEFAULTS.definedName
        );
        this._parsedText = [];
        return true;
      default:
        return false;
    }
  }

  parseText(text: string): void {
    this._parsedText.push(text);
  }

  /**
   * Stage 1 of the two-phase defined name design: the XLSX layer only
   * preserves the raw XML text.  Semantic classification (reference vs
   * formula vs opaque) is deferred to `DefinedNames.set model()`.
   */
  parseClose(): boolean {
    // `ST_Formula`, an `ST_Xstring`: its `_xHHHH_` escapes are decoded before anything reads it.
    const rawText = parseXstring(this._parsedText.join(""))!;

    const model: DefinedNameModel = {
      name: this._parsedName!,
      ranges: [],
      // `_xlfn.ANCHORARRAY(…)` read back as the spill-range operator it stores, as a cell's formula is.
      rawText: fromFileFormula(rawText.trim()) || undefined
    };

    if (this._parsedLocalSheetId !== undefined) {
      model.localSheetId = parseInt(this._parsedLocalSheetId, 10);
    }
    if (parseXsdBoolean(this._parsedHidden) === true) {
      model.hidden = true;
    }
    this.model = withKeptAttributes(model, "definedName", this._parsedKept);
    return false;
  }
}

export { DefinedNamesXform };
