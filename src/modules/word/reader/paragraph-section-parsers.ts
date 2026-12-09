/**
 * DOCX Reader - Paragraph and Section Properties Parsers
 *
 * Pure parsers for `w:pPr` (paragraph properties) and `w:sectPr` (section
 * properties). Both are large and have inter-dependencies (paragraphs may
 * embed section properties); they're co-located here.
 */

import { setAsideValue } from "@utils/unrecognized-values";
import { WRITTEN, readToken } from "@word/core/argument-checks";
import { PARAGRAPH_MARK_REVISIONS, type ParagraphPropertiesScope } from "@word/core/change-records";
import type { Mutable } from "@word/core/internal-utils";
import {
  attrInt,
  attrOnOff,
  attrVal,
  boolToggle,
  findChildNs,
  findChildrenNs,
  parseNoteProperties,
  serializeElement
} from "@word/reader/parse-utils";
import {
  parseBorder,
  parseRevisionInfo,
  parseRunProperties,
  parseShading
} from "@word/reader/properties-parsers";
import type {
  Border,
  HeaderFooterRef,
  Indentation,
  LineSpacing,
  ParagraphBorders,
  ParagraphFrame,
  ParagraphProperties,
  PageBorders,
  SectionColumns,
  SectionProperties,
  SectionPropertyChange,
  TabStop
} from "@word/types";
import type { XmlElement } from "@xml/types";

// =============================================================================
// Paragraph Properties
// =============================================================================

/**
 * A `w:pPr`, read as `scope` says it is. A style's, a default's or a numbering level's (`general`, `CT_PPrGeneral`)
 * holds no mark (`w:rPr`, with the mark's insertion and deletion) or section; a change record's previous properties
 * (`previous`, `CT_PPrBase`) no change record either. One found where it has no place is set aside as not written
 * back rather than typed — see `@word/core/change-records`.
 */
function parseParagraphProperties(
  pPrEl: XmlElement,
  { scope = "paragraph" }: { readonly scope?: ParagraphPropertiesScope } = {}
): ParagraphProperties {
  const withMark = scope === "paragraph";
  const pPr: Mutable<ParagraphProperties> = {};

  const pStyleEl = findChildNs(pPrEl, "pStyle");
  if (pStyleEl) {
    pPr.style = attrVal(pStyleEl, "val");
  }

  const jcEl = findChildNs(pPrEl, "jc");
  if (jcEl) {
    pPr.alignment = readToken(
      attrVal(jcEl, "val"),
      WRITTEN.alignment,
      pPr,
      "alignment"
    ) as ParagraphProperties["alignment"];
  }

  const keepNextValue = boolToggle(pPrEl, "keepNext");
  if (keepNextValue !== undefined) {
    pPr.keepNext = keepNextValue;
  }
  const keepLinesValue = boolToggle(pPrEl, "keepLines");
  if (keepLinesValue !== undefined) {
    pPr.keepLines = keepLinesValue;
  }
  const pageBreakBeforeValue = boolToggle(pPrEl, "pageBreakBefore");
  if (pageBreakBeforeValue !== undefined) {
    pPr.pageBreakBefore = pageBreakBeforeValue;
  }
  const bidiValue = boolToggle(pPrEl, "bidi");
  if (bidiValue !== undefined) {
    pPr.bidi = bidiValue;
  }

  // New boolean toggles
  const ctxSp = boolToggle(pPrEl, "contextualSpacing");
  if (ctxSp !== undefined) {
    pPr.contextualSpacing = ctxSp;
  }
  const suppLn = boolToggle(pPrEl, "suppressLineNumbers");
  if (suppLn !== undefined) {
    pPr.suppressLineNumbers = suppLn;
  }
  const suppHyph = boolToggle(pPrEl, "suppressAutoHyphens");
  if (suppHyph !== undefined) {
    pPr.suppressAutoHyphens = suppHyph;
  }
  const mirr = boolToggle(pPrEl, "mirrorIndents");
  if (mirr !== undefined) {
    pPr.mirrorIndents = mirr;
  }
  const wc = boolToggle(pPrEl, "widowControl");
  if (wc !== undefined) {
    pPr.widowControl = wc;
  }
  const ww = boolToggle(pPrEl, "wordWrap");
  if (ww !== undefined) {
    pPr.wordWrap = ww;
  }
  const stg = boolToggle(pPrEl, "snapToGrid");
  if (stg !== undefined) {
    pPr.snapToGrid = stg;
  }
  const ofp = boolToggle(pPrEl, "overflowPunct");
  if (ofp !== undefined) {
    pPr.overflowPunctuation = ofp;
  }
  const topLinePunct = boolToggle(pPrEl, "topLinePunct");
  if (topLinePunct !== undefined) {
    pPr.topLinePunctuation = topLinePunct;
  }
  const kinsoku = boolToggle(pPrEl, "kinsoku");
  if (kinsoku !== undefined) {
    pPr.kinsoku = kinsoku;
  }
  const asd = boolToggle(pPrEl, "autoSpaceDE");
  if (asd !== undefined) {
    pPr.autoSpaceEastAsianText = asd;
  }
  const asdn = boolToggle(pPrEl, "autoSpaceDN");
  if (asdn !== undefined) {
    pPr.autoSpaceEastAsianDigit = asdn;
  }

  const textAlignEl = findChildNs(pPrEl, "textAlignment");
  if (textAlignEl) {
    pPr.textAlignment = readToken(
      attrVal(textAlignEl, "val"),
      WRITTEN.textAlignment,
      pPr,
      "textAlignment"
    ) as ParagraphProperties["textAlignment"];
  }

  const outlineLvlEl = findChildNs(pPrEl, "outlineLvl");
  if (outlineLvlEl) {
    pPr.outlineLevel = attrInt(outlineLvlEl, "val");
  }

  const textDirEl = findChildNs(pPrEl, "textDirection");
  if (textDirEl) {
    pPr.textDirection = readToken(
      attrVal(textDirEl, "val"),
      WRITTEN.textDirection,
      pPr,
      "textDirection"
    ) as ParagraphProperties["textDirection"];
  }

  // Paragraph frame
  const framePrEl = findChildNs(pPrEl, "framePr");
  if (framePrEl) {
    const f: Partial<Mutable<ParagraphFrame>> = {};
    const dropCap = readToken(attrVal(framePrEl, "dropCap"), WRITTEN.dropCap, f, "dropCap");
    if (dropCap) {
      f.dropCap = dropCap as ParagraphFrame["dropCap"];
    }
    const lines = attrInt(framePrEl, "lines");
    if (lines !== undefined) {
      f.lines = lines;
    }
    const fw = attrInt(framePrEl, "w");
    if (fw !== undefined) {
      f.width = fw;
    }
    const fh = attrInt(framePrEl, "h");
    if (fh !== undefined) {
      f.height = fh;
    }
    const hSpace = attrInt(framePrEl, "hSpace");
    if (hSpace !== undefined) {
      f.hSpace = hSpace;
    }
    const vSpace = attrInt(framePrEl, "vSpace");
    if (vSpace !== undefined) {
      f.vSpace = vSpace;
    }
    const wrap = readToken(attrVal(framePrEl, "wrap"), WRITTEN.frameWrap, f, "wrap");
    if (wrap) {
      f.wrap = wrap as ParagraphFrame["wrap"];
    }
    const hAnchor = readToken(attrVal(framePrEl, "hAnchor"), WRITTEN.frameAnchor, f, "hAnchor");
    if (hAnchor) {
      f.hAnchor = hAnchor as ParagraphFrame["hAnchor"];
    }
    const vAnchor = readToken(attrVal(framePrEl, "vAnchor"), WRITTEN.frameAnchor, f, "vAnchor");
    if (vAnchor) {
      f.vAnchor = vAnchor as ParagraphFrame["vAnchor"];
    }
    const x = attrInt(framePrEl, "x");
    if (x !== undefined) {
      f.x = x;
    }
    const xAlign = readToken(attrVal(framePrEl, "xAlign"), WRITTEN.frameXAlign, f, "xAlign");
    if (xAlign) {
      f.xAlign = xAlign as ParagraphFrame["xAlign"];
    }
    const y = attrInt(framePrEl, "y");
    if (y !== undefined) {
      f.y = y;
    }
    const yAlign = readToken(attrVal(framePrEl, "yAlign"), WRITTEN.frameYAlign, f, "yAlign");
    if (yAlign) {
      f.yAlign = yAlign as ParagraphFrame["yAlign"];
    }
    pPr.frame = f as ParagraphFrame;
  }

  // Thematic break: check for bottom border with special pattern
  const pBdrEl = findChildNs(pPrEl, "pBdr");
  if (pBdrEl) {
    const borders: Partial<ParagraphBorders> = {};
    for (const side of ["top", "bottom", "left", "right", "between", "bar"] as const) {
      const sideEl = findChildNs(pBdrEl, side);
      if (sideEl) {
        (borders as Record<string, Border>)[side] = parseBorder(sideEl);
      }
    }
    pPr.borders = borders;
  }

  const spacingEl = findChildNs(pPrEl, "spacing");
  if (spacingEl) {
    const spacing: Partial<Mutable<LineSpacing>> = {};
    const before = attrInt(spacingEl, "before");
    const after = attrInt(spacingEl, "after");
    const line = attrInt(spacingEl, "line");
    // Per ECMA-376, w:lineRule defaults to "auto" when line is set
    const lineRule = readToken(
      attrVal(spacingEl, "lineRule"),
      WRITTEN.lineRule,
      spacing,
      "lineRule",
      line !== undefined ? "auto" : undefined
    );
    if (before !== undefined) {
      spacing.before = before;
    }
    if (after !== undefined) {
      spacing.after = after;
    }
    if (line !== undefined) {
      spacing.line = line;
    }
    if (lineRule) {
      spacing.lineRule = lineRule as LineSpacing["lineRule"];
    }
    const beforeAuto = attrVal(spacingEl, "beforeAutospacing");
    if (beforeAuto === "1" || beforeAuto === "true") {
      spacing.beforeAutoSpacing = true;
    }
    const afterAuto = attrVal(spacingEl, "afterAutospacing");
    if (afterAuto === "1" || afterAuto === "true") {
      spacing.afterAutoSpacing = true;
    }
    pPr.spacing = spacing;
  }

  const indEl = findChildNs(pPrEl, "ind");
  if (indEl) {
    const indent: Partial<Mutable<Indentation>> = {};
    const left = attrInt(indEl, "left");
    const right = attrInt(indEl, "right");
    const hanging = attrInt(indEl, "hanging");
    const firstLine = attrInt(indEl, "firstLine");
    const start = attrInt(indEl, "start");
    const end = attrInt(indEl, "end");
    if (left !== undefined) {
      indent.left = left;
    }
    if (right !== undefined) {
      indent.right = right;
    }
    if (hanging !== undefined) {
      indent.hanging = hanging;
    }
    if (firstLine !== undefined) {
      indent.firstLine = firstLine;
    }
    if (start !== undefined) {
      indent.start = start;
    }
    if (end !== undefined) {
      indent.end = end;
    }
    pPr.indent = indent;
  }

  const numPrEl = findChildNs(pPrEl, "numPr");
  if (numPrEl) {
    const ilvlEl = findChildNs(numPrEl, "ilvl");
    const numIdEl = findChildNs(numPrEl, "numId");
    // Per OOXML schema, numId is required but ilvl is optional (defaults to 0).
    if (numIdEl) {
      pPr.numbering = {
        level: ilvlEl ? (attrInt(ilvlEl, "val") ?? 0) : 0,
        numId: attrInt(numIdEl, "val") ?? 0
      };
    }
  }

  const tabsEl = findChildNs(pPrEl, "tabs");
  if (tabsEl) {
    const tabs: TabStop[] = [];
    for (const tabEl of findChildrenNs(tabsEl, "tab")) {
      const tab: Mutable<TabStop> = {
        type: "left",
        position: attrInt(tabEl, "pos") ?? 0
      };
      tab.type = readToken(
        attrVal(tabEl, "val"),
        WRITTEN.tabType,
        tab,
        "type",
        "left"
      ) as TabStop["type"];
      tab.leader = readToken(
        attrVal(tabEl, "leader"),
        WRITTEN.tabLeader,
        tab,
        "leader"
      ) as TabStop["leader"];
      tabs.push(tab);
    }
    if (tabs.length > 0) {
      pPr.tabs = tabs;
    }
  }

  const shdEl = findChildNs(pPrEl, "shd");
  if (shdEl) {
    pPr.shading = parseShading(shdEl);
  }

  const rPrEl = findChildNs(pPrEl, "rPr");
  if (rPrEl) {
    if (withMark) {
      pPr.markRunProperties = parseRunProperties(rPrEl, { mark: true });
    } else {
      setAsideValue(pPr, "markRunProperties", serializeElement(rPrEl), { writtenBack: false });
    }
  }

  const sectPrEl = findChildNs(pPrEl, "sectPr");
  if (sectPrEl && !withMark) {
    setAsideValue(pPr, "sectionProperties", serializeElement(sectPrEl), { writtenBack: false });
  } else if (sectPrEl) {
    pPr.sectionProperties = parseSectionProperties(sectPrEl);
  }

  // Conditional formatting style mask
  const cnfStyleEl = findChildNs(pPrEl, "cnfStyle");
  if (cnfStyleEl) {
    pPr.cnfStyle = attrVal(cnfStyleEl, "val");
  }

  // Paragraph property change
  const pPrChangeEl = findChildNs(pPrEl, "pPrChange");
  if (pPrChangeEl && scope === "previous") {
    setAsideValue(pPr, "propertyChange", serializeElement(pPrChangeEl), { writtenBack: false });
  } else if (pPrChangeEl) {
    const rev = parseRevisionInfo(pPrChangeEl);
    if (rev) {
      const prevPPrEl = findChildNs(pPrChangeEl, "pPr");
      pPr.propertyChange = {
        revision: rev,
        previousProperties: prevPPrEl
          ? parseParagraphProperties(prevPPrEl, { scope: "previous" })
          : undefined
      };
    }
  }

  // Paragraph mark insertion/deletion (w:pPr > w:rPr > w:ins/w:del)
  const rPrInPPr = findChildNs(pPrEl, "rPr");
  if (rPrInPPr && withMark) {
    // The mark's own revisions (`CT_ParaRPr`). Its move used to be dropped: Word writes one for a paragraph moved
    // with track changes on.
    for (const { element, field } of PARAGRAPH_MARK_REVISIONS) {
      const el = findChildNs(rPrInPPr, element);
      const rev = el ? parseRevisionInfo(el) : undefined;
      if (rev) {
        pPr[field] = rev;
      }
    }
  }

  return pPr;
}

// =============================================================================
// Section Properties
// =============================================================================

/**
 * A `w:sectPr`. Inside `w:sectPrChange` (`withChange: false`) it is `CT_SectPrBase`, which has no header or footer
 * reference and no change record: one found there is set aside as not written back rather than typed, because the
 * writer has nowhere valid to put it.
 */
function parseSectionProperties(
  sectPrEl: XmlElement,
  { withChange = true } = {}
): SectionProperties {
  const sect: Mutable<SectionProperties> = {};

  const pgSzEl = findChildNs(sectPrEl, "pgSz");
  if (pgSzEl) {
    // Per ECMA-376, w:orient defaults to "portrait" when absent
    const orient = attrVal(pgSzEl, "orient");
    // Per ECMA-376 17.6.13, w:w/h are required attributes; default to US Letter
    // (12240 × 15840 twips) when malformed input omits them.
    sect.pageSize = {
      width: attrInt(pgSzEl, "w") ?? 12240,
      height: attrInt(pgSzEl, "h") ?? 15840,
      orientation: orient === "landscape" ? "landscape" : "portrait"
    };
  }

  const pgMarEl = findChildNs(sectPrEl, "pgMar");
  if (pgMarEl) {
    sect.margins = {
      top: attrInt(pgMarEl, "top") ?? 1440,
      right: attrInt(pgMarEl, "right") ?? 1440,
      bottom: attrInt(pgMarEl, "bottom") ?? 1440,
      left: attrInt(pgMarEl, "left") ?? 1440,
      header: attrInt(pgMarEl, "header"),
      footer: attrInt(pgMarEl, "footer"),
      gutter: attrInt(pgMarEl, "gutter")
    };
  }

  const typeEl = findChildNs(sectPrEl, "type");
  if (typeEl) {
    sect.breakType = readToken(
      attrVal(typeEl, "val"),
      WRITTEN.sectionBreak,
      sect,
      "breakType"
    ) as SectionProperties["breakType"];
  }

  const colsEl = findChildNs(sectPrEl, "cols");
  if (colsEl) {
    const cols: Mutable<SectionColumns> = {};
    cols.space = attrInt(colsEl, "space");
    cols.count = attrInt(colsEl, "num");
    const eqw = attrOnOff(colsEl, "equalWidth");
    if (eqw !== undefined) {
      cols.equalWidth = eqw;
    }
    const sep = attrVal(colsEl, "sep");
    if (sep === "1" || sep === "true") {
      cols.separator = true;
    }
    const colDefs = findChildrenNs(colsEl, "col");
    if (colDefs.length > 0) {
      cols.columns = colDefs.map(c => ({
        width: attrInt(c, "w") ?? 0,
        space: attrInt(c, "space")
      }));
    }
    sect.columns = cols;
  }

  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(sectPrEl, "titlePg") === true) {
    sect.titlePage = true;
  }

  const pgNumEl = findChildNs(sectPrEl, "pgNumType");
  if (pgNumEl) {
    sect.pageNumbering = {
      start: attrInt(pgNumEl, "start"),
      format: attrVal(pgNumEl, "fmt") as NonNullable<SectionProperties["pageNumbering"]>["format"]
    };
  }

  // Page borders
  const pgBordersEl = findChildNs(sectPrEl, "pgBorders");
  if (pgBordersEl) {
    const pb: Mutable<PageBorders> = {};
    for (const side of ["top", "left", "bottom", "right"] as const) {
      const sideEl = findChildNs(pgBordersEl, side);
      if (sideEl) {
        pb[side] = parseBorder(sideEl);
      }
    }
    const display = readToken(
      attrVal(pgBordersEl, "display"),
      WRITTEN.pageBorderDisplay,
      pb,
      "display"
    );
    if (display) {
      pb.display = display as PageBorders["display"];
    }
    const offsetFrom = readToken(
      attrVal(pgBordersEl, "offsetFrom"),
      WRITTEN.pageBorderOffset,
      pb,
      "offsetFrom"
    );
    if (offsetFrom) {
      pb.offsetFrom = offsetFrom as PageBorders["offsetFrom"];
    }
    const zOrder = readToken(
      attrVal(pgBordersEl, "zOrder"),
      WRITTEN.pageBorderZOrder,
      pb,
      "zOrder"
    );
    if (zOrder) {
      pb.zOrder = zOrder as PageBorders["zOrder"];
    }
    sect.pageBorders = pb;
  }

  // Vertical alignment
  const vAlignEl = findChildNs(sectPrEl, "vAlign");
  if (vAlignEl) {
    sect.verticalAlign = readToken(
      attrVal(vAlignEl, "val"),
      WRITTEN.pageVerticalAlign,
      sect,
      "verticalAlign"
    ) as SectionProperties["verticalAlign"];
  }

  // Text direction
  const textDirEl = findChildNs(sectPrEl, "textDirection");
  if (textDirEl) {
    sect.textDirection = readToken(
      attrVal(textDirEl, "val"),
      WRITTEN.textDirection,
      sect,
      "textDirection"
    ) as SectionProperties["textDirection"];
  }

  // Bidi
  const bidiToggle = boolToggle(sectPrEl, "bidi");
  if (bidiToggle !== undefined) {
    sect.bidi = bidiToggle;
  }

  // RTL gutter
  const rtlGutterEl = findChildNs(sectPrEl, "rtlGutter");
  if (rtlGutterEl) {
    sect.rtlGutter = true;
  }

  // Form protection
  const formProtEl = findChildNs(sectPrEl, "formProt");
  if (formProtEl) {
    const v = attrVal(formProtEl, "val");
    sect.formProtection = v === "1" || v === "true";
  }

  // Document grid
  const docGridEl = findChildNs(sectPrEl, "docGrid");
  if (docGridEl) {
    type DocGrid = NonNullable<SectionProperties["docGrid"]>;
    const dg: Mutable<DocGrid> = {};
    const linePitch = attrInt(docGridEl, "linePitch");
    if (linePitch !== undefined) {
      dg.linePitch = linePitch;
    }
    const charSpace = attrInt(docGridEl, "charSpace");
    if (charSpace !== undefined) {
      dg.charSpace = charSpace;
    }
    const gridType = readToken(
      attrVal(docGridEl, "type"),
      WRITTEN.docGrid,
      dg,
      "type"
    ) as DocGrid["type"];
    if (gridType) {
      dg.type = gridType;
    }
    sect.docGrid = dg;
  }

  // Line numbers
  const lnNumEl = findChildNs(sectPrEl, "lnNumType");
  if (lnNumEl) {
    type LineNumbers = NonNullable<SectionProperties["lineNumbers"]>;
    const ln: Mutable<LineNumbers> = {};
    const countBy = attrInt(lnNumEl, "countBy");
    if (countBy !== undefined) {
      ln.countBy = countBy;
    }
    const start = attrInt(lnNumEl, "start");
    if (start !== undefined) {
      ln.start = start;
    }
    const restart = readToken(
      attrVal(lnNumEl, "restart"),
      WRITTEN.lineNumberRestart,
      ln,
      "restart"
    ) as LineNumbers["restart"];
    if (restart) {
      ln.restart = restart;
    }
    const distance = attrInt(lnNumEl, "distance");
    if (distance !== undefined) {
      ln.distance = distance;
    }
    sect.lineNumbers = ln;
  }

  // Footnote properties
  const fnPrEl = findChildNs(sectPrEl, "footnotePr");
  if (fnPrEl) {
    sect.footnoteProperties = parseNoteProperties(fnPrEl) as
      | SectionProperties["footnoteProperties"]
      | undefined;
  }

  // Endnote properties
  const enPrEl = findChildNs(sectPrEl, "endnotePr");
  if (enPrEl) {
    sect.endnoteProperties = parseNoteProperties(enPrEl) as
      | SectionProperties["endnoteProperties"]
      | undefined;
  }

  if (!withChange) {
    for (const [field, element] of [
      ["headers", "headerReference"],
      ["footers", "footerReference"]
    ] as const) {
      const refs = findChildrenNs(sectPrEl, element);
      if (refs.length > 0) {
        setAsideValue(sect, field, refs.map(serializeElement).join(""), { writtenBack: false });
      }
    }
  }

  // Headers/Footers refs
  const headerRefs: HeaderFooterRef[] = [];
  for (const hRef of withChange ? findChildrenNs(sectPrEl, "headerReference") : []) {
    headerRefs.push({
      type: (attrVal(hRef, "type") ?? "default") as HeaderFooterRef["type"],
      rId: hRef.attributes["r:id"] ?? ""
    });
  }
  if (headerRefs.length > 0) {
    sect.headers = headerRefs;
  }

  const footerRefs: HeaderFooterRef[] = [];
  for (const fRef of withChange ? findChildrenNs(sectPrEl, "footerReference") : []) {
    footerRefs.push({
      type: (attrVal(fRef, "type") ?? "default") as HeaderFooterRef["type"],
      rId: fRef.attributes["r:id"] ?? ""
    });
  }
  if (footerRefs.length > 0) {
    sect.footers = footerRefs;
  }

  // sectPrChange (track changes for section properties)
  const sectPrChangeEl = findChildNs(sectPrEl, "sectPrChange");
  if (sectPrChangeEl && !withChange) {
    setAsideValue(sect, "propertyChange", serializeElement(sectPrChangeEl), { writtenBack: false });
  } else if (sectPrChangeEl) {
    const rev = parseRevisionInfo(sectPrChangeEl);
    if (rev) {
      const prevSectPrEl = findChildNs(sectPrChangeEl, "sectPr");
      const change: SectionPropertyChange = {
        revision: rev,
        previousProperties: prevSectPrEl
          ? parseSectionProperties(prevSectPrEl, { withChange: false })
          : undefined
      };
      sect.propertyChange = change;
    }
  }

  return sect;
}

export { parseParagraphProperties, parseSectionProperties };
