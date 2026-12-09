/**
 * DOCX Writers - Run Properties & Run Content
 *
 * Renders w:rPr and run-level content (w:t, w:br, w:tab, w:drawing, etc.)
 */

import { isEastAsianTypeface } from "@utils/cjk-typefaces";
import { unrecognizedEntry } from "@utils/unrecognized-values";
import { NS_A, NS_PIC, URI_PIC, NS_ASVG, GUID_SVG } from "@word/constants";
import { WRITTEN, writtenToken } from "@word/core/argument-checks";
import { NARROWER_PROPERTIES, PARAGRAPH_MARK_REVISIONS } from "@word/core/change-records";
import { drawingInteger } from "@word/core/drawing-geometry";
import { eastAsianDefaultsFor } from "@word/core/east-asian-defaults";
import {
  atNode,
  refuseAbsentFields,
  unwritableNode,
  within,
  writableList
} from "@word/core/node-path";
import { extractRunText } from "@word/core/text-utils";
import { DocxRawXmlPolicyError } from "@word/errors";
import type {
  RunProperties,
  RunContent,
  Run,
  FontSpec,
  Shading,
  InlineImageContent,
  FieldContent,
  FormField,
  Border,
  UnderlineSpec,
  ColorSpec,
  RubyContent
} from "@word/types";
import { closeDrawingFrame, frameModel, openDrawingFrame } from "@word/writer/drawing-frame";
import { renderRangeMarker } from "@word/writer/range-marker-writer";
import type { RenderHelpers } from "@word/writer/render-context";
import { prepareRawMarkup, revisionAttributes } from "@word/writer/render-context";
import { xmlValue } from "@xml/encode";
import type { XmlSink } from "@xml/types";
import { XmlWriter } from "@xml/writer";

/** Render a single border element. */
export function renderBorderElement(xml: XmlSink, tagName: string, border: Border): void {
  const attrs: Record<string, string> = { "w:val": border.style };
  if (border.size !== undefined) {
    attrs["w:sz"] = xmlValue(border.size, "w:sz");
  }
  if (border.space !== undefined) {
    // `w:space` is ST_PointMeasure — a whole number of points. Callers work in
    // real points (a CSS length converted to pt is rarely integral), so round
    // here at the schema boundary rather than emitting `w:space="12.571…"`,
    // which strict consumers reject.
    attrs["w:space"] = xmlValue(Math.max(0, Math.round(border.space)), "w:space");
  }
  if (border.color) {
    attrs["w:color"] = border.color;
  }
  if (border.themeColor) {
    attrs["w:themeColor"] = border.themeColor;
  }
  if (border.shadow) {
    attrs["w:shadow"] = "1";
  }
  if (border.frame) {
    attrs["w:frame"] = "1";
  }
  // Artistic border (page borders only)
  if (border.art) {
    attrs["w:art"] = border.art;
  }
  xml.leafNode(tagName, attrs);
}

/** Render w:rPr (run properties). Element order follows ECMA-376 CT_RPr schema. */
export function renderRunProperties(
  xml: XmlSink,
  rPr: RunProperties,
  insidePropertyChange = false
): void {
  xml.openNode("w:rPr");
  renderRunPropertiesContents(xml, rPr, insidePropertyChange);
  xml.closeNode();
}

/**
 * Render the **contents** of a w:rPr element (without the w:rPr wrapper).
 *
 * Use this when you need to inject additional siblings (like w:ins/w:del for
 * paragraph mark revisions) into the same w:rPr element. Otherwise prefer
 * {@link renderRunProperties} which manages the wrapper for you.
 */
export function renderRunPropertiesContents(
  xml: XmlSink,
  rPr: RunProperties,
  insidePropertyChange = false,
  { mark = false } = {}
): void {
  if (insidePropertyChange) {
    refuseAbsentFields(rPr, ["propertyChange"], NARROWER_PROPERTIES.previousRun);
  }
  if (!mark) {
    // Only a paragraph mark's change record (`CT_ParaRPrOriginal`) holds the mark's revisions.
    refuseAbsentFields(
      rPr.propertyChange ?? {},
      ["previousMarkRevisions"],
      NARROWER_PROPERTIES.previousRun
    );
  }
  // 1. rStyle
  if (rPr.style) {
    xml.leafNode("w:rStyle", { "w:val": rPr.style });
  }

  // 2. rFonts
  if (rPr.font) {
    if (typeof rPr.font === "string") {
      // A bare string names the East Asian slot only when the typeface can
      // actually draw East Asian text.
      //
      // `w:ascii`/`w:hAnsi` cover only ASCII and High ANSI, so `{ font: "宋体" }`
      // used to leave ideographs resolving through docDefaults and the requested
      // typeface never reached a single Chinese character. Setting the slot
      // unconditionally fixed that but broke the opposite case: the built-in
      // heading styles pass `"Calibri Light"` and HTML import passes
      // `"Courier New"`, neither of which has CJK glyphs, so Chinese headings and
      // Chinese code spans were pointed at a face that cannot draw them and fell
      // back to whatever the host chose — worse than the inherited East Asian
      // face they had before.
      //
      // A Latin-only name therefore leaves `w:eastAsia` alone, preserving
      // inheritance. Callers needing exact control over each slot pass the object
      // form.
      const attrs: Record<string, string> = {
        "w:ascii": rPr.font,
        "w:hAnsi": rPr.font
      };
      if (isEastAsianTypeface(rPr.font)) {
        attrs["w:eastAsia"] = rPr.font;
      }
      xml.leafNode("w:rFonts", attrs);
    } else {
      const f: FontSpec = rPr.font;
      const attrs: Record<string, string> = {};
      if (f.ascii) {
        attrs["w:ascii"] = f.ascii;
      }
      if (f.hAnsi) {
        attrs["w:hAnsi"] = f.hAnsi;
      }
      if (f.eastAsia) {
        attrs["w:eastAsia"] = f.eastAsia;
      }
      if (f.cs) {
        attrs["w:cs"] = f.cs;
      }
      const hint = writtenToken(f, "hint", WRITTEN.fontHint, "font.hint");
      if (hint) {
        attrs["w:hint"] = hint;
      }
      if (f.asciiTheme) {
        attrs["w:asciiTheme"] = f.asciiTheme;
      }
      if (f.hAnsiTheme) {
        attrs["w:hAnsiTheme"] = f.hAnsiTheme;
      }
      if (f.eastAsiaTheme) {
        attrs["w:eastAsiaTheme"] = f.eastAsiaTheme;
      }
      if (f.cstheme) {
        attrs["w:cstheme"] = f.cstheme;
      }
      xml.leafNode("w:rFonts", attrs);
    }
  }

  // 3. b, bCs
  if (rPr.bold !== undefined) {
    xml.leafNode("w:b", !rPr.bold ? { "w:val": "0" } : undefined);
  }
  if (rPr.boldCs !== undefined) {
    xml.leafNode("w:bCs", !rPr.boldCs ? { "w:val": "0" } : undefined);
  }

  // 4. i, iCs
  if (rPr.italic !== undefined) {
    xml.leafNode("w:i", !rPr.italic ? { "w:val": "0" } : undefined);
  }
  if (rPr.italicCs !== undefined) {
    xml.leafNode("w:iCs", !rPr.italicCs ? { "w:val": "0" } : undefined);
  }

  // 5. caps, smallCaps
  if (rPr.caps !== undefined) {
    xml.leafNode("w:caps", !rPr.caps ? { "w:val": "0" } : undefined);
  }
  if (rPr.smallCaps !== undefined) {
    xml.leafNode("w:smallCaps", !rPr.smallCaps ? { "w:val": "0" } : undefined);
  }

  // 6. strike, dstrike
  if (rPr.strike !== undefined) {
    xml.leafNode("w:strike", !rPr.strike ? { "w:val": "0" } : undefined);
  }
  if (rPr.doubleStrike !== undefined) {
    xml.leafNode("w:dstrike", !rPr.doubleStrike ? { "w:val": "0" } : undefined);
  }

  // 7. outline, shadow, emboss, imprint (outline effects)
  if (rPr.outline !== undefined) {
    xml.leafNode("w:outline", !rPr.outline ? { "w:val": "0" } : undefined);
  }
  if (rPr.shadow !== undefined) {
    xml.leafNode("w:shadow", !rPr.shadow ? { "w:val": "0" } : undefined);
  }
  if (rPr.emboss !== undefined) {
    xml.leafNode("w:emboss", !rPr.emboss ? { "w:val": "0" } : undefined);
  }
  if (rPr.imprint !== undefined) {
    xml.leafNode("w:imprint", !rPr.imprint ? { "w:val": "0" } : undefined);
  }

  // 8. noProof
  if (rPr.noProof !== undefined) {
    xml.leafNode("w:noProof", !rPr.noProof ? { "w:val": "0" } : undefined);
  }

  // 9. snapToGrid
  if (rPr.snapToGrid !== undefined) {
    xml.leafNode("w:snapToGrid", !rPr.snapToGrid ? { "w:val": "0" } : undefined);
  }

  // 10. vanish, webHidden
  if (rPr.vanish !== undefined) {
    xml.leafNode("w:vanish", !rPr.vanish ? { "w:val": "0" } : undefined);
  }
  if (rPr.webHidden !== undefined) {
    xml.leafNode("w:webHidden", !rPr.webHidden ? { "w:val": "0" } : undefined);
  }

  // 11. color
  if (rPr.color) {
    if (typeof rPr.color === "string") {
      xml.leafNode("w:color", { "w:val": rPr.color });
    } else {
      const spec = rPr.color as ColorSpec;
      const attrs: Record<string, string> = { "w:val": spec.val };
      if (spec.themeColor) {
        attrs["w:themeColor"] = spec.themeColor;
      }
      if (spec.themeTint) {
        attrs["w:themeTint"] = spec.themeTint;
      }
      if (spec.themeShade) {
        attrs["w:themeShade"] = spec.themeShade;
      }
      xml.leafNode("w:color", attrs);
    }
  }

  // 12. spacing, w (scale), kern, position
  if (rPr.spacing !== undefined) {
    xml.leafNode("w:spacing", { "w:val": xmlValue(rPr.spacing, "w:val") });
  }
  if (rPr.scale !== undefined) {
    xml.leafNode("w:w", { "w:val": xmlValue(rPr.scale, "w:val") });
  }
  if (rPr.kern !== undefined) {
    xml.leafNode("w:kern", { "w:val": xmlValue(rPr.kern, "w:val") });
  }
  if (rPr.position !== undefined) {
    xml.leafNode("w:position", { "w:val": xmlValue(rPr.position, "w:val") });
  }

  // 13. sz, szCs
  if (rPr.size !== undefined) {
    xml.leafNode("w:sz", { "w:val": xmlValue(rPr.size, "w:val") });
  }
  if (rPr.sizeCs !== undefined) {
    xml.leafNode("w:szCs", { "w:val": xmlValue(rPr.sizeCs, "w:val") });
  }

  // 14. highlight
  const highlight = writtenToken(rPr, "highlight", WRITTEN.highlight, "highlight");
  if (highlight !== undefined) {
    xml.leafNode("w:highlight", { "w:val": highlight });
  }

  // 15. u (underline)
  const keptUnderline = unrecognizedEntry(rPr, "underline");
  if (keptUnderline !== undefined) {
    xml.leafNode("w:u", {
      "w:val": keptUnderline.value,
      ...(keptUnderline.with?.color === undefined ? {} : { "w:color": keptUnderline.with.color })
    });
  } else if (rPr.underline !== undefined) {
    if (typeof rPr.underline === "boolean") {
      xml.leafNode("w:u", { "w:val": rPr.underline ? "single" : "none" });
    } else if (typeof rPr.underline === "string") {
      xml.leafNode("w:u", {
        "w:val": writtenToken(rPr, "underline", WRITTEN.underline, "underline")!
      });
    } else {
      const spec = rPr.underline as UnderlineSpec;
      const attrs: Record<string, string> = {
        "w:val": writtenToken(spec, "style", WRITTEN.underline, "underline.style")!
      };
      if (spec.color) {
        attrs["w:color"] = spec.color;
      }
      xml.leafNode("w:u", attrs);
    }
  }

  // 16. effect (text animation)
  const effect = writtenToken(rPr, "effect", WRITTEN.effect, "effect");
  if (effect !== undefined) {
    xml.leafNode("w:effect", { "w:val": effect });
  }

  // 17. bdr (character border)
  if (rPr.border) {
    renderBorderElement(xml, "w:bdr", rPr.border);
  }

  // 18. shd
  if (rPr.shading) {
    const shading = rPr.shading;
    within("shading", () => renderShading(xml, shading));
  }

  // 19. fitText
  if (rPr.fitText) {
    const attrs: Record<string, string> = { "w:val": xmlValue(rPr.fitText.val, "w:val") };
    if (rPr.fitText.id !== undefined) {
      attrs["w:id"] = xmlValue(rPr.fitText.id, "w:id");
    }
    xml.leafNode("w:fitText", attrs);
  }

  // 20. vertAlign
  const vertAlign = writtenToken(rPr, "vertAlign", WRITTEN.vertAlign, "vertAlign");
  if (vertAlign !== undefined) {
    xml.leafNode("w:vertAlign", { "w:val": vertAlign });
  }

  // 21. rtl
  if (rPr.rightToLeft !== undefined) {
    xml.leafNode("w:rtl", !rPr.rightToLeft ? { "w:val": "0" } : undefined);
  }

  // 22. cs (complex script toggle)
  if (rPr.complexScript !== undefined) {
    xml.leafNode("w:cs", !rPr.complexScript ? { "w:val": "0" } : undefined);
  }

  // 23. em (emphasis mark)
  const emphasisMark = writtenToken(rPr, "emphasisMark", WRITTEN.emphasisMark, "emphasisMark");
  if (emphasisMark !== undefined) {
    xml.leafNode("w:em", { "w:val": emphasisMark });
  }

  // 24. lang
  if (rPr.language) {
    const attrs: Record<string, string> = {};
    if (rPr.language.val) {
      attrs["w:val"] = rPr.language.val;
    }
    if (rPr.language.eastAsia) {
      attrs["w:eastAsia"] = rPr.language.eastAsia;
    }
    if (rPr.language.bidi) {
      attrs["w:bidi"] = rPr.language.bidi;
    }
    xml.leafNode("w:lang", attrs);
  }

  // 25. eastAsianLayout (ECMA-376 §17.3.2.10)
  if (rPr.eastAsianLayout) {
    const ea = rPr.eastAsianLayout;
    const attrs: Record<string, string> = {};
    if (ea.id != null) {
      attrs["w:id"] = xmlValue(ea.id, "w:id");
    }
    if (ea.combine) {
      attrs["w:combine"] = "1";
    }
    const combineBrackets = writtenToken(
      ea,
      "combineBrackets",
      WRITTEN.combineBrackets,
      "eastAsianLayout.combineBrackets"
    );
    if (combineBrackets !== undefined) {
      attrs["w:combineBrackets"] = combineBrackets;
    }
    if (ea.vert) {
      attrs["w:vert"] = "1";
    }
    if (ea.vertCompress) {
      attrs["w:vertCompress"] = "1";
    }
    if (Object.keys(attrs).length > 0) {
      xml.leafNode("w:eastAsianLayout", attrs);
    }
  }

  // 26. specVanish
  if (rPr.specVanish !== undefined) {
    xml.leafNode("w:specVanish", !rPr.specVanish ? { "w:val": "0" } : undefined);
  }

  // 27. oMath
  if (rPr.math !== undefined) {
    xml.leafNode("w:oMath", !rPr.math ? { "w:val": "0" } : undefined);
  }

  // 28. rPrChange (track changes) — always last; NOT recursed into when rendering previousProperties
  if (!insidePropertyChange && rPr.propertyChange) {
    const change = rPr.propertyChange;
    xml.openNode("w:rPrChange", revisionAttributes(change.revision));
    xml.openNode("w:rPr");
    // A paragraph mark's revisions as they stood come first (`CT_ParaRPrOriginal`), their ids claimed as any other's.
    for (const { element, previous } of PARAGRAPH_MARK_REVISIONS) {
      const revision = change.previousMarkRevisions?.[previous];
      if (revision) {
        xml.leafNode(`w:${element}`, revisionAttributes(revision));
      }
    }
    if (change.previousProperties) {
      const previous = change.previousProperties;
      within("propertyChange.previousProperties", () =>
        renderRunPropertiesContents(xml, previous, true)
      );
    }
    xml.closeNode();
    xml.closeNode();
  }
}

/** Render w:shd element. */
export function renderShading(xml: XmlSink, shd: Shading): void {
  xml.leafNode("w:shd", {
    "w:val": writtenToken(shd, "pattern", WRITTEN.shading, "pattern") ?? "clear",
    "w:color": shd.color ?? "auto",
    "w:fill": shd.fill
  });
}

/** Render an inline image (w:drawing > wp:inline). */
function renderInlineImage(
  xml: XmlSink,
  img: InlineImageContent,
  helpers: RenderHelpers | undefined
): void {
  const imageRemap = helpers?.imageRemap;
  const drawingId = helpers?.nextDocPrId?.() ?? img.drawingId ?? 1;
  const name = img.name ?? "Picture";

  // Resolve the relationship id used in r:embed: prefer a packager-provided
  // remap (used when the model rId clashed with an existing relationship in
  // the same .rels file), otherwise emit the model rId verbatim. We never
  // mutate the model itself.
  const embedRId = imageRemap?.get(img.rId) ?? img.rId;
  const svgEmbedRId = img.svgRId ? (imageRemap?.get(img.svgRId) ?? img.svgRId) : undefined;

  xml.openNode("w:drawing");
  const frame = frameModel("inline", "picture", img, "Picture");
  const then = img._frame ? frameModel("inline", "picture", img._frame.read, "Picture") : undefined;
  openDrawingFrame(xml, frame, img._frame, then, drawingId, helpers);

  xml.openNode("a:graphic", { "xmlns:a": NS_A });
  xml.openNode("a:graphicData", { uri: URI_PIC });

  xml.openNode("pic:pic", { "xmlns:pic": NS_PIC });

  // nvPicPr
  xml.openNode("pic:nvPicPr");
  xml.leafNode("pic:cNvPr", { id: xmlValue(drawingId, "id"), name });
  xml.leafNode("pic:cNvPicPr");
  xml.closeNode();

  // blipFill
  xml.openNode("pic:blipFill");
  if (img.svgRId) {
    xml.openNode("a:blip", { "r:embed": embedRId });
    xml.openNode("a:extLst");
    xml.openNode("a:ext", { uri: GUID_SVG });
    xml.leafNode("asvg:svgBlip", {
      "xmlns:asvg": NS_ASVG,
      "r:embed": svgEmbedRId!
    });
    xml.closeNode(); // a:ext
    xml.closeNode(); // a:extLst
    xml.closeNode(); // a:blip
  } else {
    xml.leafNode("a:blip", { "r:embed": embedRId });
  }
  // Source rectangle (crop)
  if (img.srcRect) {
    const sr = img.srcRect;
    const srAttrs: Record<string, string> = {};
    if (sr.l !== undefined) {
      srAttrs["l"] = drawingInteger(sr.l, "srcRect.l");
    }
    if (sr.t !== undefined) {
      srAttrs["t"] = drawingInteger(sr.t, "srcRect.t");
    }
    if (sr.r !== undefined) {
      srAttrs["r"] = drawingInteger(sr.r, "srcRect.r");
    }
    if (sr.b !== undefined) {
      srAttrs["b"] = drawingInteger(sr.b, "srcRect.b");
    }
    xml.leafNode("a:srcRect", srAttrs);
  }
  xml.openNode("a:stretch");
  xml.leafNode("a:fillRect");
  xml.closeNode();
  xml.closeNode();

  // spPr
  xml.openNode("pic:spPr");

  // Transform with optional rotation/flip
  const xfrmAttrs: Record<string, string> = {};
  if (img.rotation !== undefined && img.rotation !== 0) {
    xfrmAttrs["rot"] = drawingInteger(img.rotation, "rotation");
  }
  if (img.flipHorizontal) {
    xfrmAttrs["flipH"] = "1";
  }
  if (img.flipVertical) {
    xfrmAttrs["flipV"] = "1";
  }
  xml.openNode("a:xfrm", Object.keys(xfrmAttrs).length > 0 ? xfrmAttrs : undefined);
  xml.leafNode("a:off", { x: "0", y: "0" });
  xml.leafNode("a:ext", {
    cx: drawingInteger(img.width, "width"),
    cy: drawingInteger(img.height, "height")
  });
  xml.closeNode();

  xml.openNode("a:prstGeom", { prst: "rect" });
  xml.leafNode("a:avLst");
  xml.closeNode();

  // Outline
  if (img.outline) {
    const lnAttrs: Record<string, string> = {};
    if (img.outline.width !== undefined) {
      lnAttrs["w"] = drawingInteger(img.outline.width, "outline.width");
    }
    xml.openNode("a:ln", Object.keys(lnAttrs).length > 0 ? lnAttrs : undefined);
    if (img.outline.color) {
      xml.openNode("a:solidFill");
      xml.leafNode("a:srgbClr", { val: img.outline.color });
      xml.closeNode();
    }
    xml.closeNode();
  }

  xml.closeNode(); // pic:spPr

  xml.closeNode(); // pic:pic
  xml.closeNode(); // a:graphicData
  xml.closeNode(); // a:graphic
  closeDrawingFrame(xml, frame, img._frame, helpers); // wp:inline
  xml.closeNode(); // w:drawing
}

/** Render w:ffData element for legacy form fields. */
function renderFfData(xml: XmlSink, ff: FormField): void {
  xml.openNode("w:ffData");

  if (ff.name) {
    xml.leafNode("w:name", { "w:val": ff.name });
  }
  if (ff.type !== "checkBox" && ff.enabled !== undefined) {
    xml.leafNode("w:enabled", ff.enabled ? undefined : { "w:val": "0" });
  }

  if (ff.type === "text") {
    xml.openNode("w:textInput");
    if (ff.default !== undefined) {
      xml.leafNode("w:default", { "w:val": ff.default });
    }
    if (ff.maxLength !== undefined) {
      xml.leafNode("w:maxLength", { "w:val": xmlValue(ff.maxLength, "w:val") });
    }
    if (ff.format) {
      xml.leafNode("w:format", { "w:val": ff.format });
    }
    xml.closeNode();
    if (ff.helpText) {
      xml.leafNode("w:helpText", { "w:type": "text", "w:val": ff.helpText });
    }
    if (ff.statusText) {
      xml.leafNode("w:statusText", { "w:type": "text", "w:val": ff.statusText });
    }
  } else if (ff.type === "checkBox") {
    xml.openNode("w:checkBox");
    if (ff.size !== undefined) {
      xml.leafNode("w:size", { "w:val": xmlValue(ff.size, "w:val") });
    } else {
      xml.leafNode("w:sizeAuto");
    }
    if (ff.default !== undefined) {
      xml.leafNode("w:default", { "w:val": ff.default ? "1" : "0" });
    }
    if (ff.checked !== undefined) {
      xml.leafNode("w:checked", { "w:val": ff.checked ? "1" : "0" });
    }
    xml.closeNode();
  } else if (ff.type === "dropDown") {
    xml.openNode("w:ddList");
    // CT_FFDDList: result, default, listEntry* — in that order.
    if (ff.result !== undefined) {
      xml.leafNode("w:result", { "w:val": xmlValue(ff.result, "w:val") });
    }
    if (ff.default !== undefined) {
      xml.leafNode("w:default", { "w:val": xmlValue(ff.default, "w:val") });
    }
    if (ff.entries) {
      for (const entry of ff.entries) {
        // Word rejects FORMDROPDOWN list entries with an empty value
        // ("Word experienced an error trying to open the file"). Substitute a
        // single space so an intended blank/placeholder item still renders and
        // the entry indices (and `w:default`) stay aligned.
        xml.leafNode("w:listEntry", { "w:val": entry === "" ? " " : entry });
      }
    }
    xml.closeNode();
    if (ff.helpText) {
      xml.leafNode("w:helpText", { "w:type": "text", "w:val": ff.helpText });
    }
    if (ff.statusText) {
      xml.leafNode("w:statusText", { "w:type": "text", "w:val": ff.statusText });
    }
  }

  xml.closeNode(); // ffData
}

/**
 * Emit a UTF-8 text payload as one or more `<w:t>` elements separated by
 * `<w:br/>` whenever the source contains a newline. OOXML's CT_Text
 * forbids `\n` / `\r` inside its value — Word silently rejects packages
 * that contain them. Used by both run text content and field cached
 * values.
 */
function writeTextWithBreaks(xml: XmlSink, value: string): void {
  if (value.indexOf("\n") < 0 && value.indexOf("\r") < 0) {
    xml.openNode("w:t", { "xml:space": "preserve" });
    xml.writeText(value);
    xml.closeNode();
    return;
  }
  const segments = value.replace(/\r\n?/g, "\n").split("\n");
  for (let i = 0; i < segments.length; i++) {
    if (segments[i].length > 0) {
      xml.openNode("w:t", { "xml:space": "preserve" });
      xml.writeText(segments[i]);
      xml.closeNode();
    }
    if (i < segments.length - 1) {
      xml.leafNode("w:br");
    }
  }
}

/** Render a field code (PAGE, NUMPAGES, etc.). Inherits run properties from the containing run. */
export function renderField(
  xml: XmlSink,
  field: FieldContent,
  rPr?: RunProperties,
  helpers?: RenderHelpers,
  deleted = false
): void {
  // Inside a deletion, instruction and result text are deleted text.
  const instrText = deleted ? "w:delInstrText" : "w:instrText";
  // Helper to emit inherited rPr in each field sub-run
  const emitRPr = (): void => {
    if (rPr) {
      renderRunProperties(xml, rPr);
    }
  };
  // A whole field's instruction is written as the reader keeps it — trimmed
  // (see `FieldContent.instruction`) — so what is written reads back the same
  // and writes the same again. Markers inside it move with the text.
  const lead = field.fieldChar
    ? 0
    : field.instruction.length - field.instruction.trimStart().length;
  const instruction = field.fieldChar ? field.instruction : field.instruction.trim();
  // Write `text` as runs made by `writePiece`, with the range markers of
  // `part` between them at their offsets.
  const markers = (field.rangeMarkers ?? []).map(entry =>
    entry.part === "instruction" && lead > 0
      ? { ...entry, offset: Math.min(Math.max(entry.offset - lead, 0), instruction.length) }
      : entry
  );
  const writePart = (
    part: "instruction" | "result",
    text: string,
    writePiece: (piece: string) => void
  ): void => {
    let at = 0;
    for (const entry of markers) {
      if (entry.part !== part) {
        continue;
      }
      const offset = Math.min(Math.max(entry.offset, at), text.length);
      if (offset > at) {
        writePiece(text.slice(at, offset));
        at = offset;
      }
      renderRangeMarker(xml, entry.marker, helpers);
    }
    // An instruction is always written; a result when there is one, even empty.
    if (
      at < text.length ||
      (at === 0 && (part === "instruction" || field.cachedValue !== undefined))
    ) {
      writePiece(text.slice(at));
    }
  };

  // A field character on its own: the field's other characters and its
  // result are elsewhere in the content (see `FieldContent.fieldChar`).
  if (field.fieldChar) {
    const writeInstruction = (): void => {
      if (field.instruction) {
        xml.openNode("w:r");
        emitRPr();
        xml.openNode(instrText, { "xml:space": "preserve" });
        xml.writeText(field.instruction);
        xml.closeNode();
        xml.closeNode();
      }
    };
    if (field.fieldChar !== "begin") {
      writeInstruction();
    }
    xml.openNode("w:r");
    emitRPr();
    if (field.fieldChar === "begin" && field.formField) {
      xml.openNode("w:fldChar", { "w:fldCharType": "begin" });
      renderFfData(xml, field.formField);
      xml.closeNode();
    } else {
      xml.leafNode("w:fldChar", { "w:fldCharType": field.fieldChar });
    }
    xml.closeNode();
    if (field.fieldChar === "begin") {
      writeInstruction();
    }
    return;
  }

  // Begin
  xml.openNode("w:r");
  emitRPr();
  if (field.formField) {
    xml.openNode("w:fldChar", { "w:fldCharType": "begin" });
    renderFfData(xml, field.formField);
    xml.closeNode();
  } else {
    xml.leafNode("w:fldChar", { "w:fldCharType": "begin" });
  }
  xml.closeNode();

  // Instruction
  writePart("instruction", instruction, piece => {
    xml.openNode("w:r");
    emitRPr();
    xml.openNode(instrText, { "xml:space": "preserve" });
    xml.writeText(piece);
    xml.closeNode();
    xml.closeNode();
  });

  // Separate
  xml.openNode("w:r");
  emitRPr();
  xml.leafNode("w:fldChar", { "w:fldCharType": "separate" });
  xml.closeNode();

  // Cached value
  writePart("result", field.cachedValue ?? "", piece => {
    xml.openNode("w:r");
    emitRPr();
    if (deleted) {
      xml.openNode("w:delText", { "xml:space": "preserve" });
      xml.writeText(piece);
      xml.closeNode();
    } else {
      writeTextWithBreaks(xml, piece);
    }
    xml.closeNode();
  });

  // End
  xml.openNode("w:r");
  emitRPr();
  xml.leafNode("w:fldChar", { "w:fldCharType": "end" });
  xml.closeNode();
}

/** Render a single piece of run content. Returns true if rendered inside a w:r, false if it creates its own runs. */
function renderRunContent(xml: XmlSink, content: RunContent, helpers?: RenderHelpers): boolean {
  switch (content.type) {
    case "text":
      if (content.fieldCode) {
        xml.openNode("w:instrText", { "xml:space": "preserve" });
        xml.writeText(content.text);
        xml.closeNode();
        return true;
      }
      // OOXML's <w:t> is a string with no embedded line breaks (the schema
      // forbids U+000A / U+000D inside its text node). Authors writing
      // multi-line cell labels conventionally pass `\n` in the source string;
      // we split those into multiple <w:t> + <w:br/> pairs so Word renders a
      // soft line break instead of rejecting the file.
      writeTextWithBreaks(xml, content.text);
      return true;

    case "break":
      if (content.breakType) {
        xml.leafNode("w:br", { "w:type": content.breakType });
      } else {
        xml.leafNode("w:br");
      }
      return true;

    case "tab":
      xml.leafNode("w:tab");
      return true;

    case "ptab": {
      const ptabAttrs: Record<string, string> = {
        "w:alignment": content.alignment,
        "w:relativeTo": content.relativeTo
      };
      if (content.leader) {
        ptabAttrs["w:leader"] = content.leader;
      }
      xml.leafNode("w:ptab", ptabAttrs);
      return true;
    }

    case "ruby": {
      xml.openNode("w:ruby");
      renderRubyProperties(xml, content, helpers);
      // Ruby text (w:rt)
      xml.openNode("w:rt");
      for (const run of content.rubyText) {
        renderRun(xml, run, helpers);
      }
      xml.closeNode();
      // Base text (w:rubyBase)
      xml.openNode("w:rubyBase");
      for (const run of content.baseText) {
        renderRun(xml, run, helpers);
      }
      xml.closeNode();
      xml.closeNode(); // w:ruby
      return true;
    }

    case "symbol":
      xml.leafNode("w:sym", { "w:font": content.font, "w:char": content.char });
      return true;

    case "footnoteRef": {
      const attrs: Record<string, string> = { "w:id": xmlValue(content.id, "w:id") };
      if (content.customMarkFollows) {
        attrs["w:customMarkFollows"] = "1";
      }
      xml.leafNode("w:footnoteReference", attrs);
      return true;
    }

    case "endnoteRef": {
      const attrs: Record<string, string> = { "w:id": xmlValue(content.id, "w:id") };
      if (content.customMarkFollows) {
        attrs["w:customMarkFollows"] = "1";
      }
      xml.leafNode("w:endnoteReference", attrs);
      return true;
    }

    case "image":
      // Skip placeholder images (rId === ""). They originate from import
      // pipelines like html-import that don't register the underlying
      // ImageDef — emitting <w:drawing> with a missing r:embed produces a
      // dangling reference Word rejects.
      if (!content.rId) {
        if (content.altText) {
          xml.openNode("w:t", { "xml:space": "preserve" });
          xml.writeText(content.altText);
          xml.closeNode();
        }
        return true;
      }
      renderInlineImage(xml, content, helpers);
      return true;

    case "field":
      // Fields create their own runs — must be rendered outside the current run
      return false;

    case "carriageReturn":
      xml.leafNode("w:cr");
      return true;

    case "noBreakHyphen":
      xml.leafNode("w:noBreakHyphen");
      return true;

    case "softHyphen":
      xml.leafNode("w:softHyphen");
      return true;

    case "lastRenderedPageBreak":
      xml.leafNode("w:lastRenderedPageBreak");
      return true;

    case "annotationReference":
      xml.leafNode("w:annotationRef");
      return true;

    case "dateField":
      // Rendered as a field instruction
      return false;

    case "opaqueRun": {
      // Honor the rawXmlPolicy from the active security policy.
      const policy = helpers?.rawXmlPolicy;
      if (policy === "reject") {
        throw new DocxRawXmlPolicyError("opaqueRun");
      }
      if (policy !== "strip") {
        // "preserve" (default) — write verbatim.
        xml.writeRaw(prepareRawMarkup(content.rawXml, helpers));
      }
      return true;
    }

    default:
      unwritableNode("type", "a run content kind", (content as { type?: unknown }).type);
  }
}

/** Render a w:r element. */
export function renderRun(xml: XmlSink, run: Run, helpers?: RenderHelpers): void {
  // Separate field content that needs its own runs
  const normalContent: RunContent[] = [];
  const fieldContent: (FieldContent | RunContent)[] = [];
  const content = writableList(run.content, "content");
  // Where each piece came from, to name it if it cannot be written.
  const normalAt: number[] = [];
  const fieldAt: number[] = [];

  for (let i = 0; i < content.length; i++) {
    const c = content[i]!;
    if (typeof c !== "object" || c === null) {
      unwritableNode(`content[${i}]`, "a run content node", c);
    }
    if (c.type === "field") {
      fieldAt.push(i);
      fieldContent.push(c);
    } else if (c.type === "dateField") {
      // Convert date field to field instruction.
      // Use the model's cachedValue if provided; otherwise leave empty (deterministic output).
      const fmt = c.format ?? "yyyy-MM-dd";
      const lang = c.language ?? "en-US";
      fieldContent.push({
        type: "field",
        instruction: ` DATE \\@ "${fmt}" \\l ${lang} `,
        cachedValue: c.cachedValue ?? ""
      });
      fieldAt.push(i);
    } else {
      normalContent.push(c);
      normalAt.push(i);
    }
  }

  // Render normal content inside a single w:r
  if (normalContent.length > 0) {
    xml.openNode("w:r");
    if (run.properties) {
      const properties = run.properties;
      within("properties", () => renderRunProperties(xml, properties));
    }
    for (let k = 0; k < normalContent.length; k++) {
      try {
        renderRunContent(xml, normalContent[k]!, helpers);
      } catch (error) {
        throw atNode(`content[${normalAt[k]}]`, error);
      }
    }
    xml.closeNode();
  }

  // A field writes this run's properties into each run of its own; a run that
  // is only fields has its properties checked here, so a bad one is named at
  // `properties` rather than inside the field.
  if (normalContent.length === 0 && fieldContent.length > 0 && run.properties) {
    const properties = run.properties;
    within("properties", () => renderRunProperties(new XmlWriter(), properties));
  }

  // Render field content (each field creates multiple runs, inheriting this run's properties)
  for (let k = 0; k < fieldContent.length; k++) {
    const fc = fieldContent[k]!;
    if (fc.type === "field") {
      try {
        renderField(xml, fc as FieldContent, run.properties, helpers);
      } catch (error) {
        throw atNode(`content[${fieldAt[k]}]`, error);
      }
    }
  }
}

/**
 * A ruby's `w:rubyPr`, complete. `CT_Ruby` requires it and `CT_RubyPr` requires every child but `dirty`; only the
 * properties the model stated were written, and none at all without any, which Office repairs. What the model leaves
 * out is what Word fills in when it saves such a ruby: the base text's size — its own, or the document's default run
 * size — half of it for the ruby text, two half-points less for the raise, centred.
 */
function renderRubyProperties(
  xml: XmlSink,
  ruby: RubyContent,
  helpers: RenderHelpers | undefined
): void {
  const p = ruby.properties ?? {};
  const base =
    p.baseFontSize ??
    ruby.baseText.find(run => run.properties?.size !== undefined)?.properties?.size ??
    helpers?.defaultRunSize ??
    // A run with no size anywhere is 10pt.
    20;
  xml.openNode("w:rubyPr");
  xml.leafNode("w:rubyAlign", { "w:val": p.align ?? "center" });
  xml.leafNode("w:hps", { "w:val": xmlValue(p.fontSize ?? Math.floor(base / 2), "w:val") });
  xml.leafNode("w:hpsRaise", { "w:val": xmlValue(p.raise ?? Math.max(0, base - 2), "w:val") });
  xml.leafNode("w:hpsBaseText", { "w:val": xmlValue(base, "w:val") });
  xml.leafNode("w:lid", { "w:val": p.language ?? rubyLanguage(ruby) });
  xml.closeNode();
}

/**
 * The language a ruby without one is written with, which `w:lid` cannot be absent: the East Asian language its text is
 * in, decided as the document's East Asian defaults are (`eastAsianDefaultsFor` — Han it cannot place is Simplified
 * Chinese), and Japanese, where ruby comes from, for text with none.
 */
function rubyLanguage(ruby: RubyContent): string {
  const text = [...ruby.baseText, ...ruby.rubyText].map(extractRunText).join("");
  return eastAsianDefaultsFor(text)?.language.eastAsia ?? "ja-JP";
}
