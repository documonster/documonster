/**
 * DOCX Reader - Image Parsers
 *
 * Parsers for inline and floating images (wp:inline / wp:anchor).
 * These are pure parsers that don't depend on ReaderContext.
 */

import { parseXsdBoolean } from "@utils/xsd-boolean";
import { WRITTEN, readToken } from "@word/core/argument-checks";
import type { Mutable } from "@word/core/internal-utils";
import { frameFieldsOf, readDrawingFrame } from "@word/reader/drawing-frame";
import { parseOutline, parseSrcRect, parseSvgBlip, parseXfrm } from "@word/reader/drawing-helpers";
import { safeParseInt, serializeElement } from "@word/reader/parse-utils";
import type { FloatingImage, InlineImageContent, OpaqueRunContent, RunContent } from "@word/types";
import { findChild, textContent } from "@xml/dom";
import type { XmlElement } from "@xml/types";

function parseDrawingContent(drawingEl: XmlElement, content: RunContent[]): void {
  // Look for wp:inline
  const inlineEl = findChild(drawingEl, "wp:inline");
  if (inlineEl) {
    const extentEl = findChild(inlineEl, "wp:extent");
    const docPrEl = findChild(inlineEl, "wp:docPr");
    const graphicEl = findChild(inlineEl, "a:graphic");
    const graphicDataEl = graphicEl ? findChild(graphicEl, "a:graphicData") : undefined;
    const picEl = graphicDataEl ? findChild(graphicDataEl, "pic:pic") : undefined;
    const blipFillEl = picEl ? findChild(picEl, "pic:blipFill") : undefined;
    const blipEl = blipFillEl ? findChild(blipFillEl, "a:blip") : undefined;

    const rId = blipEl?.attributes["r:embed"];
    if (!rId) {
      // Non-picture inline drawing (chart, SmartArt, OLE, generic shape).
      // Preserve the entire <w:drawing>…</w:drawing> as an opaque run content
      // so the element survives a parse → write round-trip even when the
      // surrounding paragraph lives inside a table cell, header, footer or
      // SDT — locations where the body-level floating-content extractor
      // never runs.
      content.push({
        type: "opaqueRun",
        rawXml: serializeElement(drawingEl)
      } satisfies OpaqueRunContent);
      return;
    }

    const cx = safeParseInt(extentEl?.attributes["cx"], 0);
    const cy = safeParseInt(extentEl?.attributes["cy"], 0);

    const img: Mutable<InlineImageContent> = {
      type: "image",
      rId,
      width: cx,
      height: cy,
      altText: docPrEl?.attributes["descr"],
      name: docPrEl?.attributes["name"],
      drawingId: docPrEl ? safeParseInt(docPrEl.attributes["id"], 1) : undefined
    };

    // Parse xfrm for rotation/flip + outline
    const spPrEl = picEl ? findChild(picEl, "pic:spPr") : undefined;
    if (spPrEl) {
      parseXfrm(spPrEl, img);
      const outline = parseOutline(spPrEl);
      if (outline) {
        img.outline = outline;
      }
    }

    // Source rectangle (crop)
    if (blipFillEl) {
      const srcRect = parseSrcRect(blipFillEl);
      if (srcRect) {
        img.srcRect = srcRect;
      }
    }

    // SVG blip in a:extLst
    if (blipEl) {
      const svgRId = parseSvgBlip(blipEl);
      if (svgRId) {
        img.svgRId = svgRId;
      }
    }

    img._frame = readDrawingFrame(inlineEl, frameFieldsOf(img));
    content.push(img);
    return;
  }

  // An anchored drawing — a floating picture, shape or chart. Kept verbatim
  // here so it survives wherever the paragraph lives: in a header, footer,
  // note, comment or table cell. A top-level body paragraph additionally
  // lifts it out as a modelled block, and drops this copy (see
  // `stripDrawingOpaqueRuns`).
  if (findChild(drawingEl, "wp:anchor")) {
    content.push({
      type: "opaqueRun",
      rawXml: serializeElement(drawingEl)
    } satisfies OpaqueRunContent);
  }
}

// =============================================================================
// Floating Image Parser
// =============================================================================

function parseFloatingImage(anchorEl: XmlElement): FloatingImage | undefined {
  const docPrEl = findChild(anchorEl, "wp:docPr");
  const extentEl = findChild(anchorEl, "wp:extent");
  const graphicEl = findChild(anchorEl, "a:graphic");
  const graphicDataEl = graphicEl ? findChild(graphicEl, "a:graphicData") : undefined;
  const picEl = graphicDataEl ? findChild(graphicDataEl, "pic:pic") : undefined;
  const blipFillEl = picEl ? findChild(picEl, "pic:blipFill") : undefined;
  const blipEl = blipFillEl ? findChild(blipFillEl, "a:blip") : undefined;

  const rId = blipEl?.attributes["r:embed"];
  if (!rId) {
    return undefined;
  }

  const cx = safeParseInt(extentEl?.attributes["cx"], 0);
  const cy = safeParseInt(extentEl?.attributes["cy"], 0);

  const img: Mutable<FloatingImage> = {
    type: "floatingImage",
    rId,
    width: cx,
    height: cy,
    altText: docPrEl?.attributes["descr"],
    name: docPrEl?.attributes["name"],
    drawingId: docPrEl ? safeParseInt(docPrEl.attributes["id"], 1) : undefined
  };

  // Attributes
  if (parseXsdBoolean(anchorEl.attributes["behindDoc"])) {
    img.behindDoc = true;
  }
  if (parseXsdBoolean(anchorEl.attributes["locked"])) {
    img.lockAnchor = true;
  }
  if (parseXsdBoolean(anchorEl.attributes["layoutInCell"]) === false) {
    img.layoutInCell = false;
  }
  if (parseXsdBoolean(anchorEl.attributes["allowOverlap"]) === false) {
    img.allowOverlap = false;
  }
  const rh = anchorEl.attributes["relativeHeight"];
  if (rh) {
    const n = parseInt(rh, 10);
    if (Number.isFinite(n)) {
      img.relativeHeight = n;
    }
  }
  // Dist* — guard each parseInt against NaN so a hostile attribute
  // never round-trips back into the output XML as the literal "NaN"
  // (Word rejects such files).
  const distT = anchorEl.attributes["distT"];
  if (distT) {
    const n = parseInt(distT, 10);
    if (Number.isFinite(n)) {
      img.distT = n;
    }
  }
  const distB = anchorEl.attributes["distB"];
  if (distB) {
    const n = parseInt(distB, 10);
    if (Number.isFinite(n)) {
      img.distB = n;
    }
  }
  const distL = anchorEl.attributes["distL"];
  if (distL) {
    const n = parseInt(distL, 10);
    if (Number.isFinite(n)) {
      img.distL = n;
    }
  }
  const distR = anchorEl.attributes["distR"];
  if (distR) {
    const n = parseInt(distR, 10);
    if (Number.isFinite(n)) {
      img.distR = n;
    }
  }

  // Simple positioning
  if (parseXsdBoolean(anchorEl.attributes["simplePos"])) {
    const sposEl = findChild(anchorEl, "wp:simplePos");
    if (sposEl) {
      const x = safeParseInt(sposEl.attributes["x"], 0);
      const y = safeParseInt(sposEl.attributes["y"], 0);
      img.simplePos = { x, y };
    }
  }

  // Horizontal position
  const hPosEl = findChild(anchorEl, "wp:positionH");
  if (hPosEl) {
    const h: Mutable<NonNullable<FloatingImage["horizontalPosition"]>> = {};
    h.relativeTo = readToken(
      hPosEl.attributes["relativeFrom"],
      WRITTEN.horizontalRelative,
      h,
      "relativeTo"
    ) as NonNullable<FloatingImage["horizontalPosition"]>["relativeTo"];
    const offsetEl = findChild(hPosEl, "wp:posOffset");
    if (offsetEl) {
      const n = parseInt(textContent(offsetEl), 10);
      if (Number.isFinite(n)) {
        h.offset = n;
      }
    }
    const alignEl = findChild(hPosEl, "wp:align");
    if (alignEl) {
      h.align = readToken(textContent(alignEl), WRITTEN.horizontalAlign, h, "align") as NonNullable<
        FloatingImage["horizontalPosition"]
      >["align"];
    }
    img.horizontalPosition = h;
  }

  // Vertical position
  const vPosEl = findChild(anchorEl, "wp:positionV");
  if (vPosEl) {
    const v: Mutable<NonNullable<FloatingImage["verticalPosition"]>> = {};
    v.relativeTo = readToken(
      vPosEl.attributes["relativeFrom"],
      WRITTEN.verticalRelative,
      v,
      "relativeTo"
    ) as NonNullable<FloatingImage["verticalPosition"]>["relativeTo"];
    const offsetEl = findChild(vPosEl, "wp:posOffset");
    if (offsetEl) {
      const n = parseInt(textContent(offsetEl), 10);
      if (Number.isFinite(n)) {
        v.offset = n;
      }
    }
    const alignEl = findChild(vPosEl, "wp:align");
    if (alignEl) {
      v.align = readToken(textContent(alignEl), WRITTEN.verticalAlign, v, "align") as NonNullable<
        FloatingImage["verticalPosition"]
      >["align"];
    }
    img.verticalPosition = v;
  }

  // Wrap
  for (const wrapChild of anchorEl.children) {
    if (wrapChild.type !== "element") {
      continue;
    }
    const wn = wrapChild.name;
    let wrap: Mutable<NonNullable<FloatingImage["wrap"]>> | undefined;
    if (wn === "wp:wrapSquare") {
      wrap = { style: "square" };
      wrap.side = readToken(wrapChild.attributes["wrapText"], WRITTEN.wrapSide, wrap, "side") as
        | NonNullable<FloatingImage["wrap"]>["side"]
        | undefined;
    } else if (wn === "wp:wrapTight") {
      wrap = { style: "tight" };
      wrap.side = readToken(wrapChild.attributes["wrapText"], WRITTEN.wrapSide, wrap, "side") as
        | NonNullable<FloatingImage["wrap"]>["side"]
        | undefined;
    } else if (wn === "wp:wrapThrough") {
      wrap = { style: "through" };
      wrap.side = readToken(wrapChild.attributes["wrapText"], WRITTEN.wrapSide, wrap, "side") as
        | NonNullable<FloatingImage["wrap"]>["side"]
        | undefined;
    } else if (wn === "wp:wrapTopAndBottom") {
      wrap = { style: "topAndBottom" };
    } else if (wn === "wp:wrapNone") {
      wrap = { style: "none" };
    }
    if (wrap) {
      // Parse wrap margins
      const distT = anchorEl.attributes["distT"];
      const distB = anchorEl.attributes["distB"];
      const distL = anchorEl.attributes["distL"];
      const distR = anchorEl.attributes["distR"];
      if (distT || distB || distL || distR) {
        const margins: {
          top?: number;
          bottom?: number;
          left?: number;
          right?: number;
        } = {};
        if (distT) {
          const n = parseInt(distT, 10);
          if (Number.isFinite(n)) {
            margins.top = n;
          }
        }
        if (distB) {
          const n = parseInt(distB, 10);
          if (Number.isFinite(n)) {
            margins.bottom = n;
          }
        }
        if (distL) {
          const n = parseInt(distL, 10);
          if (Number.isFinite(n)) {
            margins.left = n;
          }
        }
        if (distR) {
          const n = parseInt(distR, 10);
          if (Number.isFinite(n)) {
            margins.right = n;
          }
        }
        wrap.margins = margins;
      }
      img.wrap = wrap;
      break;
    }
  }

  // Rotation/flip from spPr
  const spPrEl = picEl ? findChild(picEl, "pic:spPr") : undefined;
  if (spPrEl) {
    parseXfrm(spPrEl, img);
    const outline = parseOutline(spPrEl);
    if (outline) {
      img.outline = outline;
    }
  }

  // SVG blip in a:extLst
  if (blipEl) {
    const svgRId = parseSvgBlip(blipEl);
    if (svgRId) {
      img.svgRId = svgRId;
    }
  }

  // Source rectangle (crop)
  if (blipFillEl) {
    const srcRect = parseSrcRect(blipFillEl);
    if (srcRect) {
      img.srcRect = srcRect;
    }
  }

  img._frame = readDrawingFrame(anchorEl, frameFieldsOf(img));
  return img;
}

export { parseDrawingContent, parseFloatingImage };
