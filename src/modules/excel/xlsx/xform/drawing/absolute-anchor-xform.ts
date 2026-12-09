import { mergeKeptAttributes } from "@excel/core/kept-attributes";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import {
  BaseCellAnchorXform,
  preservedObjectXforms
} from "@excel/xlsx/xform/drawing/base-cell-anchor-xform";
import { ClientDataXform } from "@excel/xlsx/xform/drawing/client-data-xform";
import { ExtXform } from "@excel/xlsx/xform/drawing/ext-xform";
import type { ExtModel } from "@excel/xlsx/xform/drawing/ext-xform";
import type { EchoNode } from "@excel/xlsx/xform/drawing/generic-echo-xform";
import { GraphicFrameXform } from "@excel/xlsx/xform/drawing/graphic-frame-xform";
import type { GraphicFrameModel } from "@excel/xlsx/xform/drawing/graphic-frame-xform";
import { PicXform } from "@excel/xlsx/xform/drawing/pic-xform";
import type { PicModel } from "@excel/xlsx/xform/drawing/pic-xform";
import { ShapeXform } from "@excel/xlsx/xform/drawing/shape-xform";
import type { ShapeRenderModel } from "@excel/xlsx/xform/drawing/shape-xform";
import { EMU_PER_PX } from "@utils/units";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface PosModel {
  x: number;
  y: number;
}

interface AbsoluteModel {
  range: { pos?: PosModel; ext?: ExtModel };
  picture?: PicModel;
  graphicFrame?: GraphicFrameModel;
  shape?: ShapeRenderModel;
  /** A group, shape or connector read from a file and written back verbatim. */
  preserved?: EchoNode;
  medium?: unknown;
}

/**
 * Xform for the <xdr:pos> element (absolute position in EMU).
 * Converts between EMU (in XML) and pixels (in model).
 */
class PosXform extends BaseXform<PosModel> {
  declare public map: Record<string, BaseXform>;

  constructor() {
    super();
    this.map = {};
    this.model = { x: 0, y: 0 };
  }

  get tag(): string {
    return "xdr:pos";
  }

  render(xmlStream: XmlSink, model: PosModel): void {
    xmlStream.leafNode(this.tag, {
      x: Math.floor(model.x * EMU_PER_PX),
      y: Math.floor(model.y * EMU_PER_PX)
    });
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (node.name === this.tag) {
      this.model = {
        x: parseInt(node.attributes.x ?? "0", 10) / EMU_PER_PX,
        y: parseInt(node.attributes.y ?? "0", 10) / EMU_PER_PX
      };
      return true;
    }
    return false;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

/**
 * Xform for <xdr:absoluteAnchor> — images positioned by absolute coordinates
 * rather than cell references.
 *
 * Structure:
 * ```xml
 * <xdr:absoluteAnchor>
 *   <xdr:pos x="0" y="0"/>
 *   <xdr:ext cx="1000000" cy="1000000"/>
 *   <xdr:pic>...</xdr:pic>
 *   <xdr:clientData/>
 * </xdr:absoluteAnchor>
 * ```
 */
class AbsoluteAnchorXform extends BaseCellAnchorXform {
  constructor() {
    super();

    this.map = {
      "xdr:pos": new PosXform(),
      "xdr:ext": new ExtXform({ tag: "xdr:ext" }),
      "xdr:pic": new PicXform(),
      // `xdr:graphicFrame` carries the chart / embedded object payload
      // for absolute-anchor sheet drawings. The oneCell / twoCell
      // counterparts already handled it; the absolute branch was
      // pic-only, so a chart authored with an absolute anchor (or
      // programmatically constructed via `{ pos, ext }`) silently
      // dropped its graphicFrame on write — the drawing XML emitted
      // `<xdr:absoluteAnchor><xdr:pos/><xdr:ext/><xdr:clientData/></xdr:absoluteAnchor>`
      // with no chart reference, so the anchor was ignored on open.
      "xdr:graphicFrame": new GraphicFrameXform(),
      "xdr:userShape": new ShapeXform(),
      ...preservedObjectXforms(),
      "xdr:clientData": new ClientDataXform()
    };
  }

  get tag(): string {
    return "xdr:absoluteAnchor";
  }

  prepare(model: AbsoluteModel, options: { index: number }): void {
    if (model.picture) {
      this.map["xdr:pic"].prepare(model.picture, options);
    } else if (model.graphicFrame) {
      this.map["xdr:graphicFrame"].prepare(model.graphicFrame, options);
    }
  }

  render(xmlStream: XmlSink, model: AbsoluteModel): void {
    xmlStream.openNode(this.tag);

    this.map["xdr:pos"].render(xmlStream, model.range.pos ?? { x: 0, y: 0 });
    this.map["xdr:ext"].render(xmlStream, model.range.ext);
    if (model.picture) {
      this.map["xdr:pic"].render(xmlStream, model.picture);
    } else if (model.graphicFrame) {
      this.map["xdr:graphicFrame"].render(xmlStream, model.graphicFrame);
    } else if (model.preserved) {
      this.renderPreserved(xmlStream, model.preserved);
    } else if (model.shape?.kind === "userShape") {
      this.map["xdr:userShape"].render(xmlStream, model.shape);
    }
    this.map["xdr:clientData"].render(xmlStream, model);

    xmlStream.closeNode();
  }

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        this.model.range.pos = this.map["xdr:pos"].model;
        this.model.range.ext = this.map["xdr:ext"].model;
        // The parser is shared by every anchor of the drawing: what it read is taken, and it is reset for the next.
        mergeKeptAttributes(this.model, this.map["xdr:clientData"].model);
        this.map["xdr:clientData"].reset();
        this.model.picture = this.map["xdr:pic"].model;
        this.model.graphicFrame = this.map["xdr:graphicFrame"].model;
        this.model.preserved = this.takePreserved();
        return false;
      default:
        return true;
    }
  }

  reconcile(
    model: AbsoluteModel,
    options: Parameters<BaseCellAnchorXform["reconcilePicture"]>[1]
  ): void {
    if (model.picture) {
      model.medium = this.reconcilePicture(model.picture, options);
    }
  }
}

export { AbsoluteAnchorXform };
