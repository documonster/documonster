import type { Color } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface EdgeModel {
  style?: string;
  color?: Partial<Color>;
}

interface BorderModel {
  top?: EdgeModel;
  left?: EdgeModel;
  bottom?: EdgeModel;
  right?: EdgeModel;
  diagonal?: EdgeModel & { up?: boolean; down?: boolean };
  vertical?: EdgeModel;
  horizontal?: EdgeModel;
  color?: Partial<Color>;
}

class EdgeXform extends BaseXform {
  declare private name: string;
  declare public map: { color: ColorXform };
  declare private defaultColor: Partial<Color> | undefined;
  declare public parser?: BaseXform;
  /** See {@link BorderXform.differential}: an edge that is there is recorded, with no line or with one. */
  declare private differential: boolean;

  constructor(name: string, differential = false) {
    super();

    this.name = name;
    this.differential = differential;
    this.map = {
      color: new ColorXform()
    };
  }

  get tag(): string {
    return this.name;
  }

  render(xmlStream: XmlSink, model?: EdgeModel, defaultColor?: Partial<Color>): void {
    const color = (model && model.color) || defaultColor || this.defaultColor;
    xmlStream.openNode(this.name);
    if (model && model.style) {
      xmlStream.addAttribute("style", model.style);
      if (color) {
        this.map.color.render(xmlStream, color);
      }
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.name: {
        const { style } = node.attributes;
        // `none` is the default: an edge that spells it out has no line, as one that leaves it out has none. In a
        // differential format the edge being there is itself the instruction — to take the line away — so it is
        // recorded with no style.
        if (style && style !== "none") {
          this.model = {
            style
          };
        } else {
          this.model = this.differential ? {} : undefined;
        }
        return true;
      }
      case "color":
        this.parser = this.map.color;
        this.parser.parseOpen(node);
        return true;
      default:
        return false;
    }
  }

  parseText(text: string): void {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }

    if (name === this.name) {
      if (this.map.color.model) {
        if (!this.model) {
          this.model = {};
        }
        this.model.color = this.map.color.model;
      }
    }

    return false;
  }

  validStyle(value: string): boolean {
    return EdgeXform.validStyleValues[value];
  }

  static validStyleValues: { [key: string]: boolean } = [
    "thin",
    "dashed",
    "dotted",
    "dashDot",
    "hair",
    "dashDotDot",
    "slantDashDot",
    "mediumDashed",
    "mediumDashDotDot",
    "mediumDashDot",
    "medium",
    "double",
    "thick"
  ].reduce((p: { [key: string]: boolean }, v: string) => {
    p[v] = true;
    return p;
  }, {});
}

// Border encapsulates translation from border model to/from xlsx
class BorderXform extends BaseXform {
  declare public map: { [key: string]: EdgeXform };
  declare public parser?: BaseXform;
  declare private diagonalUp: boolean | undefined;
  declare private diagonalDown: boolean | undefined;
  /**
   * How deep inside an element this xform does not model the parser currently is.
   *
   * Without it, the *close* of an unknown child was taken as the end of the border: the parent stopped
   * delegating, the real `</border>` never reached this xform, and the whole border — every edge already
   * read — was dropped. `<vertical>` and `<horizontal>` did exactly that to every differential format that
   * carried them, before they were modelled; anything the schema adds later would do it again.
   */
  declare private unknownDepth: number;
  /**
   * Whether this is the border of a differential format (`<dxf>`), which states only what it changes. An edge it
   * holds is an instruction even with no line — `<left/>` takes the cell's left border away — and an edge it does
   * not hold leaves the cell's as it is; a `diagonalUp="0"` it spells out is one too. Excel saves `<right/>` and
   * `<left/><right/>` in a `<dxf>` as two formats (`style-inheritance.node.test.ts`). A cell's format has every edge,
   * so there an edge with no line is no edge, and writing all four is what Excel does.
   */
  declare private differential: boolean;

  constructor(differential = false) {
    super();

    this.unknownDepth = 0;
    this.differential = differential;
    this.map = {
      top: new EdgeXform("top", differential),
      left: new EdgeXform("left", differential),
      bottom: new EdgeXform("bottom", differential),
      right: new EdgeXform("right", differential),
      diagonal: new EdgeXform("diagonal", differential),
      vertical: new EdgeXform("vertical", differential),
      horizontal: new EdgeXform("horizontal", differential)
    };
  }

  render(xmlStream: XmlSink, model: BorderModel): void {
    if (this.differential) {
      this.renderDifferential(xmlStream, model);
      return;
    }
    const { color } = model;
    xmlStream.openNode("border");
    if (model.diagonal && model.diagonal.style) {
      if (model.diagonal.up) {
        xmlStream.addAttribute("diagonalUp", "1");
      }
      if (model.diagonal.down) {
        xmlStream.addAttribute("diagonalDown", "1");
      }
    }
    const add = (edgeModel: EdgeModel | undefined, edgeXform: EdgeXform): void => {
      let edge = edgeModel;
      if (edge && !edge.color && model.color) {
        // don't mess with incoming models
        edge = {
          ...edge,
          color: model.color
        };
      }
      edgeXform.render(xmlStream, edge, color);
    };
    add(model.left, this.map.left);
    add(model.right, this.map.right);
    add(model.top, this.map.top);
    add(model.bottom, this.map.bottom);
    add(model.diagonal, this.map.diagonal);
    // Inner edges only when the model has them, so a cell's border is written exactly as before.
    if (model.vertical) {
      add(model.vertical, this.map.vertical);
    }
    if (model.horizontal) {
      add(model.horizontal, this.map.horizontal);
    }

    xmlStream.closeNode();
  }

  /** A differential format's border: only the edges it holds, and the diagonal flags it states. */
  private renderDifferential(xmlStream: XmlSink, model: BorderModel): void {
    xmlStream.openNode("border");
    const flag = (value: boolean | undefined) =>
      value === undefined ? undefined : value ? "1" : "0";
    const up = flag(model.diagonal?.up);
    const down = flag(model.diagonal?.down);
    if (up !== undefined) {
      xmlStream.addAttribute("diagonalUp", up);
    }
    if (down !== undefined) {
      xmlStream.addAttribute("diagonalDown", down);
    }
    for (const key of [
      "left",
      "right",
      "top",
      "bottom",
      "diagonal",
      "vertical",
      "horizontal"
    ] as const) {
      const edge = model[key];
      // A diagonal with no line is its flags alone, written above.
      if (edge && (key !== "diagonal" || edge.style !== undefined)) {
        this.map[key].render(
          xmlStream,
          !edge.color && model.color ? { ...edge, color: model.color } : edge,
          model.color
        );
      }
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (this.unknownDepth > 0) {
      this.unknownDepth++;
      return true;
    }
    switch (node.name) {
      case "border":
        this.reset();
        this.unknownDepth = 0;
        // Neither has a default: a cell's format reads one left out as off, a differential format as unstated.
        this.diagonalUp =
          parseXsdBoolean(node.attributes.diagonalUp) ?? (this.differential ? undefined : false);
        this.diagonalDown =
          parseXsdBoolean(node.attributes.diagonalDown) ?? (this.differential ? undefined : false);
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
          return true;
        }
        this.unknownDepth = 1;
        return true;
    }
  }

  parseText(text: string): void {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    if (this.unknownDepth > 0) {
      this.unknownDepth--;
      return true;
    }
    if (name === "border") {
      const model: BorderModel = {};
      let hasContent = false;
      const add = (
        key: "left" | "right" | "top" | "bottom" | "diagonal" | "vertical" | "horizontal",
        edgeModel: EdgeModel | undefined,
        extensions?: { up?: boolean; down?: boolean }
      ): void => {
        if (edgeModel) {
          if (extensions) {
            Object.assign(edgeModel, extensions);
          }
          model[key] = edgeModel;
          hasContent = true;
        }
      };
      add("left", this.map.left.model);
      add("right", this.map.right.model);
      add("top", this.map.top.model);
      add("bottom", this.map.bottom.model);
      const flags = {
        ...(this.diagonalUp === undefined ? {} : { up: this.diagonalUp }),
        ...(this.diagonalDown === undefined ? {} : { down: this.diagonalDown })
      };
      if (this.differential) {
        // A diagonal is drawn by the flags, so in a differential format a `<diagonal/>` with no line states nothing
        // and the flags state something without it: Excel saves `<border><diagonal/></border>` as an empty format,
        // and `<border diagonalUp="0"><diagonal/></border>` as `<border diagonalUp="0"/>`.
        const edge =
          this.map.diagonal.model?.style === undefined ? undefined : this.map.diagonal.model;
        add("diagonal", edge ?? (Object.keys(flags).length > 0 ? {} : undefined), flags);
      } else {
        add("diagonal", this.map.diagonal.model, flags);
      }
      add("vertical", this.map.vertical.model);
      add("horizontal", this.map.horizontal.model);
      this.model = hasContent ? model : undefined;
    }
    return false;
  }
}

export { BorderXform };
