import type { Color } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { ColorXform } from "@excel/xlsx/xform/style/color-xform";
import { parseXsdFloat } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

interface StopModel {
  position: number;
  color: Partial<Color>;
}

interface PatternFillModel {
  type: "pattern";
  /** Absent only in a differential format, where it means "leave the pattern alone" — see `differential`. */
  pattern?: string;
  fgColor?: Partial<Color>;
  bgColor?: Partial<Color>;
}

interface GradientFillModel {
  type: "gradient";
  gradient: "angle" | "path";
  degree?: number;
  center?: {
    left: number;
    top: number;
    right?: number;
    bottom?: number;
  };
  stops: StopModel[];
}

type FillModel = PatternFillModel | GradientFillModel;

class StopXform extends BaseXform {
  declare public map: { color: ColorXform };
  declare public parser?: BaseXform;

  constructor() {
    super();

    this.map = {
      color: new ColorXform()
    };
  }

  get tag(): string {
    return "stop";
  }

  render(xmlStream: XmlSink, model: StopModel): void {
    xmlStream.openNode("stop");
    xmlStream.addAttribute("position", model.position);
    this.map.color.render(xmlStream, model.color);
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case "stop":
        this.model = {
          position: parseFloat(node.attributes.position)
        };
        return true;
      case "color":
        this.parser = this.map.color;
        this.parser.parseOpen(node);
        return true;
      default:
        return false;
    }
  }

  parseText(): void {}

  parseClose(name: string): boolean {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.model.color = this.parser.model;
        this.parser = undefined;
      }
      return true;
    }
    return false;
  }
}

class PatternFillXform extends BaseXform {
  declare public map: { fgColor: ColorXform; bgColor: ColorXform };
  declare public parser?: BaseXform;
  /**
   * Whether this is the fill of a differential format (`<dxf>`).
   *
   * There an absent `patternType` does not mean `none`. It means the format does not change the pattern, and
   * Excel paints `bgColor` solid — which is exactly how it writes every preset conditional-format fill:
   * `<patternFill><bgColor rgb="FFFFC7CE"/></patternFill>`. Reading that as `none` and writing it back as
   * `patternType="none"` said "remove the fill", and the highlight disappeared from every rule on re-save
   * (confirmed against LibreOffice, which draws the first and not the second).
   */
  declare private differential: boolean;

  constructor(differential = false) {
    super();

    this.differential = differential;
    this.map = {
      fgColor: new ColorXform("fgColor"),
      bgColor: new ColorXform("bgColor")
    };
  }

  get name(): string {
    return "pattern";
  }

  get tag(): string {
    return "patternFill";
  }

  render(xmlStream: XmlSink, model: PatternFillModel): void {
    xmlStream.openNode("patternFill");
    // ECMA-376 makes `patternType` optional and defaults it to "none" when
    // omitted (Excel itself writes a bare `<patternFill/>` for "no fill").
    // A missing attribute must therefore serialize as "none", never as the
    // literal string "undefined" — the latter is not a valid ST_PatternType
    // enum value and makes strict OOXML readers (openpyxl, Excel's own
    // validator) reject the entire stylesheet.
    if (model.pattern !== undefined || !this.differential) {
      xmlStream.addAttribute("patternType", model.pattern ?? "none");
    }
    if (model.fgColor) {
      this.map.fgColor.render(xmlStream, model.fgColor);
    }
    if (model.bgColor) {
      this.map.bgColor.render(xmlStream, model.bgColor);
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case "patternFill":
        this.model =
          node.attributes.patternType === undefined && this.differential
            ? { type: "pattern" }
            : {
                type: "pattern",
                // `patternType` is optional per ECMA-376; in a cell fill an absent attribute
                // means "none" rather than an undefined pattern.
                pattern: node.attributes.patternType ?? "none"
              };
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
          return true;
        }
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
        if (this.parser.model) {
          this.model[name] = this.parser.model;
        }
        this.parser = undefined;
      }
      return true;
    }
    return false;
  }
}

class GradientFillXform extends BaseXform {
  declare public map: { stop: StopXform };
  declare public parser?: BaseXform;

  constructor() {
    super();

    this.map = {
      stop: new StopXform()
    };
  }

  get name(): string {
    return "gradient";
  }

  get tag(): string {
    return "gradientFill";
  }

  render(xmlStream: XmlSink, model: GradientFillModel): void {
    xmlStream.openNode("gradientFill");
    switch (model.gradient) {
      case "angle":
        xmlStream.addAttribute("degree", model.degree ?? 0);
        break;
      case "path":
        xmlStream.addAttribute("type", "path");
        if (model.center!.left) {
          xmlStream.addAttribute("left", model.center!.left);
          if (model.center!.right === undefined) {
            xmlStream.addAttribute("right", model.center!.left);
          }
        }
        if (model.center!.right) {
          xmlStream.addAttribute("right", model.center!.right);
        }
        if (model.center!.top) {
          xmlStream.addAttribute("top", model.center!.top);
          if (model.center!.bottom === undefined) {
            xmlStream.addAttribute("bottom", model.center!.top);
          }
        }
        if (model.center!.bottom) {
          xmlStream.addAttribute("bottom", model.center!.bottom);
        }
        break;

      default:
        break;
    }

    const stopXform = this.map.stop;
    model.stops.forEach(stopModel => {
      stopXform.render(xmlStream, stopModel);
    });

    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case "gradientFill": {
        // Built incrementally from attributes; starts with just `stops`.
        const model = (this.model = { stops: [] } as Partial<GradientFillModel> & {
          stops: StopModel[];
        });
        // `type` decides the kind, and defaults to `linear`; a linear gradient's `degree` (`xsd:double`) defaults to 0.
        const type = node.attributes.type ?? "linear";
        if (type === "linear") {
          model.gradient = "angle";
          model.degree = parseXsdFloat(node.attributes.degree) ?? 0;
        } else if (type === "path") {
          model.gradient = "path";
          model.center = {
            left: node.attributes.left ? parseFloat(node.attributes.left) : 0,
            top: node.attributes.top ? parseFloat(node.attributes.top) : 0
          };
          if (node.attributes.right !== node.attributes.left) {
            model.center.right = node.attributes.right ? parseFloat(node.attributes.right) : 0;
          }
          if (node.attributes.bottom !== node.attributes.top) {
            model.center.bottom = node.attributes.bottom ? parseFloat(node.attributes.bottom) : 0;
          }
        }
        return true;
      }

      case "stop":
        this.parser = this.map.stop;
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
        this.model.stops.push(this.parser.model);
        this.parser = undefined;
      }
      return true;
    }
    return false;
  }
}

// Fill encapsulates translation from fill model to/from xlsx
class FillXform extends BaseXform {
  declare public map: { patternFill: PatternFillXform; gradientFill: GradientFillXform };
  declare public parser?: PatternFillXform | GradientFillXform;
  declare private differential: boolean;

  /** @param differential - The fill of a `<dxf>`; see `PatternFillXform`. */
  constructor(differential = false) {
    super();

    this.differential = differential;
    this.map = {
      patternFill: new PatternFillXform(differential),
      gradientFill: new GradientFillXform()
    };
  }

  get tag(): string {
    return "fill";
  }

  render(xmlStream: XmlSink, model: FillModel): void {
    if (model.type !== "pattern" && model.type !== "gradient") {
      return;
    }
    xmlStream.openNode("fill");
    if (model.type === "pattern") {
      this.map.patternFill.render(xmlStream, model);
    } else {
      this.map.gradientFill.render(xmlStream, model);
    }
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case "fill":
        this.model = {};
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
          return true;
        }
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
        this.model = this.parser.model;
        // The active child fill xform exposes a `name` (pattern/gradient) used
        // as the model's fill type discriminator.
        (this.model as { type?: string }).type = this.parser.name;
        // A differential format's `<patternFill/>` that states neither a pattern nor a colour changes nothing:
        // Excel saves it as an empty format.
        if (
          this.differential &&
          Object.keys(this.model as object).length === 1 &&
          this.parser.name === "pattern"
        ) {
          this.model = undefined;
        }
        this.parser = undefined;
      }
      return true;
    }
    return false;
  }

  validStyle(value: string): boolean {
    return FillXform.validPatternValues[value];
  }

  static validPatternValues: { [key: string]: boolean } = [
    "none",
    "solid",
    "darkVertical",
    "darkGray",
    "mediumGray",
    "lightGray",
    "gray125",
    "gray0625",
    "darkHorizontal",
    "darkVertical",
    "darkDown",
    "darkUp",
    "darkGrid",
    "darkTrellis",
    "lightHorizontal",
    "lightVertical",
    "lightDown",
    "lightUp",
    "lightGrid",
    "lightTrellis",
    "lightGrid"
  ].reduce((p: { [key: string]: boolean }, v: string) => {
    p[v] = true;
    return p;
  }, {});

  static StopXform = StopXform;
  static PatternFillXform = PatternFillXform;
  static GradientFillXform = GradientFillXform;
}

export { FillXform };
