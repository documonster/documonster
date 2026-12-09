import type { Font } from "@excel/types";
import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { TextXform } from "@excel/xlsx/xform/strings/text-xform";
import { FontXform } from "@excel/xlsx/xform/style/font-xform";
import type { ParseOpenTag, XmlSink } from "@xml/types";

// <r>
//   <rPr>
//     <sz val="11"/>
//     <color theme="1" tint="5"/>
//     <rFont val="Calibri"/>
//     <family val="2"/>
//     <scheme val="minor"/>
//   </rPr>
//   <t xml:space="preserve"> is </t>
// </r>

interface RichTextModel {
  font?: Partial<Font>;
  text: string;
}

class RichTextXform extends BaseXform<RichTextModel> {
  declare private _textXform?: TextXform;
  declare private _fontXform?: FontXform;
  declare public parser?: BaseXform;

  constructor(model?: RichTextModel) {
    super();

    this.model = model;
  }

  get tag(): string {
    return "r";
  }

  get textXform(): TextXform {
    return this._textXform || (this._textXform = new TextXform());
  }

  get fontXform(): FontXform {
    return this._fontXform || (this._fontXform = new FontXform(RichTextXform.FONT_OPTIONS));
  }

  render(xmlStream: XmlSink, model?: RichTextModel): void {
    const renderModel = model || this.model;

    xmlStream.openNode("r");
    if (renderModel!.font) {
      this.fontXform.render(xmlStream, renderModel!.font);
    }
    this.textXform.render(xmlStream, renderModel!.text);
    xmlStream.closeNode();
  }

  parseOpen(node: ParseOpenTag): boolean {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case "r":
        // Built incrementally: <t> sets text, <rPr> sets font.
        this.model = {} as RichTextModel;
        return true;
      case "t":
        this.parser = this.textXform;
        this.parser.parseOpen(node);
        return true;
      case "rPr":
        this.parser = this.fontXform;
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
    switch (name) {
      case "r":
        return false;
      case "t":
        // `TextXform` decodes the run's `_xHHHH_` escapes when it closes.
        this.parser!.parseClose(name);
        this.model!.text = this.parser!.model as string;
        this.parser = undefined;
        return true;
      case "rPr":
        this.model!.font = this.parser!.model as Partial<Font>;
        this.parser = undefined;
        return true;
      default:
        if (this.parser) {
          this.parser.parseClose(name);
        }
        return true;
    }
  }

  static FONT_OPTIONS = {
    tagName: "rPr",
    fontNameTag: "rFont"
  };
}

export { RichTextXform };
