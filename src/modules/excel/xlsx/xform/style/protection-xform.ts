import { BaseXform } from "@excel/xlsx/xform/base-xform";
import { parseXsdBoolean } from "@excel/xlsx/xform/xsd-values";
import type { ParseOpenTag, XmlSink } from "@xml/types";

const validation = {
  boolean(value: boolean | undefined, dflt: boolean): boolean {
    if (value === undefined) {
      return dflt;
    }
    return value;
  }
};

interface ProtectionModel {
  locked?: boolean;
  hidden?: boolean;
}

// Protection encapsulates translation from style.protection model to/from xlsx
class ProtectionXform extends BaseXform {
  /**
   * Whether this is the protection of a differential format (`<dxf>`), which states only what it changes: an
   * attribute it spells out is kept as stated, even at the schema's default, and one it leaves out is not invented.
   * Excel gives no reading to hold it to — a conditional format does not apply protection, and Excel saves every
   * spelling of it as `<protection locked="1"/>` or as nothing (`style-inheritance.node.test.ts`) — so what the file
   * says is what is kept. A cell's format applies every attribute, so there the defaults hold.
   */
  declare private differential: boolean;

  constructor(differential = false) {
    super();
    this.differential = differential;
  }

  get tag(): string {
    return "protection";
  }

  render(xmlStream: XmlSink, model: ProtectionModel): void {
    if (this.differential) {
      const attrs: Record<string, string> = {};
      if (model.locked !== undefined) {
        attrs.locked = model.locked ? "1" : "0";
      }
      if (model.hidden !== undefined) {
        attrs.hidden = model.hidden ? "1" : "0";
      }
      xmlStream.leafNode("protection", attrs);
      return;
    }
    const attrs: Record<string, string> = {};
    const locked = validation.boolean(model.locked, true) ? undefined : "0";
    const hidden = validation.boolean(model.hidden, false) ? "1" : undefined;
    if (locked !== undefined) {
      attrs.locked = locked;
    }
    if (hidden !== undefined) {
      attrs.hidden = hidden;
    }

    if (Object.keys(attrs).length > 0) {
      xmlStream.leafNode("protection", attrs);
    }
  }

  parseOpen(node: ParseOpenTag): void {
    if (this.differential) {
      const locked = parseXsdBoolean(node.attributes.locked);
      const hidden = parseXsdBoolean(node.attributes.hidden);
      this.model =
        locked === undefined && hidden === undefined
          ? undefined
          : {
              ...(locked === undefined ? {} : { locked }),
              ...(hidden === undefined ? {} : { hidden })
            };
      return;
    }
    const model: ProtectionModel = {
      locked: parseXsdBoolean(node.attributes.locked) ?? true,
      hidden: parseXsdBoolean(node.attributes.hidden) ?? false
    };

    // only want to record models that differ from defaults
    const isSignificant = !model.locked || model.hidden;

    this.model = isSignificant ? model : null;
  }

  parseText(): void {}

  parseClose(): boolean {
    return false;
  }
}

export { ProtectionXform };
