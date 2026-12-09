/**
 * What a workbook's XLSX means, for the attribute sweep (`@test/ooxml-attribute-sweep`): its parts canonicalised by
 * the schemas, with the style indices replaced by what they index (see {@link canonicalPackage}).
 */
import { canonicalXml } from "@test/ooxml-attribute-sweep";

/**
 * The elements of a differential format whose attributes are instructions rather than values with defaults — see
 * `ProbeOptions.noDefaults`. Excel says which by saving (`style-inheritance.node.test.ts`, "a differential format's
 * defaults"): it reads `<alignment/>` and `vertical="bottom"`, `<protection/>` and `locked="1"`, `<border/>` and
 * `diagonalUp="0"`, `<patternFill/>` and `patternType="none"` as different formats, and a font's `val`s, a colour's
 * `tint` and an edge's `style` at their defaults as the same one.
 */
export function isDifferentialFormat(path: string): boolean {
  return /\/dxfs\/dxf\/(?:alignment|protection|border|fill\/patternFill)$/.test(path);
}

/** A short name for `text` that two runs agree on whatever order they meet it in. */
function digest(text: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, "0");
}

function membersOf(xml: string, container: string, member: string): string[] {
  const block = new RegExp(`<${container}\\b[^>]*?(?:/>|>([\\s\\S]*?)</${container}>)`).exec(
    xml
  )?.[1];
  if (block === undefined) {
    return [];
  }
  return [
    ...block.matchAll(new RegExp(`<${member}\\b[^>]*?(?:/>|>[\\s\\S]*?</${member}>)`, "g"))
  ].map(m => m[0]);
}

const STYLE_TABLES = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "dxfs"];

/**
 * A package this library wrote, every part canonicalised (see {@link canonicalXml}), with each style index replaced
 * by what it indexes: a cell's `s`, a row's `s`, a column's `style` and every `…DxfId` name the format itself, as do
 * an `<xf>`'s own font, fill, border, number format and parent style. Two saves that give their cells the same
 * formats in a different order, or under two equal records, then agree; and a cell with no `s` reads as one with
 * format 0, as the schema says. The style tables themselves are left out of `styles.xml`: everything in them that is
 * used is compared where it is used.
 */
export function canonicalPackage(parts: ReadonlyMap<string, string>): Map<string, string> {
  const canonical = new Map(
    [...parts].map(([path, xml]) => [path, canonicalXml(xml, { noDefaults: isDifferentialFormat })])
  );
  const styles = canonical.get("xl/styles.xml") ?? "";
  const numFmts = new Map(
    membersOf(styles, "numFmts", "numFmt").map(m => [
      /numFmtId="(\d+)"/.exec(m)?.[1] ?? "",
      /formatCode="([^"]*)"/.exec(m)?.[1] ?? ""
    ])
  );
  const facet = (table: string, member: string) => membersOf(styles, table, member);
  const fonts = facet("fonts", "font");
  const fills = facet("fills", "fill");
  const borders = facet("borders", "border");
  const resolveXf = (xf: string, parents: readonly string[]) =>
    xf.replace(
      / (numFmtId|fontId|fillId|borderId|xfId)="(\d+)"/g,
      (_m, name: string, index: string) => {
        const i = Number(index);
        const target =
          name === "numFmtId"
            ? `numFmt ${numFmts.get(index) ?? index}`
            : name === "fontId"
              ? fonts[i]
              : name === "fillId"
                ? fills[i]
                : name === "borderId"
                  ? borders[i]
                  : parents[i];
        return ` ${name}="${digest(target ?? `missing ${index}`)}"`;
      }
    );
  const styleXfs = facet("cellStyleXfs", "xf").map(xf => resolveXf(xf, []));
  const cellXfs = facet("cellXfs", "xf").map(xf => resolveXf(xf, styleXfs));
  const dxfs = facet("dxfs", "dxf");
  const cellFormat = (index: string) => digest(cellXfs[Number(index)] ?? `missing ${index}`);

  const out = new Map<string, string>();
  for (const [path, xml] of canonical) {
    let text = xml.replace(
      /( [a-zA-Z]*[dD]xfId)="(\d+)"/g,
      (_m, name: string, index: string) =>
        `${name}="${digest(dxfs[Number(index)] ?? `missing ${index}`)}"`
    );
    if (path === "xl/styles.xml") {
      for (const table of STYLE_TABLES) {
        text = text.replace(new RegExp(`<${table}\\b[^>]*?(?:/>|>[\\s\\S]*?</${table}>)`), "");
      }
      text = text.replace(
        / xfId="(\d+)"/g,
        (_m, index: string) => ` xfId="${digest(styleXfs[Number(index)] ?? "")}"`
      );
    } else if (path.startsWith("xl/worksheets/")) {
      text = text.replace(
        /<(c|row|col)\b([^>]*?)(\/?)>/g,
        (_m, name: string, attributes: string, close: string) => {
          const key = name === "col" ? "style" : "s";
          let found = false;
          let rest = attributes.replace(new RegExp(` ${key}="(\\d+)"`), (_a, index: string) => {
            found = true;
            return ` ${key}="${cellFormat(index)}"`;
          });
          // A cell or column with no format has format 0; a row's applies only with `customFormat`, so it stays absent.
          if (!found && name !== "row") {
            rest += ` ${key}="${cellFormat("0")}"`;
          }
          return `<${name}${rest}${close}>`;
        }
      );
    }
    out.set(path, text);
  }
  return out;
}
