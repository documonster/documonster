import { packZipSync } from "@archive/zip-one-shot";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** The default palette with entry 44 (`99CCFF`) replaced by `00B050`. */
const PALETTE =
  `000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF
800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF
000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 00B050 FF99CC CC99FF FFCC99
3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333`
    .split(/\s+/)
    .map(rgb => `<rgbColor rgb="FF${rgb}"/>`)
    .join("");

/** A1:A6's fills, each stored a different way. */
const FILLS = [
  '<fgColor rgb="FF92D050"/>',
  '<fgColor indexed="43"/>',
  '<fgColor theme="9" tint="0.3999755851924192"/>',
  '<fgColor theme="8" tint="0.5999938962981048"/>',
  '<fgColor theme="5" tint="-0.249977111117893"/>',
  '<fgColor indexed="44"/>'
];

/** What Excel shows A1:A6 as (Excel for Mac 16.115.3, `color of interior object`; issue #285). */
export const PALETTE_THEME_SHOWN = ["92D050", "FFFF99", "8ED973", "E49EDD", "BE5014", "00B050"];

const SOLID = `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`;
/** Excel's current (2023) "Office" theme: accent1 `156082`, not the 2013 theme's `4472C4`. */
const THEME = `<a:theme xmlns:a="${A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="0E2841"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2><a:accent1><a:srgbClr val="156082"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2><a:accent3><a:srgbClr val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4><a:accent5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accent6><a:hlink><a:srgbClr val="467886"/></a:hlink><a:folHlink><a:srgbClr val="96607D"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Aptos Narrow"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${SOLID}${SOLID}${SOLID}</a:fillStyleLst><a:lnStyleLst>${`<a:ln w="12700">${SOLID}</a:ln>`.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${SOLID}${SOLID}${SOLID}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

/**
 * The workbook of issue #285: solid fills in A1:A6 of `Sheet1` — an RGB, two palette indexes and three theme colours
 * with tints — under the 2023 Office theme and a palette whose entry 44 is `00B050`. A1:A6 show
 * {@link PALETTE_THEME_SHOWN}; the palette also has two recently used colours.
 */
export function paletteThemeWorkbook(): Uint8Array {
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="${CT}.theme+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="${REL}/theme" Target="theme/theme1.xml"/></Relationships>`,
    "xl/theme/theme1.xml": THEME,
    "xl/styles.xml": `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Aptos Narrow"/></font></fonts><fills count="${2 + FILLS.length}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${FILLS.map(fg => `<fill><patternFill patternType="solid">${fg}<bgColor indexed="64"/></patternFill></fill>`).join("")}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${1 + FILLS.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${FILLS.map((_, i) => `<xf numFmtId="0" fontId="0" fillId="${2 + i}" borderId="0" xfId="0" applyFill="1"/>`).join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><colors><indexedColors>${PALETTE}</indexedColors><mruColors><color rgb="FF00B050"/><color theme="4" tint="0.5999938962981048"/></mruColors></colors></styleSheet>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><dimension ref="A1:A6"/><sheetData>${FILLS.map((_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i + 1}"><v>${i + 1}</v></c></row>`).join("")}</sheetData></worksheet>`
  };
  return packZipSync(new Map(Object.entries(parts)));
}
