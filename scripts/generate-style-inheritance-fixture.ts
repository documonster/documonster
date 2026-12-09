/**
 * Regenerate the style-inheritance fixtures under `src/modules/excel/__tests__/data/style-inheritance/`: a workbook
 * written by hand to hold every way a format can take a facet from its cell style, row or column, and what Excel —
 * the real one, driven over AppleScript — shows for each cell of it, and saves it as.
 *
 * Run: `node --import @oxc-node/core/register scripts/generate-style-inheritance-fixture.ts` (macOS, with Microsoft
 * Excel installed and no workbook open in it; it asks for the Automation permission once). `--source-only` writes
 * `source.xlsx` alone. `--regions=en_US,en_GB,…` also measures the `Formats` sheet in each of those regions
 * (`excel-shows-regions.json`), restarting Excel for each.
 *
 * **Why Excel and not a reading of the specification.** Which facet a cell shows is decided by rules the schema
 * leaves to the application — whether `applyNumberFormat="0"` on a cell format lets its cell style's number format
 * through, whether a row's `s` counts without `customFormat` — and each of this library's readers had its own answer:
 * #280 was the XLSX reader taking a cell style's number format where the XLSB reader, reading the same workbook as
 * Excel saved it, did not. Comparing the readers with each other finds where they disagree; it cannot say which is
 * right. Excel can, so it is asked: what it shows is written to `excel-shows.json`, and the same workbook as Excel
 * saves it in each of its formats (`excel.xlsx`, `excel.xlsb`, `excel.xls`) is what the three readers are held to
 * (`style-inheritance.node.test.ts`).
 *
 * **The matrix.** Sheet `Cells` has one row per combination, its cell in column A and a description in column B:
 * for each facet — number format, font, fill, border, alignment, protection — the cell style it is based on (Normal,
 * or a style that sets only that facet, with the style's own `apply…` absent, `0` or `1`), what the cell format holds
 * of the facet itself (the default, the style's value, or another), and the cell format's `apply…` (absent, `0`,
 * `1`). Sheet `Rows` has rows and a column with formats of their own, with `customFormat` absent, `0`, `1` and
 * `true`, and cells in them that are absent, present with no `s`, `s="0"`, or of a format of their own.
 *
 * **It does not touch a workbook of yours.** It works in a directory of its own inside Excel's sandbox container
 * (so that opening and saving there raises no file-access prompt), opens the file by its full path through Launch
 * Services, and closes only the workbooks it opened, unsaved.
 */
import { execFileSync } from "node:child_process";
import { copyFileSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import process from "node:process";

import { zip } from "../src/modules/archive/create-archive.ts";
import { extractAll } from "../src/modules/archive/unzip/extract.ts";
import { Workbook } from "../src/modules/excel/index.ts";
import { decodeCell, decodeRange } from "../src/modules/excel/utils/address.ts";
import { close, osascript, saveAs, waitForWorkbook } from "./lib/excel-mac.ts";

const OUT = join(import.meta.dirname, "../src/modules/excel/__tests__/data/style-inheritance");
const SANDBOX = join(
  homedir(),
  "Library/Containers/com.microsoft.Excel/Data/documonster-style-inheritance"
);

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

type Facet = "numFmt" | "font" | "fill" | "border" | "alignment" | "protection";
type Flag = undefined | "0" | "1";

const FACETS: readonly Facet[] = ["numFmt", "font", "fill", "border", "alignment", "protection"];
const FLAGS: readonly Flag[] = [undefined, "0", "1"];

const APPLY: Record<Facet, string> = {
  numFmt: "applyNumberFormat",
  font: "applyFont",
  fill: "applyFill",
  border: "applyBorder",
  alignment: "applyAlignment",
  protection: "applyProtection"
};

/** The table index each facet is held at, and the child element it is written as, for "the default", "the style's", "another". */
interface FacetValue {
  readonly id?: number;
  readonly child?: string;
}
const VALUES: Record<Facet, Record<"default" | "style" | "other", FacetValue>> = {
  numFmt: { default: { id: 0 }, style: { id: 164 }, other: { id: 165 } },
  font: { default: { id: 0 }, style: { id: 1 }, other: { id: 2 } },
  fill: { default: { id: 0 }, style: { id: 2 }, other: { id: 3 } },
  border: { default: { id: 0 }, style: { id: 1 }, other: { id: 2 } },
  alignment: {
    default: {},
    style: { child: '<alignment horizontal="center"/>' },
    other: { child: '<alignment horizontal="right" vertical="top" wrapText="1" indent="1"/>' }
  },
  protection: {
    default: {},
    style: { child: '<protection locked="0"/>' },
    other: { child: '<protection locked="1" hidden="1"/>' }
  }
};
const ID_ATTRIBUTE: Partial<Record<Facet, string>> = {
  numFmt: "numFmtId",
  font: "fontId",
  fill: "fillId",
  border: "borderId"
};

function xf(
  facet: Facet | undefined,
  value: FacetValue,
  apply: Flag,
  xfId?: number,
  extra = ""
): string {
  const ids: Record<string, number> = { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 };
  if (facet && ID_ATTRIBUTE[facet] && value.id !== undefined) {
    ids[ID_ATTRIBUTE[facet]!] = value.id;
  }
  const attributes = Object.entries(ids).map(([name, id]) => ` ${name}="${id}"`);
  if (xfId !== undefined) {
    attributes.push(` xfId="${xfId}"`);
  }
  if (facet && apply !== undefined) {
    attributes.push(` ${APPLY[facet]}="${apply}"`);
  }
  const child = facet ? (value.child ?? "") : "";
  return `<xf${attributes.join("")}${extra}${child ? `>${child}</xf>` : "/>"}`;
}

function escapeXml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/**
 * Pairs of differential formats (`<dxf>`) that spell one thing two ways — an attribute left to its schema default
 * and spelt out, a boolean written as `0` and as `false` — or that may not mean the same thing at all. Each goes in
 * a conditional format of its own, and Excel says which mean the same: it saves two rules whose formats it reads as
 * one under one `<dxf>` and one range. A cell style's format applies every attribute; a differential format applies
 * only what it states, so whether "left out" means "the default" there is not the schema's to say.
 */
const DIFFERENTIAL_PAIRS: readonly (readonly [label: string, a: string, b: string])[] = [
  ["bold: no val, and val=1", "<font><b/></font>", '<font><b val="1"/></font>'],
  ["bold off: val=0, and val=false", '<font><b val="0"/></font>', '<font><b val="false"/></font>'],
  ["italic: no val, and val=true", "<font><i/></font>", '<font><i val="true"/></font>'],
  ["strike: no val, and val=1", "<font><strike/></font>", '<font><strike val="1"/></font>'],
  ["underline: no val, and val=single", "<font><u/></font>", '<font><u val="single"/></font>'],
  [
    "colour: no tint, and tint=0",
    '<font><color theme="4"/></font>',
    '<font><color theme="4" tint="0"/></font>'
  ],
  [
    "edge: no style, and style=none",
    "<border><left/></border>",
    '<border><left style="none"/></border>'
  ],
  [
    "edge: absent, and stated as none",
    '<border><right style="thin"/></border>',
    '<border><left style="none"/><right style="thin"/></border>'
  ],
  [
    "diagonal: no flags, and diagonalUp=0",
    "<border><diagonal/></border>",
    '<border diagonalUp="0"><diagonal/></border>'
  ],
  ["alignment: no vertical, and vertical=bottom", "<alignment/>", '<alignment vertical="bottom"/>'],
  [
    "fill: no pattern, and pattern none",
    "<fill><patternFill/></fill>",
    '<fill><patternFill patternType="none"/></fill>'
  ],
  ["protection: no locked, and locked=1", "<protection/>", '<protection locked="1"/>'],
  ["protection: no hidden, and hidden=0", "<protection/>", '<protection hidden="0"/>'],
  [
    "protection: hidden=1 alone, and with locked=1",
    '<protection hidden="1"/>',
    '<protection locked="1" hidden="1"/>'
  ],
  [
    "protection: locked=0 alone, and with hidden=0",
    '<protection locked="0"/>',
    '<protection locked="0" hidden="0"/>'
  ],
  [
    "gradient: no type or degree, and linear at 0",
    '<fill><gradientFill><stop position="0"><color theme="0"/></stop><stop position="1"><color theme="4"/></stop></gradientFill></fill>',
    '<fill><gradientFill type="linear" degree="0"><stop position="0"><color theme="0"/></stop><stop position="1"><color theme="4"/></stop></gradientFill></fill>'
  ],
  [
    "inner edge: absent, and stated with no line",
    "<border/>",
    "<border><vertical/><horizontal/></border>"
  ],
  [
    "alignment: every field, spelt two ways",
    '<alignment horizontal="center" vertical="top" wrapText="1" textRotation="45" shrinkToFit="0" readingOrder="2"/>',
    '<alignment horizontal="center" vertical="top" wrapText="true" textRotation="45" shrinkToFit="false" readingOrder="2"/>'
  ],
  [
    "indent: relative 2, and absolute 1",
    '<alignment relativeIndent="2"/>',
    '<alignment indent="1"/>'
  ],
  [
    "diagonal: a line, flags spelt two ways",
    '<border diagonalDown="1"><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border>',
    '<border diagonalDown="true"><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border>'
  ]
];

/**
 * The colour of every kind a fill or a font can name: an RGB, a palette index, each theme slot (whose numbering in
 * SpreadsheetML swaps the light and dark pairs), and theme slots with a tint. Excel says the RGB it shows for each.
 */
const COLORS: readonly (readonly [label: string, color: string])[] = [
  ["rgb 92D050", 'rgb="FF92D050"'],
  ["indexed 10", 'indexed="10"'],
  ["indexed 43", 'indexed="43"'],
  ...Array.from({ length: 10 }, (_, i): readonly [string, string] => [
    `theme ${i}`,
    `theme="${i}"`
  ]),
  ["theme 4, tint 0.4", 'theme="4" tint="0.3999755851924192"'],
  ["theme 5, tint -0.25", 'theme="5" tint="-0.249977111117893"'],
  ["theme 9, tint 0.8", 'theme="9" tint="0.79998168889431442"']
];

/** The Office 2013–2022 theme's colours, written into the workbook so what its theme slots show is fixed. */
const THEME_COLORS = {
  dk1: '<a:sysClr val="windowText" lastClr="000000"/>',
  lt1: '<a:sysClr val="window" lastClr="FFFFFF"/>',
  dk2: '<a:srgbClr val="44546A"/>',
  lt2: '<a:srgbClr val="E7E6E6"/>',
  accent1: '<a:srgbClr val="4472C4"/>',
  accent2: '<a:srgbClr val="ED7D31"/>',
  accent3: '<a:srgbClr val="A5A5A5"/>',
  accent4: '<a:srgbClr val="FFC000"/>',
  accent5: '<a:srgbClr val="5B9BD5"/>',
  accent6: '<a:srgbClr val="70AD47"/>',
  hlink: '<a:srgbClr val="0563C1"/>',
  folHlink: '<a:srgbClr val="954F72"/>'
};

function themeXml(): string {
  const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const colors = Object.entries(THEME_COLORS)
    .map(([slot, color]) => `<a:${slot}>${color}</a:${slot}>`)
    .join("");
  return (
    `<a:theme xmlns:a="${a}" name="Office Theme"><a:themeElements><a:clrScheme name="Office">${colors}</a:clrScheme>` +
    `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="Office"><a:fillStyleLst>${solid}${solid}${solid}</a:fillStyleLst>` +
    `<a:lnStyleLst>${`<a:ln w="6350">${solid}</a:ln>`.repeat(3)}</a:lnStyleLst>` +
    `<a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${solid}${solid}${solid}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`
  );
}

interface Built {
  readonly bytes: Promise<Uint8Array>;
  /** Every address Excel is asked about, `Sheet!A1`. */
  readonly addresses: readonly string[];
}

function build(): Built {
  // Cell styles: Normal, then one per facet and per value of the style's own `apply…`.
  const styleXfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'];
  const cellStyles = ['<cellStyle name="Normal" xfId="0" builtinId="0"/>'];
  const styleIndex = new Map<string, number>();
  for (const facet of FACETS) {
    for (const flag of FLAGS) {
      const name = `${facet} style, apply ${flag ?? "absent"}`;
      styleIndex.set(`${facet} ${flag}`, styleXfs.length);
      cellStyles.push(`<cellStyle name="${name}" xfId="${styleXfs.length}"/>`);
      styleXfs.push(xf(facet, VALUES[facet].style, flag));
    }
  }

  // And one that sets every facet, with no `apply…` at all, as Excel's own built-in styles are written.
  const allFacets = styleXfs.length;
  cellStyles.push(`<cellStyle name="every facet" xfId="${allFacets}"/>`);
  styleXfs.push(
    '<xf numFmtId="164" fontId="1" fillId="2" borderId="1"><alignment horizontal="center"/><protection locked="0"/></xf>'
  );

  const cellXfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const rows: string[] = [];
  const addresses: string[] = [];
  const label = (r: number, text: string, column = "B") =>
    `<c r="${column}${r}" t="inlineStr"><is><t>${escapeXml(text)}</t></is></c>`;
  for (const facet of FACETS) {
    for (const style of ["Normal", ...FLAGS.map(flag => `${flag}`), "all"]) {
      for (const own of ["default", "style", "other"] as const) {
        for (const apply of FLAGS) {
          const xfId =
            style === "Normal"
              ? 0
              : style === "all"
                ? allFacets
                : styleIndex.get(`${facet} ${style}`)!;
          const s = cellXfs.length;
          cellXfs.push(xf(facet, VALUES[facet][own], apply, xfId));
          const r = rows.length + 1;
          const styleText =
            style === "Normal"
              ? "Normal"
              : style === "all"
                ? "a style setting every facet"
                : `its ${facet} style (apply ${style === "undefined" ? "absent" : style})`;
          rows.push(
            `<row r="${r}"><c r="A${r}" s="${s}"><v>0.5</v></c>${label(
              r,
              `${facet}: based on ${styleText}, own ${own}, apply ${apply ?? "absent"}`
            )}</row>`
          );
          addresses.push(`Cells!A${r}`);
        }
      }
    }
  }

  // Rows and a column with formats of their own. `R`: number format 165 and fill 3, applied; `F`: font 2, applied.
  const R = cellXfs.length;
  cellXfs.push(
    '<xf numFmtId="165" fontId="0" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>'
  );
  const F = cellXfs.length;
  cellXfs.push('<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>');
  const rowSheet: string[] = [];
  const rowCases: [string, string][] = [
    ["row s, customFormat absent", `s="${R}"`],
    ["row s, customFormat 0", `s="${R}" customFormat="0"`],
    ["row s, customFormat 1", `s="${R}" customFormat="1"`],
    ["row s, customFormat true", `s="${R}" customFormat="true"`],
    ["no row format", ""]
  ];
  rowCases.forEach(([text, attributes], i) => {
    const r = i + 1;
    // A: present, no s. B: s="0". C: absent. D: a format of its own. E: present and empty, no s.
    rowSheet.push(
      `<row r="${r}"${attributes ? ` ${attributes}` : ""}><c r="A${r}"><v>0.5</v></c><c r="B${r}" s="0"><v>0.5</v></c>` +
        `<c r="D${r}" s="${F}"><v>0.5</v></c><c r="E${r}"/>${label(r, text, "J")}</row>`
    );
    for (const column of ["A", "B", "C", "D", "E"]) {
      addresses.push(`Rows!${column}${r}`);
    }
  });
  // Column F has format R. Row 7: F present, no s. Row 8: F absent. Row 9: a row of format F (customFormat 1) over it.
  rowSheet.push(
    `<row r="7"><c r="F7"><v>0.5</v></c>${label(7, "column F has a format", "J")}</row>`
  );
  rowSheet.push(`<row r="8">${label(8, "F8 absent, under the column's format", "J")}</row>`);
  rowSheet.push(
    `<row r="9" s="${F}" customFormat="1">${label(9, "a row format over the column's: F9 and G9 absent", "J")}</row>`
  );
  addresses.push("Rows!F7", "Rows!F8", "Rows!F9", "Rows!G9");

  // Number formats: every built-in id Excel names by id alone, and custom codes of each kind, each over a positive,
  // a negative, a fraction and a date-time. What Excel shows of them is its text, which `Cell.getDisplayText` must give.
  const BUILT_IN = [
    0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 37, 38, 39,
    40, 41, 42, 43, 44, 45, 46, 47, 48, 49
  ];
  const CUSTOM = [
    "#,##0.00;[Red](#,##0.00)",
    "0.0%",
    "yyyy-mm-dd hh:mm:ss",
    "[h]:mm",
    '"USD" #,##0',
    "0.00E+00",
    "# ?/?",
    "#,##0.0,",
    "dddd, mmmm d, yyyy",
    '0;-0;"zero";@'
  ];
  const VALUE_SAMPLES = [1234.5678, -1234.5678, 0.25, 46286.75];
  const formatXf = new Map<string, number>();
  const numFmts = [
    '<numFmt numFmtId="164" formatCode="0.000"/>',
    '<numFmt numFmtId="165" formatCode="#,##0.0"/>'
  ];
  for (const id of BUILT_IN) {
    formatXf.set(`id ${id}`, cellXfs.length);
    cellXfs.push(
      `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
    );
  }
  CUSTOM.forEach((code, i) => {
    const id = 166 + i;
    numFmts.push(
      `<numFmt numFmtId="${id}" formatCode="${escapeXml(code).replace(/"/g, "&quot;")}"/>`
    );
    formatXf.set(code, cellXfs.length);
    cellXfs.push(
      `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
    );
  });
  const formatRows: string[] = [];
  [...formatXf].forEach(([name, xfIndex], i) => {
    const r = i + 1;
    const cells = VALUE_SAMPLES.map((value, k) => {
      const column = String.fromCharCode(65 + k);
      addresses.push(`Formats!${column}${r}`);
      return `<c r="${column}${r}" s="${xfIndex}"><v>${value}</v></c>`;
    }).join("");
    formatRows.push(`<row r="${r}">${cells}${label(r, name, "F")}</row>`);
  });

  // Each colour as a fill (column A) and as a font's colour (column B).
  const colorFills: string[] = [];
  const colorFonts: string[] = [];
  const colorRows: string[] = [];
  COLORS.forEach(([name, color], i) => {
    const r = i + 1;
    const fill = 4 + colorFills.length;
    colorFills.push(
      `<fill><patternFill patternType="solid"><fgColor ${color}/><bgColor indexed="64"/></patternFill></fill>`
    );
    const font = 3 + colorFonts.length;
    colorFonts.push(
      `<font><sz val="11"/><color ${color}/><name val="Calibri"/><family val="2"/></font>`
    );
    const fillXf = cellXfs.length;
    cellXfs.push(
      `<xf numFmtId="0" fontId="0" fillId="${fill}" borderId="0" xfId="0" applyFill="1"/>`
    );
    const fontXf = cellXfs.length;
    cellXfs.push(
      `<xf numFmtId="0" fontId="${font}" fillId="0" borderId="0" xfId="0" applyFont="1"/>`
    );
    colorRows.push(
      `<row r="${r}"><c r="A${r}" s="${fillXf}"><v>1</v></c><c r="B${r}" s="${fontXf}"><v>1</v></c>${label(r, name, "D")}</row>`
    );
    addresses.push(`Colors!A${r}`, `Colors!B${r}`);
  });

  // Each pair over a cell in a format of its own, so a format the rule leaves unstated has something to keep.
  const dxfs: string[] = [];
  const differentialRows: string[] = [];
  const conditionalFormats: string[] = [];
  DIFFERENTIAL_PAIRS.forEach(([name, a, b], i) => {
    const r = i + 1;
    const cells = [a, b]
      .map((dxf, k) => {
        const column = k === 0 ? "A" : "B";
        conditionalFormats.push(
          `<conditionalFormatting sqref="${column}${r}"><cfRule type="expression" dxfId="${dxfs.length}" priority="${dxfs.length + 1}"><formula>TRUE</formula></cfRule></conditionalFormatting>`
        );
        dxfs.push(`<dxf>${dxf}</dxf>`);
        return `<c r="${column}${r}" s="${F}"><v>1</v></c>`;
      })
      .join("");
    differentialRows.push(`<row r="${r}">${cells}${label(r, name, "D")}</row>`);
  });

  const styles =
    `<numFmts count="${numFmts.length}">${numFmts.join("")}</numFmts>` +
    `<fonts count="${3 + colorFonts.length}"><font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>` +
    `<font><b/><sz val="12"/><color rgb="FFFF0000"/><name val="Arial"/><family val="2"/></font>` +
    `<font><i/><strike/><u/><sz val="10"/><color rgb="FF0000FF"/><name val="Courier New"/><family val="3"/></font>` +
    `${colorFonts.join("")}</fonts>` +
    `<fills count="${4 + colorFills.length}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/><bgColor indexed="64"/></patternFill></fill>` +
    `${colorFills.join("")}</fills>` +
    `<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>` +
    `<border><left style="thin"><color rgb="FF000000"/></left><right/><top/><bottom/><diagonal/></border>` +
    `<border diagonalUp="1"><left/><right/><top/><bottom style="thick"><color rgb="FF0000FF"/></bottom>` +
    `<diagonal style="thin"><color rgb="FF00FF00"/></diagonal></border></borders>` +
    `<cellStyleXfs count="${styleXfs.length}">${styleXfs.join("")}</cellStyleXfs>` +
    `<cellXfs count="${cellXfs.length}">${cellXfs.join("")}</cellXfs>` +
    `<cellStyles count="${cellStyles.length}">${cellStyles.join("")}</cellStyles>` +
    `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>`;

  const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const files: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet4.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet5.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Cells" sheetId="1" r:id="rId1"/><sheet name="Rows" sheetId="2" r:id="rId2"/><sheet name="Formats" sheetId="3" r:id="rId4"/><sheet name="Differential" sheetId="4" r:id="rId5"/><sheet name="Colors" sheetId="5" r:id="rId6"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${REL}/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId5" Type="${REL}/worksheet" Target="worksheets/sheet4.xml"/><Relationship Id="rId6" Type="${REL}/worksheet" Target="worksheets/sheet5.xml"/><Relationship Id="rId7" Type="${REL}/theme" Target="theme/theme1.xml"/></Relationships>`,
    "xl/styles.xml": `<styleSheet xmlns="${MAIN}">${styles}</styleSheet>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}"><cols><col min="2" max="2" width="60" customWidth="1"/></cols><sheetData>${rows.join("")}</sheetData></worksheet>`,
    "xl/worksheets/sheet2.xml": `<worksheet xmlns="${MAIN}"><cols><col min="6" max="6" width="12" style="${R}" customWidth="1"/></cols><sheetData>${rowSheet.join("")}</sheetData></worksheet>`,
    // Wide enough that no value is shown as `####`.
    "xl/worksheets/sheet3.xml": `<worksheet xmlns="${MAIN}"><cols><col min="1" max="4" width="40" customWidth="1"/></cols><sheetData>${formatRows.join("")}</sheetData></worksheet>`,
    "xl/worksheets/sheet4.xml": `<worksheet xmlns="${MAIN}"><sheetData>${differentialRows.join("")}</sheetData>${conditionalFormats.join("")}</worksheet>`,
    "xl/worksheets/sheet5.xml": `<worksheet xmlns="${MAIN}"><sheetData>${colorRows.join("")}</sheetData></worksheet>`,
    "xl/theme/theme1.xml": themeXml()
  };
  const archive = zip();
  for (const [name, text] of Object.entries(files)) {
    archive.add(
      name,
      new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${text}`)
    );
  }
  return { bytes: archive.toBuffer(), addresses };
}

/** What Excel shows of one cell, in the order the AppleScript below reads it. */
const FIELDS = [
  "numFmt",
  "fontName",
  "fontSize",
  "bold",
  "italic",
  "fontColor",
  "fillColor",
  "pattern",
  "leftStyle",
  "leftWeight",
  "bottomStyle",
  "bottomWeight",
  "horizontal",
  "locked",
  "hidden",
  "underline",
  "strikethrough",
  "vertical",
  "wrap",
  "indent",
  "diagonalUpStyle",
  "text"
] as const;

function askExcel(
  name: string,
  addresses: readonly string[]
): Record<string, Record<string, string>> {
  const list = addresses.map(a => `"${a}"`).join(", ");
  const script = `
on rgbText(c)
  try
    return ((item 1 of c) as text) & "," & ((item 2 of c) as text) & "," & ((item 3 of c) as text)
  on error
    return "?"
  end try
end rgbText
on splitAddress(a)
  set AppleScript's text item delimiters to "!"
  set parts to text items of a
  set AppleScript's text item delimiters to ""
  return parts
end splitAddress
tell application "Microsoft Excel"
  set wb to missing value
  repeat 120 times
    try
      set wb to workbook "${name}"
      exit repeat
    end try
    delay 0.5
  end repeat
  if wb is missing value then error "Excel did not open ${name}"
  set out to ""
  repeat with a in {${list}}
    set parts to my splitAddress(contents of a)
    set r to range (item 2 of parts) of worksheet (item 1 of parts) of wb
    set f to font object of r
    set i to interior object of r
    set bl to get border r which border edge left
    set bb to get border r which border edge bottom
    set bd to get border r which border diagonal up
    set out to out & (contents of a) & "|" & (number format of r) & "|" & (name of f) & "|" & ((font size of f) as text) & "|" & ((bold of f) as text) & "|" & ((italic of f) as text) & "|" & my rgbText(color of f) & "|" & my rgbText(color of i) & "|" & ((pattern of i) as text) & "|" & ((line style of bl) as text) & "|" & ((weight of bl) as text) & "|" & ((line style of bb) as text) & "|" & ((weight of bb) as text) & "|" & ((horizontal alignment of r) as text) & "|" & ((locked of r) as text) & "|" & ((formula hidden of r) as text) & "|" & ((underline of f) as text) & "|" & ((strikethrough of f) as text) & "|" & ((vertical alignment of r) as text) & "|" & ((wrap text of r) as text) & "|" & ((indent level of r) as text) & "|" & ((line style of bd) as text) & "|" & (string value of r) & linefeed
  end repeat
  return out
end tell`;
  const shown: Record<string, Record<string, string>> = {};
  for (const line of osascript(script).split("\n")) {
    const [address, ...values] = line.split("|");
    if (values.length !== FIELDS.length) {
      throw new Error(`unexpected answer for ${address}: ${line}`);
    }
    shown[address!] = Object.fromEntries(FIELDS.map((field, k) => [field, values[k]!]));
  }
  return shown;
}

/**
 * For each of {@link DIFFERENTIAL_PAIRS}, whether Excel reads its two formats as one: the `<dxf>` Excel saved for each
 * of the pair's cells, compared as text. Excel normalises a format as it saves it, so two that mean one thing come back
 * spelt alike — usually as one rule over both cells.
 */
async function differentialVerdicts(
  xlsx: string
): Promise<{ label: string; a: string; b: string; same: boolean }[]> {
  const parts = await extractAll(new Uint8Array(readFileSync(xlsx)));
  const text = (path: string) => new TextDecoder().decode(parts.get(path)!.data);
  const workbook = text("xl/workbook.xml");
  const rels = text("xl/_rels/workbook.xml.rels");
  const id = /<sheet [^>]*name="Differential"[^>]*r:id="([^"]+)"/.exec(workbook)![1];
  const target =
    new RegExp(`<Relationship [^>]*Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ??
    new RegExp(`<Relationship [^>]*Target="([^"]+)"[^>]*Id="${id}"`).exec(rels)![1];
  const sheet = text(`xl/${target!.replace(/^\/?xl\//, "")}`);
  const dxfs = [
    ...(/<dxfs[^>]*>([\s\S]*?)<\/dxfs>/.exec(text("xl/styles.xml"))?.[1] ?? "").matchAll(
      /<dxf\/>|<dxf>[\s\S]*?<\/dxf>/g
    )
  ].map(m => m[0]);
  const formatOf = (cell: string): string => {
    const { r, c } = decodeCell(cell);
    for (const block of sheet.matchAll(
      /<conditionalFormatting sqref="([^"]+)">([\s\S]*?)<\/conditionalFormatting>/g
    )) {
      const covers = block[1]!.split(" ").some(ref => {
        const range = decodeRange(ref);
        return r >= range.s.r && r <= range.e.r && c >= range.s.c && c <= range.e.c;
      });
      const dxfId = /dxfId="(\d+)"/.exec(block[2]!)?.[1];
      if (covers && dxfId !== undefined) {
        return dxfs[Number(dxfId)] ?? "";
      }
    }
    return "";
  };
  return DIFFERENTIAL_PAIRS.map(([label, a, b], i) => ({
    label,
    a,
    b,
    same: formatOf(`A${i + 1}`) === formatOf(`B${i + 1}`)
  }));
}

/**
 * What Excel makes of this library's own writing: the source read here and written as XLSX, XLSB and XLS
 * (`written.*`), each opened in Excel, asked what every cell shows, and saved by Excel as XLSX
 * (`written-<format>.excel.xlsx`). The test holds what Excel shows of each to what it showed of the source, and the
 * formats it saved to what the source states — so a writer that Excel misreads fails even where this library's own
 * reader would agree with it.
 */
async function measureWritten(
  addresses: readonly string[]
): Promise<Record<string, Record<string, Record<string, string>>>> {
  const wb = await Workbook.read(new Uint8Array(readFileSync(join(OUT, "source.xlsx"))));
  const out: Record<string, Record<string, Record<string, string>>> = {};
  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    const file = `written.${format}`;
    const bytes = await Workbook.toBuffer(
      wb,
      format === "xlsx" ? {} : { format, unsupported: "ignore" }
    );
    writeFileSync(join(OUT, file), bytes);
    const name = `documonster-written.${format}`;
    const path = join(SANDBOX, name);
    writeFileSync(path, bytes);
    execFileSync("open", ["-a", "Microsoft Excel", path]);
    waitForWorkbook(name);
    let current = name;
    try {
      out[format] = askExcel(name, addresses);
      const saved = `written-${format}.excel.xlsx`;
      saveAs(name, join(SANDBOX, saved), "workbook normal file format");
      current = saved;
      copyFileSync(join(SANDBOX, saved), join(OUT, saved));
      process.stdout.write(`measured ${file}, wrote ${join(OUT, saved)}\n`);
    } finally {
      close(current);
    }
  }
  return out;
}

/** The interface language Excel is given for a region. */
const LANGUAGES: Readonly<Record<string, string>> = {
  en_US: "en-US",
  en_GB: "en-GB",
  en_AU: "en-AU",
  zh_CN: "zh-Hans",
  zh_TW: "zh-Hant",
  zh_HK: "zh-Hant-HK",
  ja_JP: "ja",
  ko_KR: "ko",
  th_TH: "th"
};

/**
 * What Excel shows of the `Formats` sheet in each region of `regions`, measured by giving Excel that region on its own
 * and the region's language (`defaults write com.microsoft.Excel AppleLocale`, `AppleLanguages`) and restarting it: a built-in short date and a few other forms
 * follow the region, and one machine has one. The settings are Excel's alone, and are removed afterwards.
 */
function measureRegions(
  regions: readonly string[],
  addresses: readonly string[]
): Record<string, Record<string, string>> {
  const formats = addresses.filter(a => a.startsWith("Formats!"));
  const read = (key: string): string | undefined => {
    try {
      return execFileSync("defaults", ["export", "com.microsoft.Excel", "-"], {
        encoding: "utf8",
        stdio: ["ignore", "pipe", "ignore"]
      }).includes(`<key>${key}</key>`)
        ? key
        : undefined;
    } catch {
      return undefined;
    }
  };
  // Neither setting is Excel's own unless someone set it; a run that finds one refuses rather than lose it.
  for (const key of ["AppleLocale", "AppleLanguages"]) {
    if (read(key) !== undefined) {
      throw new Error(
        `com.microsoft.Excel already has ${key} set; unset it before measuring regions`
      );
    }
  }
  const quit = () => {
    osascript(`tell application "Microsoft Excel" to quit`);
    execFileSync("sleep", ["4"]);
  };
  const out: Record<string, Record<string, string>> = {};
  try {
    for (const region of regions) {
      quit();
      execFileSync("defaults", ["write", "com.microsoft.Excel", "AppleLocale", "-string", region]);
      // With the interface in the region's language, as someone there runs it.
      execFileSync("defaults", [
        "write",
        "com.microsoft.Excel",
        "AppleLanguages",
        "-array",
        LANGUAGES[region] ?? "en"
      ]);
      mkdirSync(SANDBOX, { recursive: true });
      const name = `documonster-region-${region}.xlsx`;
      const path = join(SANDBOX, name);
      copyFileSync(join(OUT, "source.xlsx"), path);
      execFileSync("open", ["-a", "Microsoft Excel", path]);
      waitForWorkbook(name);
      try {
        const shown = askExcel(name, formats);
        out[region] = Object.fromEntries(Object.entries(shown).map(([a, v]) => [a, v.text!]));
        process.stdout.write(`measured ${region}\n`);
      } finally {
        close(name);
      }
    }
  } finally {
    quit();
    for (const key of ["AppleLocale", "AppleLanguages"]) {
      execFileSync("defaults", ["delete", "com.microsoft.Excel", key], { stdio: "ignore" });
    }
  }
  return out;
}

async function main(): Promise<void> {
  mkdirSync(OUT, { recursive: true });
  const { bytes, addresses } = build();
  writeFileSync(join(OUT, "source.xlsx"), await bytes);
  process.stdout.write(
    `wrote ${join(OUT, "source.xlsx")} (${addresses.length} cells to ask about)\n`
  );
  if (process.argv.includes("--source-only")) {
    return;
  }

  rmSync(SANDBOX, { recursive: true, force: true });
  mkdirSync(SANDBOX, { recursive: true });
  const name = "documonster-style-inheritance.xlsx";
  const source = join(SANDBOX, name);
  copyFileSync(join(OUT, "source.xlsx"), source);
  execFileSync("open", ["-a", "Microsoft Excel", source]);
  waitForWorkbook(name);
  try {
    const version = osascript(`tell application "Microsoft Excel" to get version`);
    // Excel for Mac shows a short date in the system region's form: the test displays in the same one.
    const region = execFileSync("defaults", ["read", "-g", "AppleLocale"], {
      encoding: "utf8"
    }).trim();
    const shown = askExcel(name, addresses);
    // Each save renames the open workbook, so it is saved from the copy Excel has open, by its current name.
    let current = name;
    for (const [file, format] of [
      ["excel.xlsb", "Excel binary file format"],
      ["excel.xls", "Excel98to2004 file format"],
      ["excel.xlsx", "workbook normal file format"]
    ] as const) {
      const target = join(SANDBOX, file);
      saveAs(current, target, format);
      current = file;
      copyFileSync(target, join(OUT, file));
      process.stdout.write(`wrote ${join(OUT, file)}\n`);
    }
    close(current);
    const differential = await differentialVerdicts(join(OUT, "excel.xlsx"));
    const written = await measureWritten(addresses);
    const regionsArg = process.argv.find(arg => arg.startsWith("--regions="));
    if (regionsArg) {
      const regions = measureRegions(regionsArg.slice("--regions=".length).split(","), addresses);
      writeFileSync(join(OUT, "excel-shows-regions.json"), `${JSON.stringify(regions, null, 2)}\n`);
      process.stdout.write(`wrote ${join(OUT, "excel-shows-regions.json")}\n`);
    }
    writeFileSync(
      join(OUT, "excel-shows.json"),
      `${JSON.stringify(
        {
          excel: `Microsoft Excel for Mac ${version}`,
          region,
          differential,
          cells: shown,
          written
        },
        null,
        2
      )}\n`
    );
  } finally {
    close(name);
    rmSync(SANDBOX, { recursive: true, force: true });
  }
  process.stdout.write(`wrote ${join(OUT, "excel-shows.json")}\n`);
}

await main();
