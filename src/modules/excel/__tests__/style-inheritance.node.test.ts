/**
 * Which format a cell shows, held to what Excel shows.
 *
 * `data/style-inheritance/source.xlsx` holds, written by hand, every way a cell's format can take a facet from
 * somewhere else: from its cell style — with the style's own `apply…` absent, `0` or `1` — while the cell format
 * holds the default, the style's value or another, with its own `apply…` absent, `0` or `1`; and from its row or
 * column, with `customFormat` absent, `0`, `1` and `true`, for cells that are absent, have no `s`, `s="0"`, or a
 * format of their own. `excel-shows.json` is what Microsoft Excel showed for each of those cells — number format,
 * font, fill, border, alignment, protection — and `excel.{xlsx,xlsb,xls}` the same workbook as Excel saved it in each
 * format. All of it is regenerated, against the real Excel, by `scripts/generate-style-inheritance-fixture.ts`.
 *
 * Every reader must show what Excel showed, from the hand-written file and from each of Excel's saves; and so must
 * the workbook each of them reads, written by this library in every format and read back. #280 is what this holds the
 * readers to: the XLSX reader gave a General cell its cell style's number format, which the XLSB reader, reading the
 * same workbook as Excel saved it, did not — and the writer then saved the wrong one into the file.
 *
 * "Shows" is read the way this library defines a format to inherit (`utils/inherited-format.ts`): the cell's own
 * facet, else its cell style's, else the workbook's default format's, else Excel's defaults.
 *
 * `.node` because it reads fixtures off disk, which the browser config excludes by glob.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";

import { readCfb } from "@archive/cfb/cfb";
import { extractAll } from "@archive/unzip/extract";
import { unpackZipSync } from "@archive/zip-one-shot";
import { xlsStreamContent } from "@excel/__tests__/helpers/xls-stream-content";
import type { Borders, Fill, Font, Style } from "@excel/index";
import { Cell, ConditionalFormatting, Workbook } from "@excel/index";
import type { ExcelDisplayLocale } from "@excel/utils/display-locale";
import { shownCodeOfNumFmtId } from "@excel/utils/display-locale";
import { LEGACY_INDEXED_PALETTE } from "@utils/theme-colors";
import { beforeAll, describe, expect, it } from "vitest";

const DIR = join(__dirname, "data/style-inheritance");

interface Shown {
  readonly numFmt: string;
  readonly fontName: string;
  readonly fontSize: string;
  readonly bold: string;
  readonly italic: string;
  readonly fontColor: string;
  readonly fillColor: string;
  readonly pattern: string;
  readonly leftStyle: string;
  readonly leftWeight: string;
  readonly bottomStyle: string;
  readonly bottomWeight: string;
  readonly horizontal: string;
  readonly locked: string;
  readonly hidden: string;
  readonly underline: string;
  readonly strikethrough: string;
  readonly vertical: string;
  readonly wrap: string;
  readonly indent: string;
  readonly diagonalUpStyle: string;
  readonly text: string;
}

const EXCEL = JSON.parse(readFileSync(join(DIR, "excel-shows.json"), "utf8")) as {
  readonly excel: string;
  /** The macOS region Excel ran in, whose short date it shows built-in formats 14 and 22 in. */
  readonly region: string;
  /** For each pair of differential formats, whether Excel reads the two as one (`DIFFERENTIAL_PAIRS` in the script). */
  readonly differential: readonly { label: string; a: string; b: string; same: boolean }[];
  readonly cells: Readonly<Record<string, Shown>>;
  /**
   * What Excel showed of this library's own writing of the source — `written.{xlsx,xlsb,xls}`, the source read here and
   * written in each format when the script ran — by the format it was written in.
   */
  readonly written: Readonly<Record<"xlsx" | "xlsb" | "xls", Readonly<Record<string, Shown>>>>;
};

/** The display locale of Excel's region (`en_AU` → `en-AU`). */
const LOCALE = EXCEL.region.replace("_", "-") as ExcelDisplayLocale;

type Format = "xlsx" | "xlsb" | "xls";

const INPUTS: readonly { readonly file: string; readonly format: Format }[] = [
  { file: "source.xlsx", format: "xlsx" },
  { file: "excel.xlsx", format: "xlsx" },
  { file: "excel.xlsb", format: "xlsb" },
  { file: "excel.xls", format: "xls" }
];

async function read(bytes: Uint8Array, format: Format): Promise<Workbook.Handle> {
  return Workbook.read(bytes, { format });
}

/** The descriptions the source writes beside each cell: column B of `Cells`, column J of `Rows`. */
const LABELS = await (async () => {
  const wb = await read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx");
  const labels = new Map<string, string>();
  for (const address of Object.keys(EXCEL.cells)) {
    const [sheet, cell] = address.split("!") as [string, string];
    const row = /\d+/.exec(cell)![0];
    const column = { Cells: "B", Rows: "J", Formats: "F", Colors: "D" }[sheet]!;
    labels.set(
      address,
      String(Cell.getValue(Workbook.getWorksheet(wb, sheet)!, `${column}${row}`))
    );
  }
  return labels;
})();

function rgbOf(argb: string | undefined): string {
  if (argb === undefined) {
    return "0,0,0";
  }
  const hex = argb.slice(-6);
  return [0, 2, 4].map(i => String(parseInt(hex.slice(i, i + 2), 16))).join(",");
}

/**
 * The source's theme, slot by slot, read from its own `xl/theme/theme1.xml` — not through this library, whose reading
 * of a theme is not what is under test. Every input is that workbook, so every input has that theme.
 */
const THEME_SLOTS = await (async () => {
  const parts = await extractAll(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))));
  const xml = new TextDecoder().decode(parts.get("xl/theme/theme1.xml")!.data);
  const slot = (name: string) =>
    /(?:srgbClr val|lastClr)="([0-9A-F]{6})"/.exec(
      new RegExp(`<a:${name}>([\\s\\S]*?)</a:${name}>`).exec(xml)![1]!
    )![1]!;
  // SpreadsheetML numbers a theme's colours with each light-dark pair swapped: 0 is lt1, 1 is dk1.
  return [
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink"
  ].map(slot);
})();

/**
 * A colour as Excel reports it, `r,g,b`: an RGB as it is, a palette index through the default palette, a theme slot
 * through the theme. A tinted theme colour is named rather than resolved — `theme 4 tint 0.4` — since turning a tint
 * into the RGB Excel shows is a capability this library does not have yet (#285); that every reader keeps the same
 * slot and tint is what `colour references` below holds them to.
 */
function colorOf(
  color: { argb?: string; indexed?: number; theme?: number; tint?: number } | undefined
): string {
  if (color === undefined) {
    return "0,0,0";
  }
  if (color.argb !== undefined) {
    return rgbOf(color.argb);
  }
  if (color.indexed !== undefined) {
    const index = color.indexed;
    return rgbOf(LEGACY_INDEXED_PALETTE[index < 8 ? index : index - 8]);
  }
  if (color.theme !== undefined) {
    return color.tint
      ? `theme ${color.theme} tint ${color.tint.toFixed(6)}`
      : rgbOf(THEME_SLOTS[color.theme]);
  }
  return "0,0,0";
}

function edgeOf(edge: { style?: string } | undefined): [string, string] {
  const style = edge?.style;
  if (style === undefined || style === "none") {
    return ["line style none", "border weight thin"];
  }
  return [
    "continuous",
    `border weight ${style === "thick" ? "thick" : style === "medium" ? "medium" : "thin"}`
  ];
}

/** What this library says the cell at `address` shows, in Excel's terms. */
function libraryShows(wb: Workbook.Handle, address: string): Shown {
  const [sheet, cell] = address.split("!") as [string, string];
  const ws = Workbook.getWorksheet(wb, sheet)!;
  const styleName = Cell.findStyle(ws, cell)?.styleName;
  const named: Partial<Style> | undefined =
    styleName === undefined ? undefined : Workbook.getCellStyle(wb, styleName);
  const defaults: Partial<Style> = {
    ...Workbook.getDefaultStyle(wb),
    font: { ...Workbook.getDefaultFont(wb), ...Workbook.getDefaultStyle(wb)?.font }
  };
  const facet = <K extends keyof Style>(own: Style[K] | undefined, key: K): Style[K] | undefined =>
    own ?? named?.[key] ?? defaults[key];

  // A built-in format with no code is held as its id; Excel reports it in its US form whatever the region.
  const ownId = Cell.findStyle(ws, cell)?.numFmtId;
  const numFmt =
    Cell.getNumFmt(ws, cell) ??
    (ownId === undefined ? undefined : shownCodeOfNumFmtId(ownId, "en-US")) ??
    facet(undefined, "numFmt");
  const font = facet(Cell.getFont(ws, cell) as Partial<Font>, "font") as Partial<Font> | undefined;
  const fill = facet(Cell.getFill(ws, cell) as Fill, "fill") as Fill | undefined;
  const border = facet(Cell.getBorder(ws, cell) as Partial<Borders>, "border") as
    | Partial<Borders>
    | undefined;
  const alignment = facet(Cell.getAlignment(ws, cell) as Style["alignment"], "alignment");
  const protection = facet(Cell.getProtection(ws, cell) as Style["protection"], "protection");
  const solid = fill?.type === "pattern" && fill.pattern === "solid";
  const [leftStyle, leftWeight] = edgeOf(border?.left);
  const [bottomStyle, bottomWeight] = edgeOf(border?.bottom);
  return {
    numFmt: typeof numFmt === "string" ? numFmt : "General",
    fontName: font?.name ?? "Calibri",
    fontSize: String(font?.size ?? 11),
    bold: String(font?.bold ?? false),
    italic: String(font?.italic ?? false),
    fontColor: colorOf(font?.color),
    fillColor: solid
      ? colorOf((fill as { fgColor?: Parameters<typeof colorOf>[0] }).fgColor)
      : "255,255,255",
    pattern: solid ? "pattern solid" : "pattern none",
    leftStyle,
    leftWeight,
    bottomStyle,
    bottomWeight,
    horizontal: `horizontal align ${alignment?.horizontal ?? "general"}`,
    locked: String(protection?.locked ?? true),
    hidden: String(protection?.hidden ?? false),
    underline: `underline style ${font?.underline === true ? "single" : font?.underline || "none"}`,
    strikethrough: String(font?.strike ?? false),
    vertical: `vertical alignment ${alignment?.vertical === "middle" ? "center" : (alignment?.vertical ?? "bottom")}`,
    wrap: String(alignment?.wrapText ?? false),
    indent: String(alignment?.indent ?? 0),
    diagonalUpStyle: border?.diagonal?.up === true ? edgeOf(border.diagonal)[0] : "line style none",
    text: Cell.getDisplayText(ws, cell, { locale: LOCALE })
  };
}

/**
 * A format code with its backslash escapes undone. Excel saves `yyyy-mm-dd` as `yyyy\-mm\-dd`, and reports either as
 * the first: both are one format.
 */
function unescapedFormat(code: string): string {
  // A quoted run of characters that are literal unquoted too — `"$"`, `"-"` — is the same code without its quotes,
  // which is how Excel reports the currency formats 5–8 and 41–44. A quoted `"0"` is not: unquoted it is a digit.
  return code.replace(
    /"([^"]*)"|\\(.)/g,
    (whole, quoted: string | undefined, escaped: string | undefined) =>
      escaped ?? (quoted !== undefined && /^[$\-+/():!^&'~{}<>= ]+$/.test(quoted) ? quoted : whole)
  );
}

/** Whether a code repeats a character to the column's width (`* `), which a display without a column cannot. */
function fillsColumn(code: string): boolean {
  return /\*/.test(code.replace(/"[^"]*"|\\./g, ""));
}

/**
 * Whether two readings of a field agree. Two things Excel for Mac shows are its own and are not followed: a value too
 * wide for its column — a negative date — fills the column with `#`, as many as fit, where a display without a column
 * gives `########`; and `AM/PM` shows in the region's case (`pm` in Australia), where Excel for Windows and this
 * library print it as the format writes it — the same departure `display-locale.ts` declines.
 */
function sameShown(key: keyof Shown, ours: string, excel: string, excelCode: string): boolean {
  if ((key === "fontColor" || key === "fillColor") && ours.startsWith("theme ")) {
    return true;
  }
  if (key === "numFmt") {
    return unescapedFormat(ours) === unescapedFormat(excel);
  }
  if (key !== "text") {
    return ours === excel;
  }
  if (/^#+$/.test(ours) && /^#+$/.test(excel)) {
    return true;
  }
  if (fillsColumn(excelCode)) {
    // The fill repeats a space as often as the column allows, possibly not at all; only what is not space can agree.
    return ours.replace(/\s+/g, "") === excel.replace(/\s+/g, "");
  }
  return ours === excel || ours.replace(/\b(AM|PM)\b/g, m => m.toLowerCase()) === excel;
}

/** Each cell where `wb` shows something other than Excel did, field by field. */
function disagreements(wb: Workbook.Handle): string[] {
  const found: string[] = [];
  for (const [address, excel] of Object.entries(EXCEL.cells)) {
    const shown = libraryShows(wb, address);
    const fields = (Object.keys(excel) as (keyof Shown)[]).filter(
      key => !sameShown(key, shown[key], excel[key], excel.numFmt)
    );
    if (fields.length > 0) {
      found.push(
        `${address} (${LABELS.get(address)}): ${fields
          .map(key => `${key} ${JSON.stringify(shown[key])}, Excel ${JSON.stringify(excel[key])}`)
          .join("; ")}`
      );
    }
  }
  return found;
}

function expectAgreement(wb: Workbook.Handle): void {
  const found = disagreements(wb);
  expect(found, `${found.length} cell(s) differ from Excel:\n${found.join("\n")}`).toEqual([]);
}

describe(`what a cell shows, as ${EXCEL.excel} shows it`, () => {
  describe.each(INPUTS)("read from $file", ({ file, format }) => {
    const bytes = new Uint8Array(readFileSync(join(DIR, file)));

    it("shows what Excel shows", async () => {
      expectAgreement(await read(bytes, format));
    });

    it.each(["xlsx", "xlsb", "xls"] as const)("and written as %s, still does", async to => {
      const wb = await read(bytes, format);
      // XLS cannot hold a theme part. The colours it names are resolved through the source's theme (THEME_SLOTS).
      const back = await read(
        await Workbook.toBuffer(wb, to === "xlsx" ? {} : { format: to, unsupported: "ignore" }),
        to
      );
      expectAgreement(back);
    });
  });
});

/**
 * Colours every reader keeps as the file names them. A tinted theme colour has no RGB here to hold Excel to (see
 * {@link colorOf}), so each reader — and each format a workbook is written in and read back from — must give the same
 * slot and tint as the source's own reading.
 */
/**
 * This library's writing, as Excel reads it. The tests above hold the library's reading to Excel's; these hold its
 * writing to Excel's reading, which a reader cannot do: a writer and a reader can agree with each other on something
 * Excel reads differently. Excel opened each `written.*` and showed every cell exactly as it showed the source — the
 * check that found a `.xls` written with no theme, whose theme colours Excel then took from its own current one, and an
 * `.xlsb` whose coloured-less conditional-format edges made Excel refuse to save it.
 *
 * The files are what the writer produced when the script last ran, so a later change to the writer is not covered
 * until the script runs again. What is checked every time is the other half: that Excel's saving of each reads here as
 * the source does.
 */
describe("this library's writing, as Excel reads it", () => {
  // The files Excel was shown are the writer's output when the script ran; a writer that writes something else now has
  // not been shown to Excel, so it fails here until the script runs again. Only the parts a save stamps with its time
  // are left out.
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "written.%s is what the writer writes now",
    async format => {
      const source = await read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx");
      const fresh = await Workbook.toBuffer(
        source,
        format === "xlsx" ? {} : { format, unsupported: "ignore" }
      );
      const committed = new Uint8Array(readFileSync(join(DIR, `written.${format}`)));
      const parts = (bytes: Uint8Array): Record<string, string> =>
        format === "xls"
          ? Object.fromEntries(
              readCfb(bytes)
                .filter(entry => !/SummaryInformation$/.test(entry.name))
                // The Workbook stream without what the runtime's DEFLATE decides — see `xlsStreamContent`.
                .map(entry => [
                  entry.name,
                  /Workbook$/.test(entry.name)
                    ? digestBytes(new TextEncoder().encode(xlsStreamContent(entry.data).join("\n")))
                    : digestBytes(entry.data)
                ])
            )
          : Object.fromEntries(
              [...unpackZipSync(bytes)]
                .filter(([path]) => !path.startsWith("docProps/"))
                .map(([path, entry]) => [path, digestBytes(entry.data)])
            );
      expect(
        parts(fresh),
        "the writer changed since Excel was shown written.*: run scripts/generate-style-inheritance-fixture.ts"
      ).toEqual(parts(committed));
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "Excel shows every cell of written.%s as it shows the source",
    format => {
      const found: string[] = [];
      for (const [address, excel] of Object.entries(EXCEL.cells)) {
        const shown = EXCEL.written[format][address];
        for (const key of Object.keys(excel) as (keyof Shown)[]) {
          if (shown?.[key] !== excel[key]) {
            found.push(
              `${address} ${key}: ${JSON.stringify(shown?.[key])}, source ${JSON.stringify(excel[key])}`
            );
          }
        }
      }
      expect(found, found.join("\n")).toEqual([]);
    }
  );

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "Excel's saving of written.%s reads here as the source does",
    async format => {
      const saved = await read(
        new Uint8Array(readFileSync(join(DIR, `written-${format}.excel.xlsx`))),
        "xlsx"
      );
      const original = await read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx");
      expect(disagreements(saved)).toEqual(disagreements(original));
      const ws = (wb: Workbook.Handle) => Workbook.getWorksheet(wb, "Colors")!;
      for (const address of Object.keys(EXCEL.cells).filter(a => a.startsWith("Colors!"))) {
        const cell = address.split("!")[1]!;
        // The colour a solid fill shows is its foreground; Excel drops the background `indexed="64"` it does not use.
        const fg = (wb: Workbook.Handle) =>
          colorOf(
            (Cell.getFill(ws(wb), cell) as { fgColor?: Parameters<typeof colorOf>[0] } | undefined)
              ?.fgColor
          );
        expect(fg(saved), address).toBe(fg(original));
        expect(colorOf(Cell.getFont(ws(saved), cell)?.color), address).toBe(
          colorOf(Cell.getFont(ws(original), cell)?.color)
        );
      }
    }
  );
});

describe("colour references", () => {
  const refs = (wb: Workbook.Handle): Record<string, string> => {
    const ws = Workbook.getWorksheet(wb, "Colors")!;
    const out: Record<string, string> = {};
    for (const address of Object.keys(EXCEL.cells).filter(a => a.startsWith("Colors!"))) {
      const cell = address.split("!")[1]!;
      const color = cell.startsWith("A")
        ? (Cell.getFill(ws, cell) as { fgColor?: Parameters<typeof colorOf>[0] } | undefined)
            ?.fgColor
        : Cell.getFont(ws, cell)?.color;
      out[address] = colorOf(color);
    }
    return out;
  };
  let source: Record<string, string>;
  beforeAll(async () => {
    source = refs(await read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx"));
  });

  it("names a tinted theme colour somewhere, so the comparison is not vacuous", () => {
    expect(Object.values(source).filter(ref => ref.startsWith("theme ")).length).toBeGreaterThan(0);
  });

  describe.each(INPUTS)("read from $file", ({ file, format }) => {
    const bytes = new Uint8Array(readFileSync(join(DIR, file)));
    it.each(["as read", "xlsx", "xlsb", "xls"] as const)("%s", async to => {
      const wb = await read(bytes, format);
      const back =
        to === "as read"
          ? wb
          : await read(
              await Workbook.toBuffer(
                wb,
                to === "xlsx" ? {} : { format: to, unsupported: "ignore" }
              ),
              to
            );
      expect(refs(back)).toEqual(source);
    });
  });
});

/**
 * A differential format — what a conditional format applies — states only what it changes, so whether an attribute
 * it leaves out means the schema's default is Excel's to say, not the schema's. Excel says it by saving: two formats
 * it reads as one come back as one. Each pair must read as one format here exactly where Excel reads it as one.
 *
 * The attribute sweep (`optional-attributes.node.test.ts`) leaves a differential format's alignment, protection,
 * border and pattern out of its default probes, and only those (`isDifferentialFormat`): this is what that rests on, so it is checked rather than assumed.
 */
/** A short name for some bytes, for a comparison that reports which differ rather than how. */
function digestBytes(bytes: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (const byte of bytes) {
    hash = Math.imul(hash ^ byte, 0x01000193);
  }
  return `${bytes.length}:${(hash >>> 0).toString(16)}`;
}

/** JSON with every object's keys sorted, so two readings that differ only in key order compare equal. */
function canonicalJson(value: unknown): string {
  return JSON.stringify(value, (_key, inner: unknown) =>
    inner !== null && typeof inner === "object" && !Array.isArray(inner)
      ? Object.fromEntries(Object.entries(inner).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)))
      : inner
  );
}

describe("a differential format's defaults", () => {
  /**
   * What a conditional format cannot apply, Excel does not keep, so its saving says nothing of what the file meant.
   * It saves every protection as `<protection locked="1"/>` or as nothing — `hidden="0"` as `locked="1"`, `locked="0"`
   * alone as nothing — and drops inner edges, and every alignment but `vertical`, with the rule's whole format. Those
   * pairs are left out of every comparison with Excel; they are still written and read back, which is what they are
   * there for.
   */
  const UNREAD = /^(protection:|inner edge:|alignment: every|indent:)/;
  const source = () => read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx");
  const styleOf = async (wb?: Workbook.Handle) => {
    wb ??= await source();
    const ws = Workbook.getWorksheet(wb, "Differential")!;
    const byCell = new Map<string, string>();
    for (const formatting of ConditionalFormatting.list(ws)) {
      for (const cell of cellsOf(formatting.ref)) {
        byCell.set(cell, canonicalJson(formatting.rules[0]?.style ?? {}));
      }
    }
    // A pair Excel gives no reading of (`UNREAD`) is left out of every comparison with what Excel saved.
    for (const cell of [...byCell.keys()]) {
      if (UNREAD.test(EXCEL.differential[Number(cell.slice(1)) - 1]!.label)) {
        byCell.delete(cell);
      }
    }
    return byCell;
  };
  /** Every cell, for a comparison of this library with itself. */
  const allStylesOf = async (wb: Workbook.Handle) => {
    const byCell = new Map<string, string>();
    for (const formatting of ConditionalFormatting.list(
      Workbook.getWorksheet(wb, "Differential")!
    )) {
      for (const cell of cellsOf(formatting.ref)) {
        byCell.set(cell, canonicalJson(formatting.rules[0]?.style ?? {}));
      }
    }
    return byCell;
  };
  /** The cells of a range on this sheet, which Excel merges into ranges such as `A1:B1` and `A9:A13`. */
  const cellsOf = (ref: string): string[] =>
    ref.split(" ").flatMap(part => {
      const [, c1, r1, c2 = c1!, r2 = r1!] = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(part)!;
      const cells: string[] = [];
      for (let c = c1!.charCodeAt(0); c <= c2.charCodeAt(0); c++) {
        for (let r = Number(r1); r <= Number(r2); r++) {
          cells.push(`${String.fromCharCode(c)}${r}`);
        }
      }
      return cells;
    });

  // Excel merges the ranges of rules whose formats it reads as one, so its saved sheet partitions the cells by format.
  it("reads one format exactly where Excel saved one, across every cell of the sheet", async () => {
    const wb = await read(new Uint8Array(readFileSync(join(DIR, "excel.xlsx"))), "xlsx");
    const excelRange = new Map<string, string>();
    for (const formatting of ConditionalFormatting.list(
      Workbook.getWorksheet(wb, "Differential")!
    )) {
      for (const cell of cellsOf(formatting.ref)) {
        if (!UNREAD.test(EXCEL.differential[Number(cell.slice(1)) - 1]!.label)) {
          excelRange.set(cell, formatting.ref);
        }
      }
    }
    const styles = await styleOf();
    const cells = [...styles.keys()];
    expect(cells.length).toBe(excelRange.size);
    const found: string[] = [];
    for (const a of cells) {
      for (const b of cells) {
        const excelSame = excelRange.get(a) === excelRange.get(b);
        if (a < b && excelSame !== (styles.get(a) === styles.get(b))) {
          found.push(
            `${a} ${styles.get(a)} and ${b} ${styles.get(b)}: Excel ${excelSame ? "one" : "two"}`
          );
        }
      }
    }
    expect(found, found.join("\n")).toEqual([]);
  });

  it.each(["excel.xlsx", "excel.xlsb", "excel.xls"] as const)(
    "reads Excel's own %s as the source",
    async file => {
      const format = file.slice(file.lastIndexOf(".") + 1) as "xlsx" | "xlsb" | "xls";
      const wb = await read(new Uint8Array(readFileSync(join(DIR, file))), format);
      expect(Object.fromEntries(await styleOf(wb))).toEqual(Object.fromEntries(await styleOf()));
    }
  );

  it.each(
    EXCEL.differential
      .map((pair, i) => ({ ...pair, row: i + 1 }))
      .filter(pair => !UNREAD.test(pair.label))
  )("$label: one format here exactly where Excel reads one", async ({ row, same }) => {
    const styles = await styleOf();
    expect(styles.get(`A${row}`) === styles.get(`B${row}`)).toBe(same);
  });

  it.each(["xlsx", "xlsb", "xls"] as const)(
    "written as %s, each comes back as it was, but for what the writer reports it cannot hold",
    async to => {
      const wb = await source();
      // Only XLS reports anything on this sheet: a `DXFN` has no inner edges.
      const reported = to === "xls" ? ["B17"] : [];
      const strict = Workbook.toBuffer(wb, to === "xlsx" ? {} : { format: to });
      if (reported.length > 0) {
        await expect(strict).rejects.toThrow(/B17: conditional formatting rule inner border/);
      } else {
        await expect(strict).resolves.toBeInstanceOf(Uint8Array);
      }
      const back = await read(
        await Workbook.toBuffer(wb, to === "xlsx" ? {} : { format: to, unsupported: "ignore" }),
        to
      );
      const expected = await allStylesOf(await source());
      const got = await allStylesOf(back);
      for (const cell of reported) {
        expected.delete(cell);
        got.delete(cell);
      }
      expect(got).toEqual(expected);
    }
  );

  it("keeps alignment, protection, the diagonal flags and the pattern, and only those, as instructions", () => {
    const defaultPairs = EXCEL.differential.filter(pair => /: no /.test(pair.label));
    expect(defaultPairs.length).toBeGreaterThan(0);
    for (const pair of defaultPairs) {
      const instruction = /^(alignment|protection|diagonal|fill):/.test(pair.label);
      expect(pair.same, pair.label).toBe(!instruction);
    }
  });
});

/**
 * The built-in formats that have no code of their own — the currencies 5–8, the short date 14 and 22, the accounting
 * formats 41–44 — shown in every display locale as Excel for Mac shows them with its region and interface language set
 * to that locale (`excel-shows-regions.json`, measured by the script with `--regions`).
 *
 * Only those: a format with a code shows as its code says, in every locale (`display-locale.ts`). Excel goes further
 * in its own languages — Korean writes `d-mmm-yy` with dots, Thai names the months of a custom `mmmm` in Thai, Japanese
 * drops the parentheses of 39 — which is a localisation of the code, not a form of the id, and not followed here. Two
 * things of the id's form are left out of the comparison as well: an accounting format's `*` fill, which takes the
 * width of the column, and `AM/PM`, which Excel shows in the region's words.
 */
describe("a code-less built-in format, in every region Excel was measured in", () => {
  const REGIONS = JSON.parse(readFileSync(join(DIR, "excel-shows-regions.json"), "utf8")) as Record<
    string,
    Record<string, string>
  >;
  const CODELESS = /^id (5|6|7|8|14|22|41|42|43|44)$/;

  it.each(Object.keys(REGIONS))("%s", async region => {
    const wb = await read(new Uint8Array(readFileSync(join(DIR, "source.xlsx"))), "xlsx");
    const ws = Workbook.getWorksheet(wb, "Formats")!;
    const locale = region.replace("_", "-") as ExcelDisplayLocale;
    const found: string[] = [];
    let compared = 0;
    for (const [address, excel] of Object.entries(REGIONS[region]!)) {
      const label = LABELS.get(address)!;
      if (!CODELESS.test(label)) {
        continue;
      }
      compared++;
      const cell = address.split("!")[1]!;
      const ours = Cell.getDisplayText(ws, cell, { locale });
      const fill = fillsColumn(EXCEL.cells[address]!.numFmt);
      const agree =
        (/^#+$/.test(ours) && /^#+$/.test(excel)) ||
        (fill ? ours.replace(/\s+/g, "") === excel.replace(/\s+/g, "") : ours === excel);
      if (!agree) {
        found.push(
          `${address} (${label}): ${JSON.stringify(ours)}, Excel ${JSON.stringify(excel)}`
        );
      }
    }
    expect(compared).toBeGreaterThan(0);
    expect(found, found.join("\n")).toEqual([]);
  });
});
