/**
 * A header or footer picture's section as its shape names it — the VML shape id of an XLSX or XLSB header/footer
 * drawing, and the `wzName` of an `.xls` one: the section (`LH`, `CH`, `RH`, `LF`, `CF`, `RF`), then `EVEN` for the
 * even pages' header or footer and `FIRST` for the first page's (`LHEVEN`, `RFFIRST`), as Excel 16 names them. A name
 * with no suffix is the odd pages' — every page's, unless the sheet has different odd and even pages or a different
 * first one.
 */

/** A header/footer section: left, centre or right of the header (`H`) or the footer (`F`). */
export type HeaderFooterSection = "LH" | "CH" | "RH" | "LF" | "CF" | "RF";

/** Which pages' header or footer: the odd (and every) page's, the even pages', the first page's. */
export type HeaderFooterPages = "odd" | "even" | "first";

const SECTION = /^(LH|CH|RH|LF|CF|RF)(EVEN|FIRST)?$/;

/** The shape name for a section on `pages`. */
export function headerImageShapeName(
  section: HeaderFooterSection,
  pages: HeaderFooterPages
): string {
  return pages === "even" ? `${section}EVEN` : pages === "first" ? `${section}FIRST` : section;
}

/** The section and pages a shape name gives, or `undefined` for a name that is not one. */
export function parseHeaderImageShapeName(
  name: string | undefined
): { section: HeaderFooterSection; pages: HeaderFooterPages } | undefined {
  const match = SECTION.exec(name ?? "");
  if (match === null) {
    return undefined;
  }
  return {
    section: match[1] as HeaderFooterSection,
    pages: match[2] === "EVEN" ? "even" : match[2] === "FIRST" ? "first" : "odd"
  };
}

/**
 * The pages a header picture's `applyTo` puts it on, given the sheet's header and footer: `all` is every page there
 * is a header for — the odd ones, and the even and first ones when the sheet has different ones.
 */
export function headerImagePages(
  applyTo: "all" | "odd" | "even" | "first" | undefined,
  headerFooter:
    | { readonly differentOddEven?: boolean; readonly differentFirst?: boolean }
    | undefined
): HeaderFooterPages[] {
  if (applyTo === "even" || applyTo === "first") {
    return [applyTo];
  }
  if (applyTo !== "all") {
    return ["odd"];
  }
  return [
    "odd",
    ...(headerFooter?.differentOddEven === true ? (["even"] as const) : []),
    ...(headerFooter?.differentFirst === true ? (["first"] as const) : [])
  ];
}
