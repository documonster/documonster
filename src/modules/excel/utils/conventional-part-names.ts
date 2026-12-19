/**
 * Which parts of a package a reader models, told by the relationships that reach them rather than by their names.
 *
 * OPC lets a package name its parts anything: a part is a worksheet because the workbook relates to it as one, not
 * because it is called `xl/worksheets/sheet1.xml`. The readers recognise parts by the names Excel gives them, so a
 * package that names its parts otherwise — a third-party producer, a package rewritten by a tool — kept them as opaque
 * bytes and read as a workbook without its sheets, strings or styles, or was refused as no workbook, and nothing
 * reported it.
 *
 * Every name-based step after that still works if such a part is simply read *under* the name Excel would have given
 * it, so that is what this does: for each part a relationship identifies as a kind the reader models, and whose name is
 * not the one Excel gives that kind, it picks that name. The writers name every part they write afresh, so nothing of
 * the package's own naming would survive a save either way.
 */
import type { PackagePartNames } from "@excel/utils/package-part-names";
import { RelType } from "@excel/xlsx/rel-type";

/** The relationships of one `.rels` part, with the part that declares them (`""` for the package). */
export interface DeclaredRelationships {
  readonly source: string;
  readonly relationships:
    | readonly { Type?: string; Target?: string; TargetMode?: string }[]
    | undefined;
}

type WorkbookContainer = "xlsx" | "xlsb";

/**
 * The name Excel gives a kind of part, with `{n}` for its number, in each container. A kind whose two names are the
 * same is written once. `{ext}` keeps the part's own extension, for media.
 */
interface Naming {
  readonly xlsx: string;
  readonly xlsb?: string;
}

const NAMING: ReadonlyMap<string, Naming> = new Map<string, Naming>([
  [RelType.OfficeDocument, { xlsx: "xl/workbook.xml", xlsb: "xl/workbook.bin" }],
  [RelType.CoreProperties, { xlsx: "docProps/core.xml" }],
  [RelType.ExtenderProperties, { xlsx: "docProps/app.xml" }],
  [RelType.Worksheet, { xlsx: "xl/worksheets/sheet{n}.xml", xlsb: "xl/worksheets/sheet{n}.bin" }],
  [
    RelType.Chartsheet,
    { xlsx: "xl/chartsheets/sheet{n}.xml", xlsb: "xl/chartsheets/sheet{n}.bin" }
  ],
  [RelType.SharedStrings, { xlsx: "xl/sharedStrings.xml", xlsb: "xl/sharedStrings.bin" }],
  [RelType.Styles, { xlsx: "xl/styles.xml", xlsb: "xl/styles.bin" }],
  [RelType.Theme, { xlsx: "xl/theme/theme{n}.xml" }],
  [RelType.SheetMetadata, { xlsx: "xl/metadata.xml", xlsb: "xl/metadata.bin" }],
  // Not modelled, but dropped by name as a stale cache: one named otherwise would be written back.
  [RelType.CalcChain, { xlsx: "xl/calcChain.xml", xlsb: "xl/calcChain.bin" }],
  [RelType.Person, { xlsx: "xl/persons/person.xml" }],
  [RelType.Drawing, { xlsx: "xl/drawings/drawing{n}.xml" }],
  [RelType.ChartUserShapes, { xlsx: "xl/drawings/chartUserShape{n}.xml" }],
  [RelType.VmlDrawing, { xlsx: "xl/drawings/vmlDrawing{n}.vml" }],
  [RelType.Comments, { xlsx: "xl/comments{n}.xml", xlsb: "xl/comments{n}.bin" }],
  [RelType.ThreadedComments, { xlsx: "xl/threadedComments/threadedComment{n}.xml" }],
  [RelType.Table, { xlsx: "xl/tables/table{n}.xml", xlsb: "xl/tables/table{n}.bin" }],
  [RelType.CtrlProp, { xlsx: "xl/ctrlProps/ctrlProp{n}.xml" }],
  [RelType.Chart, { xlsx: "xl/charts/chart{n}.xml" }],
  [RelType.ChartEx, { xlsx: "xl/charts/chartEx{n}.xml" }],
  [
    RelType.PivotTable,
    { xlsx: "xl/pivotTables/pivotTable{n}.xml", xlsb: "xl/pivotTables/pivotTable{n}.bin" }
  ],
  [
    RelType.PivotCacheDefinition,
    {
      xlsx: "xl/pivotCache/pivotCacheDefinition{n}.xml",
      xlsb: "xl/pivotCache/pivotCacheDefinition{n}.bin"
    }
  ],
  [
    RelType.PivotCacheRecords,
    {
      xlsx: "xl/pivotCache/pivotCacheRecords{n}.xml",
      xlsb: "xl/pivotCache/pivotCacheRecords{n}.bin"
    }
  ],
  [
    RelType.ExternalLink,
    {
      xlsx: "xl/externalLinks/externalLink{n}.xml",
      xlsb: "xl/externalLinks/externalLink{n}.bin"
    }
  ],
  // The reader recognises `xl/media/<name>.<three or four letters>`; a medium with another extension is kept as it is.
  [RelType.Image, { xlsx: "xl/media/image{n}.{ext}" }]
]);

/** A chart's style and colour parts are named after the kind of chart that relates to them. */
const CHART_SIDECAR: ReadonlyMap<string, readonly [chart: string, chartEx: string]> = new Map([
  [RelType.ChartStyle, ["xl/charts/style{n}.xml", "xl/charts/styleEx{n}.xml"]],
  [RelType.ChartColors, ["xl/charts/colors{n}.xml", "xl/charts/colorsEx{n}.xml"]]
] as const);

/**
 * The content types of a workbook's main part, by container: a workbook, a template and an add-in, plain or
 * macro-enabled, in XML; a binary workbook, the one binary kind Excel writes. Compared case-insensitively, as OPC
 * compares them: the macro-enabled types are written with varying capitalisation in the wild.
 */
export const MAIN_CONTENT_TYPE: Readonly<Record<WorkbookContainer, RegExp>> = {
  xlsx: /^application\/vnd\.(?:openxmlformats-officedocument\.spreadsheetml\.(?:sheet|template)|ms-excel\.(?:sheet|template|addin)\.macroenabled)\.main\+xml$/i,
  xlsb: /^application\/vnd\.ms-excel\.sheet\.binary\.macroenabled\.main$/i
};

/**
 * The parts Excel names that no relationship type above covers, or whose names vary within a directory Excel keeps for
 * them: macros, printer settings, embedded objects, custom XML, rich data, query tables and the like.
 */
const EXCEL_PART_FAMILIES =
  /^(?:(?:docProps|customXml|_xmlsignatures)\/|xl\/(?:media|embeddings|activeX|printerSettings|revisions|richData|featurePropertyBag|model|customProperties|webextensions|drawings|charts|diagrams|ink|namedSheetViews|queryTables|slicers|slicerCaches|timelines|timelineCaches|persons|threadedComments|ctrlProps|tables|pivotTables|pivotCache|externalLinks|dialogsheets|macrosheets|chartsheets|theme)\/|xl\/(?:vbaProject|vbaProjectSignature\w*)\.bin$|xl\/(?:connections|volatileDependencies)\.(?:xml|bin)$|xl\/worksheets\/binaryIndex\d+\.bin$)/;

/** The names a template gives, compiled once per template: asked of every relationship of every read. */
const PATTERNS = new Map<string, RegExp>();

const CONVENTIONAL_PATTERNS: readonly RegExp[] = [
  ...[...NAMING.values()].flatMap(naming =>
    [naming.xlsx, naming.xlsb].filter(name => name !== undefined).map(patternOf)
  ),
  ...[...CHART_SIDECAR.values()].flat().map(patternOf)
];

/**
 * Whether `name` is a name Excel gives a part — one this table names a kind by, or one of the families it keeps for
 * parts no relationship type here covers. A part so named is the kind its name says; only a part named otherwise needs
 * its relationships or its content type to tell what it is.
 */
export function isExcelPartName(name: string): boolean {
  return (
    EXCEL_PART_FAMILIES.test(name) || CONVENTIONAL_PATTERNS.some(pattern => pattern.test(name))
  );
}

function patternOf(template: string): RegExp {
  let pattern = PATTERNS.get(template);
  if (pattern === undefined) {
    const escaped = template.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    pattern = new RegExp(
      `^${escaped.replace("\\{n\\}", "\\d+").replace("\\{ext\\}", "[a-zA-Z0-9]{3,4}")}$`
    );
    PATTERNS.set(template, pattern);
  }
  return pattern;
}

/** Which container a workbook's main part of `contentType` is — or `undefined` for a part that is no workbook. */
export function mainContainerOf(contentType: string | undefined): WorkbookContainer | undefined {
  return contentType === undefined
    ? undefined
    : MAIN_CONTENT_TYPE.xlsx.test(contentType)
      ? "xlsx"
      : MAIN_CONTENT_TYPE.xlsb.test(contentType)
        ? "xlsb"
        : undefined;
}

/**
 * A part's declared content type, from `[Content_Types].xml` as a reader holds it: the `Override` for its part name,
 * else the `Default` for its extension (by lower-case extension).
 */
export function contentTypeLookup(
  overrides: ReadonlyMap<string, string>,
  defaults: Readonly<Record<string, string>>
): (part: string) => string | undefined {
  return part =>
    overrides.get(part) ?? defaults[part.slice(part.lastIndexOf(".") + 1).toLowerCase()];
}

/**
 * The package's main part — the one its `officeDocument` relationship names — and which workbook container its content
 * type says it is, or `undefined` when it is no workbook. The relationship is the same for every Office document, so
 * only the content type tells a workbook from a `.docx`'s document.
 */
export function workbookPartOf(
  declared: readonly DeclaredRelationships[],
  partNames: PackagePartNames,
  contentTypeOf: (part: string) => string | undefined
): { readonly part: string; readonly container: WorkbookContainer } | undefined {
  for (const { source, relationships } of declared) {
    if (partNames.resolve(source) !== "") {
      continue;
    }
    for (const relationship of relationships ?? []) {
      if (relationship.Type !== RelType.OfficeDocument || relationship.Target === undefined) {
        continue;
      }
      const part = partNames.resolveTarget(source, relationship.Target, relationship.TargetMode);
      const container = part === undefined ? undefined : mainContainerOf(contentTypeOf(part));
      if (part !== undefined && container !== undefined) {
        return { part, container };
      }
    }
  }
  return undefined;
}

interface ConventionalNameOptions {
  /** A part's declared content type, by its part name: the main part is named only when it is a workbook. */
  readonly contentTypeOf: (part: string) => string | undefined;
  /** Whether a part may be named. Default: the package has it. */
  readonly isCandidate?: (part: string) => boolean;
}

/**
 * The name to read each part under: `[part, name]` for every candidate part a relationship identifies as a kind with a
 * conventional name in `container`, whose own name is not one. Each name is one not in use, and none is given twice.
 */
export function conventionalNames(
  declared: readonly DeclaredRelationships[],
  partNames: PackagePartNames,
  container: WorkbookContainer,
  options: ConventionalNameOptions
): [string, string][] {
  const { contentTypeOf } = options;
  const isCandidate = options.isCandidate ?? ((part: string) => partNames.has(part));
  const named = new Map<string, string>();
  const taken = new Set<string>();
  const main = workbookPartOf(declared, partNames, contentTypeOf);
  /** The next number to try for each numbered name, so naming n parts of a kind costs n trials and not n². */
  const nextNumber = new Map<string, number>();
  const nameFor = (template: string, part: string): string | undefined => {
    const extension = /\.([a-zA-Z0-9]{3,4})$/.exec(part)?.[1];
    if (template.includes("{ext}") && extension === undefined) {
      return undefined;
    }
    const numbered = template.includes("{n}");
    const key = numbered ? template.replace("{ext}", "") : template;
    for (let number = nextNumber.get(key) ?? 1; ; number++) {
      const candidate = template.replace("{n}", String(number)).replace("{ext}", extension ?? "");
      if (!partNames.has(candidate) && !taken.has(candidate.toLowerCase())) {
        nextNumber.set(key, number + 1);
        return candidate;
      }
      if (!numbered) {
        // A kind a package has one of, and the package already has a part of that name.
        return undefined;
      }
    }
  };
  // A chart's sidecars last: they are named after the chart, which may itself be one of the parts being named.
  for (const sidecars of [false, true]) {
    for (const { source, relationships } of declared) {
      const from = partNames.resolve(source);
      const sourceName = named.get(from) ?? from;
      for (const relationship of relationships ?? []) {
        const type = relationship.Type;
        if (type === undefined || relationship.Target === undefined) {
          continue;
        }
        const sidecar = CHART_SIDECAR.get(type);
        const naming = NAMING.get(type);
        const template =
          sidecar !== undefined
            ? sidecar[/\/chartEx\d+\.xml$/.test(sourceName) ? 1 : 0]
            : naming === undefined
              ? undefined
              : container === "xlsb"
                ? (naming.xlsb ?? naming.xlsx)
                : naming.xlsx;
        if (template === undefined || (sidecar !== undefined) !== sidecars) {
          continue;
        }
        const part = partNames.resolveTarget(source, relationship.Target, relationship.TargetMode);
        if (
          part === undefined ||
          named.has(part) ||
          !isCandidate(part) ||
          patternOf(template).test(part)
        ) {
          continue;
        }
        if (
          type === RelType.OfficeDocument &&
          (main === undefined || main.part !== part || main.container !== container)
        ) {
          continue;
        }
        const name = nameFor(template, part);
        if (name !== undefined) {
          named.set(part, name);
          taken.add(name.toLowerCase());
        }
      }
    }
  }
  return [...named];
}
