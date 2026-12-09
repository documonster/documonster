/**
 * Attributes a reader found on an element and the model gives no field, kept as the file spelt them.
 *
 * Most of what an XLSX element can say has a field in the model. What has none — a workbook's `backupFile`, a row's
 * `thickBot`, a picture's `noRot` lock — used to be dropped by the reader, so a read and a save lost it without a word:
 * the attribute sweep found 161 such places. Typing every one would publish dozens of fields almost nothing uses, so
 * the ones nothing in the model reads are kept instead, on the object that holds the element's other values, under
 * {@link KEPT_ATTRIBUTES_KEY}, and the XLSX writer puts them back.
 *
 * Only attributes with no prefix are kept: a prefixed one belongs to an extension namespace, which the written part
 * declares only where the writer itself uses it.
 *
 * XLSB and XLS have no place for an XLSX attribute's text, so their writers report each kept attribute as lost
 * ({@link keptAttributeLosses}) rather than leave it behind in silence. The entries are ordinary own properties of
 * plain data, as `_unrecognized` is (`@utils/unrecognized-values`): a spread keeps them with the object, and replacing
 * the object drops them with it.
 */

/** The property kept attributes are held under, on the object holding the element's modelled values. */
export const KEPT_ATTRIBUTES_KEY = "_keptAttributes";

/** One element's kept attributes, by name, as the file spelt their values. */
export type KeptAttributes = Readonly<Record<string, string>>;

/**
 * What an object keeps, by the tag of the element each set came from — one object can hold the values of several
 * elements (a sheet's page setup holds `<pageSetup>`'s, `<printOptions>`'s and `<pageSetUpPr>`'s).
 */
export type KeptAttributesByTag = Readonly<Record<string, KeptAttributes>>;

/**
 * The attributes of `attributes` that `modelled` does not name and that carry no prefix — what a reader keeps —
 * or `undefined` when there are none.
 */
export function keepAttributes(
  attributes: Readonly<Record<string, string>> | undefined,
  modelled: ReadonlySet<string>,
  defaults: Readonly<Record<string, string>> = {}
): KeptAttributes | undefined {
  let kept: Record<string, string> | undefined;
  for (const [name, value] of Object.entries(attributes ?? {})) {
    if (
      !modelled.has(name) &&
      !name.includes(":") &&
      name !== "xmlns" &&
      !isDefault(value, defaults[name])
    ) {
      (kept ??= {})[name] = value;
    }
  }
  return kept;
}

const TRUE = new Set(["1", "true", "on"]);
const FALSE = new Set(["0", "false", "off"]);

/** Whether `value` is the schema's `fallback`, read in its value space: `1` is `true`, `+8` is `8`. */
function isDefault(value: string, fallback: string | undefined): boolean {
  if (fallback === undefined) {
    return false;
  }
  const trimmed = value.trim();
  if (TRUE.has(fallback) || FALSE.has(fallback)) {
    return TRUE.has(fallback) ? TRUE.has(trimmed) : FALSE.has(trimmed);
  }
  if (
    trimmed !== "" &&
    fallback.trim() !== "" &&
    !Number.isNaN(Number(trimmed)) &&
    !Number.isNaN(Number(fallback))
  ) {
    return Number(trimmed) === Number(fallback);
  }
  return value === fallback;
}

function byTagOf(holder: unknown): KeptAttributesByTag | undefined {
  const kept =
    holder !== null && typeof holder === "object"
      ? (holder as Record<string, unknown>)[KEPT_ATTRIBUTES_KEY]
      : undefined;
  return kept !== null && typeof kept === "object" ? (kept as KeptAttributesByTag) : undefined;
}

/** `holder` with `kept` set on it for `tag` (and returned), or as it was when there is nothing to keep. */
export function withKeptAttributes<T extends object>(
  holder: T,
  tag: string,
  kept: KeptAttributes | undefined
): T {
  if (kept !== undefined) {
    (holder as Record<string, unknown>)[KEPT_ATTRIBUTES_KEY] = { ...byTagOf(holder), [tag]: kept };
  }
  return holder;
}

/** `target` holding what each of `sources` keeps as well, for a reader that builds one object out of several. */
export function mergeKeptAttributes<T extends object>(target: T, ...sources: unknown[]): T {
  for (const source of sources) {
    for (const [tag, kept] of Object.entries(byTagOf(source) ?? {})) {
      withKeptAttributes(target, tag, kept);
    }
  }
  return target;
}

/** The attributes kept on `holder` for `tag`, or `undefined`. */
export function keptAttributesOf(holder: unknown, tag: string): KeptAttributes | undefined {
  return byTagOf(holder)?.[tag];
}

/**
 * `attributes` with the attributes kept on `holder` for `tag` added after them, for a writer: an attribute the writer
 * already gives a value is left as the writer has it.
 */
export function addKeptAttributes<T extends Record<string, unknown>>(
  attributes: T,
  holder: unknown,
  tag: string
): T {
  const kept = keptAttributesOf(holder, tag);
  if (kept === undefined) {
    return attributes;
  }
  const out: Record<string, unknown> = { ...attributes };
  for (const [name, value] of Object.entries(kept)) {
    if (out[name] === undefined) {
      out[name] = value;
    }
  }
  return out as T;
}

/** Whether `holder` keeps anything for `tag`: a writer that would leave the element out has a reason not to. */
export function hasKeptAttributes(holder: unknown, tag: string): boolean {
  return Object.keys(keptAttributesOf(holder, tag) ?? {}).length > 0;
}

/**
 * One loss for each of `holders` that keeps attributes — `where <tag>: name, name` — for a writer of a format that
 * has no place for them.
 */
export function keptAttributeLosses(
  holders: readonly (readonly [where: string, holder: unknown])[]
): string[] {
  const losses: string[] = [];
  for (const [where, holder] of holders) {
    for (const [tag, kept] of Object.entries(byTagOf(holder) ?? {})) {
      if (Object.keys(kept).length === 0) {
        continue;
      }
      losses.push(
        `${where} <${tag}> ${Object.keys(kept).join(", ")} (XLSX attributes this format has no place for)`
      );
    }
  }
  return losses;
}
