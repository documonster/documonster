/**
 * The part names of a package being read, as OPC compares them: case-insensitively (ECMA-376 Part 2 §6.2.2.3).
 *
 * Every Excel reader brings each entry's name to one spelling with {@link canonicalPartName} before matching it, and
 * refers to a part through what the package actually contains — a relationship target or a content-type override that
 * spells a name differently from its entry still names that entry.
 *
 * A part can also be given another name ({@link PackagePartNames.rename}): OPC lets a package call its parts anything,
 * and a reader that recognises a part by the name a producer conventionally gives it reads a part named otherwise under
 * that name instead. Every reference to the old name then names the new one.
 */
import { ExcelPackageError } from "@excel/errors";
import { canonicalPartName, relativeRelTarget, resolveRelTarget } from "@excel/utils/ooxml-paths";

export interface PackagePartNames {
  /**
   * Record an entry of the package and return its part name.
   *
   * @throws {ExcelPackageError} with `reason: "damaged"` when the package already has an entry of the same name, in
   *   any case — OPC forbids two such parts, and reading either one would silently lose the other.
   */
  add(entryPath: string): string;
  /** Whether the package has an entry of the part name `path` names, compared case-insensitively. */
  has(path: string): boolean;
  /**
   * The part name of the entry `path` names, compared case-insensitively — the entry's new name when it was renamed —
   * or `path`'s own part name when the package has no such entry.
   */
  resolve(path: string): string;
  /** Read the part named `from` as `to`, a name the package does not have. */
  rename(from: string, to: string): void;
  /**
   * The part read as `name` as the package spells it — its entry's own name, the one it had before it was renamed —
   * for an error to name what the caller can find in the file. `name` itself for a part the package does not have.
   */
  declaredName(name: string): string;
  /**
   * The part a target resolves to: `target`, declared by the part `source` (`""` for the package), as the part name
   * {@link resolve} gives it — or `undefined` for an external target.
   */
  resolveTarget(source: string, target: string, targetMode?: string): string | undefined;
  /**
   * A relationship's `Target`, declared by the part `source`, respelt so that it names the package's entry by the name
   * it is read under, and still resolves from where `source` is read. A target naming no entry is no part's name to
   * respell — a mistyped external link, a part the package lost — and keeps its spelling, rebased only if `source`
   * was moved. Kept as it is when nothing changes and when it is external, and in its form — relative or absolute.
   */
  respellTarget(source: string, target: string, targetMode?: string): string;
}

/** Whether a relationship's target names no part: one marked external, or a URI with a scheme. */
function isExternalTarget(target: string, targetMode: string | undefined): boolean {
  return targetMode === "External" || /^[a-z][a-z0-9+.-]*:/i.test(target);
}

/** @param source The package as an error names it — its file path, or `"<input>"` for bytes. */
export function packagePartNames(source = "<input>"): PackagePartNames {
  const byKey = new Map<string, { readonly name: string; readonly entry: string }>();
  /** Renamed parts: the old name's key to the new name, and the new name to the name the package gave it. */
  const renamedTo = new Map<string, string>();
  const renamedFrom = new Map<string, string>();
  const resolve = (path: string): string => {
    const name = canonicalPartName(path);
    const key = name.toLowerCase();
    return renamedTo.get(key) ?? byKey.get(key)?.name ?? name;
  };
  /** The directory a part's relative targets resolve against: where the package put it. */
  const baseOf = (part: string): string => {
    const name = resolve(part);
    const declared = renamedFrom.get(name) ?? name;
    return declared.slice(0, declared.lastIndexOf("/") + 1);
  };
  const has = (path: string): boolean => {
    const name = canonicalPartName(path);
    return byKey.has(name.toLowerCase()) || renamedFrom.has(resolve(name));
  };
  const resolveTarget = (from: string, target: string, targetMode?: string): string | undefined =>
    isExternalTarget(target, targetMode)
      ? undefined
      : resolve(resolveRelTarget(baseOf(from), target));
  return {
    add(entryPath) {
      const name = canonicalPartName(entryPath);
      const key = name.toLowerCase();
      const seen = byKey.get(key);
      if (seen !== undefined) {
        throw new ExcelPackageError(
          source,
          "damaged",
          seen.entry === entryPath
            ? `the package holds ${entryPath} twice, and a package may not hold two parts of one name`
            : `the package has both ${seen.entry} and ${entryPath}, which name the same part: part names are ` +
                `compared case-insensitively, and a package may not hold two parts of one name`
        );
      }
      byKey.set(key, { name, entry: entryPath });
      return name;
    },
    has,
    resolve,
    rename(from, to) {
      const old = resolve(from);
      renamedTo.set(old.toLowerCase(), to);
      renamedFrom.set(to, renamedFrom.get(old) ?? old);
    },
    declaredName(name) {
      const original = renamedFrom.get(name) ?? name;
      return byKey.get(original.toLowerCase())?.entry.replace(/^\/+/, "") ?? original;
    },
    resolveTarget,
    respellTarget(from, target, targetMode) {
      if (isExternalTarget(target, targetMode)) {
        return target;
      }
      const declaredBase = baseOf(from);
      const reading = resolve(from);
      const readBase = reading.slice(0, reading.lastIndexOf("/") + 1);
      const written = resolveRelTarget(declaredBase, target);
      const name = has(written) ? resolve(written) : written;
      if (readBase === declaredBase && name === written) {
        return target;
      }
      return target.startsWith("/") ? `/${name}` : relativeRelTarget(readBase, name);
    }
  };
}
