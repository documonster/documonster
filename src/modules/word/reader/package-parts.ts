/**
 * A package's parts by name, compared as OPC compares part names: case-insensitively (ECMA-376 Part 2 §6.2.2.3).
 *
 * Word opens a package whatever case its entries, relationship targets and content-type overrides spell a name in, and
 * producers do vary it. The reader looked every part up by the exact spelling of the name it resolved, so a package
 * spelling `_rels/.rels` or `word/document.xml` otherwise was refused as no document, and one whose relationships named
 * a part in another case than its entry lost that part.
 *
 * The parts keep the names the package gave them — a preserved part is written back under its own name — and every
 * lookup finds a part by whichever spelling it is asked for.
 */
import { DocxPackageError, DocxWriteError } from "@word/errors";

/** Case-insensitive part names: the key every lookup goes through. */
export function partNameKey(path: string): string {
  return path.toLowerCase();
}

/**
 * The refusal of a second part `path` names, the package having met it as `seen`: OPC forbids two parts of one name,
 * in any case, and reading either one would silently lose the other.
 */
function duplicatePartError(seen: string, path: string): DocxPackageError {
  return new DocxPackageError(
    "damaged",
    seen === path
      ? `the package holds ${path} twice, and a package may not hold two parts of one name`
      : `the package has both ${seen} and ${path}, which name the same part: part names are compared ` +
          `case-insensitively, and a package may not hold two parts of one name`
  );
}

/**
 * Record `path` among the part names a package has been met under — refusing a second part of a name, in any case,
 * with `refusal` (a package read: the package is damaged; a package written: the write is refused).
 */
export function addPartName(
  seen: Map<string, string>,
  path: string,
  refusal: (seen: string, path: string) => Error = duplicatePartError
): void {
  const met = seen.get(partNameKey(path));
  if (met !== undefined) {
    throw refusal(met, path);
  }
  seen.set(partNameKey(path), path);
}

/**
 * The refusal of a write that would put two parts of one name in a package — what every read refuses. In any case:
 * part names compare case-insensitively.
 */
export function duplicateWrittenPart(seen: string, path: string): DocxWriteError {
  return new DocxWriteError(
    seen === path
      ? `the document would be written with ${path} twice, and a package may not hold two parts of one name`
      : `the document would be written with both ${seen} and ${path}, which name the same part: part names are ` +
          `compared case-insensitively, and a package may not hold two parts of one name`
  );
}

export class PackageParts extends Map<string, Uint8Array> {
  private readonly _names = new Map<string, string>();

  /**
   * Record a part of the package as it is read.
   *
   * @throws {DocxPackageError} with `reason: "damaged"` for a second part of a name the map already has, in any case:
   *   OPC forbids two such parts, and reading either one would silently lose the other.
   */
  add(path: string, data: Uint8Array): this {
    addPartName(this._names, path);
    return this.set(path, data);
  }

  /** Set the part `path` names, in any case: an existing part keeps the name the package gave it. */
  override set(path: string, data: Uint8Array): this {
    const name = this._names.get(partNameKey(path)) ?? path;
    this._names.set(partNameKey(name), name);
    return super.set(name, data);
  }

  override get(path: string): Uint8Array | undefined {
    return super.get(this.nameOf(path));
  }

  override has(path: string): boolean {
    return super.has(this.nameOf(path));
  }

  override delete(path: string): boolean {
    const name = this.nameOf(path);
    this._names.delete(partNameKey(name));
    return super.delete(name);
  }

  override clear(): void {
    this._names.clear();
    super.clear();
  }

  /** The name the package gives the part `path` names, in any case — or `path` when it has no such part. */
  nameOf(path: string): string {
    return this._names.get(partNameKey(path)) ?? path;
  }
}

/** A set of part names that holds a name in whichever case it is given. */
export class PartNameSet extends Set<string> {
  // No constructor: `Set`'s adds the names it is given through the `add` below.
  override add(path: string): this {
    return super.add(partNameKey(path));
  }

  override has(path: string): boolean {
    return super.has(partNameKey(path));
  }

  override delete(path: string): boolean {
    return super.delete(partNameKey(path));
  }
}
