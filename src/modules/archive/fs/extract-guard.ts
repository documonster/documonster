/**
 * Keeping an extraction inside its destination on disk, not only in its path strings.
 *
 * Checking an entry's name proves that its path, read as text, is below the destination. The
 * file system does not read it as text: it follows every symbolic link it meets and applies a
 * `..` to where that link leads, so `s -> .` and `up -> s/..` each look harmless as text while
 * `up` is the destination's parent. Two rules close that gap:
 *
 * - **Nothing is written through a link.** Every directory between the destination and an
 *   entry must be a real directory, and an entry whose own path holds a link replaces the link
 *   instead of writing to what it points at.
 * - **A link is created only if its text alone shows where it points.** A `..` may only lead
 *   the target, where it climbs the link's own parent directories — which the first rule has
 *   just shown to be real — and never above the destination. A `..` after a name (`s/..`)
 *   depends on what that name is, now or after a later entry or extraction, so it is refused.
 *
 * Together they mean every link an extraction creates resolves inside the destination, so no
 * later entry or later extraction can use one to leave it. A TAR hard link is held to the
 * same rule from the other side: it may only name a member below the root, reached through
 * real directories, and only a regular file. Every refusal the archive itself can cause is
 * made before anything is written (`refuseBeforeWriting` in `archive-file.ts`), so a refused
 * extraction leaves the destination as it was. They do not defend against another process
 * changing the destination while an extraction runs.
 *
 * @module
 */

import type { Stats } from "node:fs";
import * as path from "node:path";

import { ArchiveError } from "@archive/core/errors";
import { safeLinkStats, safeLinkStatsSync, unlinkFile, unlinkFileSync } from "@utils/fs";

/** One extraction's destination, and what it has already seen of it. */
export interface ExtractGuard {
  /** The destination, resolved. */
  readonly root: string;
  /**
   * Directories below the root already seen to be real. An extraction never turns a
   * directory into a link (a link cannot be created over one), so they stay real.
   */
  readonly realDirs: Set<string>;
}

export function createExtractGuard(root: string): ExtractGuard {
  return { root, realDirs: new Set() };
}

function isInside(guard: ExtractGuard, target: string): boolean {
  return target === guard.root || target.startsWith(guard.root + path.sep);
}

/** Refuse an entry whose name, read as text, leaves the destination. */
export function assertEntryInside(
  guard: ExtractGuard,
  targetPath: string,
  entryPath: string
): void {
  if (!isInside(guard, targetPath)) {
    throw new ArchiveError(`Path traversal detected: ${entryPath}`);
  }
}

/** `dir` and each of its ancestors below the root, nearest the root first. */
function directoriesBelowRoot(guard: ExtractGuard, dir: string): string[] {
  const relative = path.relative(guard.root, dir);
  if (relative === "") {
    return [];
  }
  const dirs: string[] = [];
  let current = guard.root;
  for (const part of relative.split(path.sep)) {
    current = path.join(current, part);
    dirs.push(current);
  }
  return dirs;
}

/**
 * Whether the walk goes on below `dir`: a real directory is remembered and passed, a link is
 * refused, and below anything else (nothing there yet, or a file) there is nothing to follow —
 * what is missing is created as real directories, and a file in the way fails on its own.
 */
function passDirectory(
  guard: ExtractGuard,
  dir: string,
  stats: Stats | undefined,
  entryPath: string
): boolean {
  if (stats?.isSymbolicLink()) {
    throw linkOnPathError(guard, entryPath, dir);
  }
  if (!stats?.isDirectory()) {
    return false;
  }
  guard.realDirs.add(dir);
  return true;
}

function linkOnPathError(guard: ExtractGuard, entryPath: string, link: string): ArchiveError {
  return new ArchiveError(
    `Path traversal detected: ${entryPath} ("${path.relative(guard.root, link)}" is a symbolic link)`
  );
}

/**
 * Refuse an entry the archive places below one of its own symbolic links (`a -> sub` and
 * `a/b`): once the link exists, writing the entry would go through it. `linkPaths` are the
 * links the extraction will create; `dir` is as for {@link assertNoLinkOnPath}.
 */
export function assertNotBelowLinkEntry(
  guard: ExtractGuard,
  dir: string,
  entryPath: string,
  linkPaths: ReadonlySet<string>
): void {
  for (const current of directoriesBelowRoot(guard, dir)) {
    if (linkPaths.has(current)) {
      throw linkOnPathError(guard, entryPath, current);
    }
  }
}

/**
 * Refuse to write below `dir` unless `dir` and every directory between it and the root is a
 * real directory or does not exist yet. Pass an entry's parent for a file or a link, and the
 * entry itself for a directory.
 */
export async function assertNoLinkOnPath(
  guard: ExtractGuard,
  dir: string,
  entryPath: string
): Promise<void> {
  for (const current of directoriesBelowRoot(guard, dir)) {
    if (
      !guard.realDirs.has(current) &&
      !passDirectory(guard, current, await safeLinkStats(current), entryPath)
    ) {
      return;
    }
  }
}

/** {@link assertNoLinkOnPath}, synchronously. */
export function assertNoLinkOnPathSync(guard: ExtractGuard, dir: string, entryPath: string): void {
  for (const current of directoriesBelowRoot(guard, dir)) {
    if (
      !guard.realDirs.has(current) &&
      !passDirectory(guard, current, safeLinkStatsSync(current), entryPath)
    ) {
      return;
    }
  }
}

function outsideRefusal(linkTarget: string): string {
  return `Symlink target "${linkTarget}" points outside extraction directory`;
}

/**
 * Why a link at `linkPath` to `linkTarget` must not be created, or `undefined` when its text
 * shows it stays inside the destination whatever is, or later comes to be, on disk.
 */
export function linkTargetRefusal(
  guard: ExtractGuard,
  linkPath: string,
  linkTarget: string
): string | undefined {
  const linkDir = path.dirname(linkPath);
  const rooted = path.parse(linkTarget).root !== "";
  // `C:foo` names a drive but no directory: Windows resolves it against that drive's current
  // directory, not the link's, so its text says nothing about where it leads.
  if (rooted && !path.isAbsolute(linkTarget)) {
    return `Symlink target "${linkTarget}" is relative to a drive's current directory`;
  }
  // A `..` leading a relative target climbs the link's own parents, which are real
  // directories (see assertNoLinkOnPath) — so it lands where the text says, while it stays
  // below the root. Above the root, as after a name, the text no longer decides it.
  const below = path.relative(guard.root, linkDir);
  let depth = rooted || below === "" ? 0 : below.split(path.sep).length;
  let named = false;
  // Only Windows reads a backslash as a separator; elsewhere it is part of a name.
  for (const part of linkTarget.split(path.sep === "\\" ? /[\\/]/ : "/")) {
    if (part === "" || part === ".") {
      continue;
    }
    if (part !== "..") {
      named = true;
    } else if (rooted) {
      return `Symlink target "${linkTarget}" is absolute and contains "..", which cannot be followed as text`;
    } else if (named) {
      return (
        `Symlink target "${linkTarget}" has ".." after a name, so where it points depends ` +
        "on what that name is on disk"
      );
    } else if (--depth < 0) {
      return outsideRefusal(linkTarget);
    }
  }
  return isInside(guard, path.resolve(linkDir, linkTarget))
    ? undefined
    : outsideRefusal(linkTarget);
}

/**
 * Why a TAR hard link at `linkPath` to the archive member `linkname` must not be created, or
 * `undefined` when `linkname` names a member below the root. A member name never needs `..`,
 * and `link()` follows any symbolic link on the way, so `s/../x` could reach past the root
 * while reading as `x`; the directories on the way are checked like any write's.
 */
export function hardLinkRefusal(
  guard: ExtractGuard,
  linkPath: string,
  linkname: string
): string | undefined {
  const parts = linkname.split(path.sep === "\\" ? /[\\/]/ : "/");
  const source = path.join(guard.root, linkname);
  if (path.parse(linkname).root !== "" || parts.includes("..") || !isInside(guard, source)) {
    return `Hard link target "${linkname}" is not a member path inside the extraction directory`;
  }
  if (source === linkPath || source === guard.root) {
    return `Hard link target "${linkname}" is not another member of the archive`;
  }
  return undefined;
}

function needsClearing(existing: Stats | undefined, kind: "file" | "link"): boolean {
  if (!existing) {
    return false;
  }
  return kind === "file" ? existing.isSymbolicLink() : !existing.isDirectory();
}

/**
 * Clear an entry's own path of what writing there would go through or cannot replace: a link
 * for a file entry (writing would follow it), a link or a file for a link entry (neither
 * `symlink()` nor `link()` writes over anything). A link is removed, never what it points to.
 */
export async function clearEntryPath(
  targetPath: string,
  existing: Stats | undefined,
  kind: "file" | "link"
): Promise<void> {
  if (needsClearing(existing, kind)) {
    await unlinkFile(targetPath);
  }
}

/** {@link clearEntryPath}, synchronously. */
export function clearEntryPathSync(
  targetPath: string,
  existing: Stats | undefined,
  kind: "file" | "link"
): void {
  if (needsClearing(existing, kind)) {
    unlinkFileSync(targetPath);
  }
}
