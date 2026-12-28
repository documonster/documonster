/**
 * Keeping an extraction inside its destination on disk, not only in its path strings.
 *
 * Checking an entry's name proves that its path, read as text, is below the destination. The
 * file system does not read it as text: it follows every symbolic link it meets and applies a
 * `..` to where that link leads, so `s -> .` and `up -> s/..` each look harmless as text while
 * `up` is the destination's parent. Two rules close that gap:
 *
 * - **Nothing is written through a link.** Every directory between the destination and an
 *   entry must be a real directory, and an entry never writes through what is at its own
 *   path: a symbolic link there, or a file a hard link also names somewhere else, is replaced
 *   instead.
 * - **A link is created only if its text alone shows where it points.** A `..` may only lead
 *   the target, where it climbs the link's own parent directories — which the first rule has
 *   just shown to be real — and never above the destination. A `..` after a name (`s/..`)
 *   depends on what that name is, now or after a later entry or extraction, so it is refused.
 *
 * Together they mean every link an extraction creates resolves inside the destination, so no
 * later entry or later extraction can use one to leave it. A TAR hard link is held to the
 * same rule from the other side: it may only name a file the same extraction writes, reached
 * through real directories. The refusals that need only the archive and what is already on
 * disk are made before anything is written (`refuseBeforeWriting` in `archive-file.ts`), so
 * such a refused extraction leaves the destination as it was. They do not defend against
 * another process changing the destination while an extraction runs.
 *
 * @module
 */

import type { Stats } from "node:fs";
import * as path from "node:path";

import { ArchiveError } from "@archive/core/errors";
import {
  createFileBytes,
  createFileBytesSync,
  ensureDir,
  ensureDirSync,
  safeLinkStats,
  safeLinkStatsSync,
  unlinkFile,
  unlinkFileSync,
  writeFileBytes,
  writeFileBytesSync
} from "@utils/fs";

/** One extraction's destination, and what it has already seen of it. */
export interface ExtractGuard {
  /** The destination, resolved. */
  readonly root: string;
  /** What every path below the root starts with. */
  readonly below: string;
  /**
   * Directories below the root known to be real: seen on disk, or made by
   * {@link ensureRealDir}. An extraction never turns a directory into a link (a link cannot be
   * created over one) nor removes one, so they stay real and present.
   */
  readonly realDirs: Set<string>;
}

export function createExtractGuard(root: string): ExtractGuard {
  return { root, below: root.endsWith(path.sep) ? root : root + path.sep, realDirs: new Set() };
}

/**
 * Make `dir` a directory, unless it is known to be one. Its path must already have passed
 * {@link assertNoLinkOnPath}, so what `mkdir` creates or finds there is a real directory.
 */
export async function ensureRealDir(guard: ExtractGuard, dir: string): Promise<void> {
  if (!guard.realDirs.has(dir)) {
    await ensureDir(dir);
    guard.realDirs.add(dir);
  }
}

/** {@link ensureRealDir}, synchronously. */
export function ensureRealDirSync(guard: ExtractGuard, dir: string): void {
  if (!guard.realDirs.has(dir)) {
    ensureDirSync(dir);
    guard.realDirs.add(dir);
  }
}

function isInside(guard: ExtractGuard, target: string): boolean {
  return target === guard.root || target.startsWith(guard.below);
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
 * refused, and so is anything else that is there (a file), which an extraction cannot write
 * below; below nothing there is nothing to follow, as what is missing is created as real
 * directories.
 */
function passDirectory(
  guard: ExtractGuard,
  dir: string,
  stats: Stats | undefined,
  entryPath: string
): boolean {
  if (!stats) {
    return false;
  }
  if (stats.isSymbolicLink()) {
    throw linkOnPathError(guard, entryPath, dir);
  }
  if (!stats.isDirectory()) {
    throw pathConflictError(guard, entryPath, dir, "is not a directory");
  }
  guard.realDirs.add(dir);
  return true;
}

function linkOnPathError(guard: ExtractGuard, entryPath: string, link: string): ArchiveError {
  return new ArchiveError(
    `Path traversal detected: ${entryPath} ("${path.relative(guard.root, link)}" is a symbolic link)`
  );
}

/** An entry that cannot be written because of what is, or will be, at `at`. */
export function pathConflictError(
  guard: ExtractGuard,
  entryPath: string,
  at: string,
  why: string
): ArchiveError {
  return new ArchiveError(
    `Path conflict: ${entryPath} ("${path.relative(guard.root, at)}" ${why})`
  );
}

/**
 * What an extraction's entries make each path below the root: a directory, a file (a hard
 * link is one), or a symbolic link.
 */
export type PathClaims = Map<string, "directory" | "file" | "symlink">;

/**
 * Record that `dir` and the directories between it and the root must be directories, refusing
 * one the archive makes a file, or a symbolic link — writing below that would go through it.
 */
export function claimDirectories(
  guard: ExtractGuard,
  claims: PathClaims,
  dir: string,
  entryPath: string
): void {
  for (const current of directoriesBelowRoot(guard, dir)) {
    const claimed = claims.get(current);
    if (claimed === "symlink") {
      throw linkOnPathError(guard, entryPath, current);
    }
    if (claimed === "file") {
      throw pathConflictError(guard, entryPath, current, "is both a file and a directory");
    }
    claims.set(current, "directory");
  }
}

/**
 * Record what an entry makes at its own path, refusing a path the archive needs to be a
 * directory: as a file it cannot be both, and as a link the entries below it would be written
 * through it. Returns whether another entry already makes something there.
 */
export function claimEntry(
  guard: ExtractGuard,
  claims: PathClaims,
  at: string,
  kind: "file" | "symlink",
  entryPath: string
): boolean {
  const claimed = claims.get(at);
  if (claimed === "directory") {
    throw kind === "symlink"
      ? linkOnPathError(guard, entryPath, at)
      : pathConflictError(guard, entryPath, at, "is both a file and a directory");
  }
  // A symbolic link is never forgotten, whichever of two entries at one path is written last.
  if (claimed !== "symlink") {
    claims.set(at, kind);
  }
  return claimed !== undefined;
}

/**
 * Refuse to write below `dir` unless `dir` and every directory between it and the root is a
 * real directory or does not exist yet. Pass an entry's parent for a file or a link, and the
 * entry itself for a directory. Returns whether `dir` exists, so that whether something is at
 * a path below it is worth asking.
 */
export async function assertNoLinkOnPath(
  guard: ExtractGuard,
  dir: string,
  entryPath: string
): Promise<boolean> {
  for (const current of directoriesBelowRoot(guard, dir)) {
    if (
      !guard.realDirs.has(current) &&
      !passDirectory(guard, current, await safeLinkStats(current), entryPath)
    ) {
      return false;
    }
  }
  return true;
}

/** {@link assertNoLinkOnPath}, synchronously. */
export function assertNoLinkOnPathSync(
  guard: ExtractGuard,
  dir: string,
  entryPath: string
): boolean {
  for (const current of directoriesBelowRoot(guard, dir)) {
    if (
      !guard.realDirs.has(current) &&
      !passDirectory(guard, current, safeLinkStatsSync(current), entryPath)
    ) {
      return false;
    }
  }
  return true;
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
  // A leading "/" is dropped, as from a member's own name: both name a path below the root.
  if (parts.includes("..") || !isInside(guard, source)) {
    return `Hard link target "${linkname}" is not a member path inside the extraction directory`;
  }
  if (source === linkPath || source === guard.root) {
    return `Hard link target "${linkname}" is not another member of the archive`;
  }
  return undefined;
}

/**
 * What writing a file entry does at its path: leave what is there, create the file where
 * nothing is, write into a file with no other name (which changes nothing else), or first
 * clear a path where writing into what is there would reach something else — a symbolic link
 * (writing would follow it) or a file a hard link also names (writing would change it under
 * every name, wherever they are). Clearing removes a name, never what a link points to, so
 * nothing but a name is lost if the write then fails.
 */
export type FileAction = "leave" | "create" | "write" | "clear";

/** The {@link FileAction} for a path holding `existing`, when the entry is to `replace` it. */
export function fileAction(existing: Stats | undefined, replace: boolean): FileAction {
  if (!replace) {
    return "leave";
  }
  if (!existing) {
    return "create";
  }
  return !existing.isDirectory() && (existing.isSymbolicLink() || existing.nlink > 1)
    ? "clear"
    : "write";
}

/**
 * Write a file entry's bytes as `action` says, a file it creates with `mode` (less the umask).
 * A file is created only where nothing is, and never written into otherwise: a path found
 * taken — by a name the file system folds into another's, or by another process — is decided
 * again from what is there now (`decideAgain`), and one taken again is refused rather than
 * written through. Returns how it was written: as a new file, into the one there, or not at all.
 */
export async function writeEntryFile(
  targetPath: string,
  data: Uint8Array,
  action: Exclude<FileAction, "leave">,
  decideAgain: () => Promise<FileAction>,
  mode?: number
): Promise<EntryWrite> {
  if (action === "write") {
    await writeFileBytes(targetPath, data);
    return "written";
  }
  if (action === "clear") {
    await unlinkFile(targetPath);
  }
  if (await createFileBytes(targetPath, data, mode)) {
    return "created";
  }
  const now = await decideAgain();
  if (now === "leave") {
    return false;
  }
  if (now === "write") {
    await writeFileBytes(targetPath, data);
    return "written";
  }
  if (now === "clear") {
    await unlinkFile(targetPath);
  }
  if (await createFileBytes(targetPath, data, mode)) {
    return "created";
  }
  throw takenWhileWritingError(targetPath);
}

/** {@link writeEntryFile}, synchronously. */
export function writeEntryFileSync(
  targetPath: string,
  data: Uint8Array,
  action: Exclude<FileAction, "leave">,
  decideAgain: () => FileAction,
  mode?: number
): EntryWrite {
  if (action === "write") {
    writeFileBytesSync(targetPath, data);
    return "written";
  }
  if (action === "clear") {
    unlinkFileSync(targetPath);
  }
  if (createFileBytesSync(targetPath, data, mode)) {
    return "created";
  }
  const now = decideAgain();
  if (now === "leave") {
    return false;
  }
  if (now === "write") {
    writeFileBytesSync(targetPath, data);
    return "written";
  }
  if (now === "clear") {
    unlinkFileSync(targetPath);
  }
  if (createFileBytesSync(targetPath, data, mode)) {
    return "created";
  }
  throw takenWhileWritingError(targetPath);
}

function takenWhileWritingError(targetPath: string): ArchiveError {
  return new ArchiveError(`Path conflict: "${targetPath}" was taken again while being written`);
}

/** How {@link writeEntryFile} wrote an entry: as a new file, into the one there, or not at all. */
export type EntryWrite = "created" | "written" | false;
