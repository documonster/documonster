/**
 * A compound file's (MS-CFB) header, FAT and directory — everything but its streams.
 *
 * Apart from `cfb.ts` so that a caller deciding *which* reader a compound file needs (is it a `.xls`? an encrypted
 * OOXML package?) can walk the directory with the same bounds and cycle checks the full read applies, without
 * assembling a stream and without loading the writer. `readCfb` builds on this.
 */

import { CFB_SIGNATURE } from "@archive/cfb/signature";
import { ArchiveError } from "@archive/core/errors";

/** A compound file that is malformed, or a stream past the size a read allows. */
export class CfbError extends ArchiveError {
  override name = "CfbError";
}

/** Special sector values. */
export const ENDOFCHAIN = 0xfffffffe;
export const FREESECT = 0xffffffff;

/** A directory entry's object type ([MS-CFB] 2.6.1). */
const CfbObjectType = { Storage: 1, Stream: 2, Root: 5 } as const;

/** No sibling or child: an empty slot in the directory's red-black tree. */
export const NOSTREAM = 0xffffffff;

/** One 128-byte directory entry. */
interface CfbDirectoryEntry {
  readonly name: string;
  /** 0 unknown, 1 storage, 2 stream, 5 root. */
  readonly type: number;
  readonly left: number;
  readonly right: number;
  readonly child: number;
  readonly startSector: number;
  readonly size: number;
}

/** A compound file opened as far as its directory. */
interface CfbDirectory {
  readonly majorVersion: number;
  readonly sectorSize: number;
  readonly miniStreamCutoff: number;
  readonly firstMiniFatSector: number;
  readonly miniFatSectorCount: number;
  /** The sector allocation table, every FAT sector concatenated. */
  readonly fat: readonly number[];
  /** Every directory entry, in order; entry 0 is the root. */
  readonly entries: readonly CfbDirectoryEntry[];
}

/**
 * Read a compound file's header, DIFAT, FAT and directory, assembling no stream.
 *
 * `maxDirectorySize` bounds the directory chain in bytes, as `readCfb`'s `maxStreamSize` bounds every chain it reads.
 *
 * @throws {CfbError} for a file too small, a wrong signature, a DIFAT or FAT sector outside the file, a DIFAT
 * chain that loops, or a directory past `maxDirectorySize`.
 */
export function readCfbDirectory(buffer: Uint8Array, maxDirectorySize = Infinity): CfbDirectory {
  if (buffer.length < 512) {
    throw new CfbError("CFB: file too small");
  }
  for (let i = 0; i < 8; i++) {
    if (buffer[i] !== CFB_SIGNATURE[i]) {
      throw new CfbError("CFB: invalid signature");
    }
  }

  const view = new DataView(buffer.buffer, buffer.byteOffset, buffer.byteLength);
  const majorVersion = view.getUint16(26, true);
  const sectorSize = majorVersion === 4 ? 4096 : 512;
  const miniStreamCutoff = view.getUint32(56, true); // usually 4096
  const fatSectorCount = view.getUint32(44, true);
  const firstDirectorySector = view.getUint32(48, true);
  const firstMiniFatSector = view.getUint32(60, true);
  const miniFatSectorCount = view.getUint32(64, true);
  const firstDifatSector = view.getUint32(68, true);
  const difatSectorCount = view.getUint32(72, true);
  const sectorOffset = (sector: number) => (sector + 1) * sectorSize;

  // The header's counts bound the walk below, but are not trusted to: an 11 KB file claiming two hundred million
  // DIFAT sectors in a chain that named itself ran for seconds and two gigabytes before failing with `Invalid array
  // length`. What is read is held to what the file holds instead — a DIFAT chain that comes back to a sector it has
  // been through is a loop, and a file of N sectors has at most N FAT sectors — so a count that is merely wrong,
  // over tables that are whole, still reads.
  const fileSectors = Math.max(0, Math.floor(buffer.length / sectorSize) - 1);

  // DIFAT: the first 109 entries are in the header, the rest chained.
  const difat: number[] = [];
  for (let i = 0; i < 109 && difat.length < fatSectorCount; i++) {
    const val = view.getUint32(76 + i * 4, true);
    if (val !== FREESECT && val !== ENDOFCHAIN) {
      difat.push(val);
    }
  }
  const difatVisited = new Uint8Array(fileSectors);
  let difatSector = firstDifatSector;
  for (
    let i = 0;
    i < difatSectorCount && difatSector !== ENDOFCHAIN && difat.length < fatSectorCount;
    i++
  ) {
    const off = sectorOffset(difatSector);
    if (off + sectorSize > buffer.length) {
      throw new CfbError(`CFB: DIFAT sector ${difatSector} lies outside the file`);
    }
    if (difatVisited[difatSector] === 1) {
      throw new CfbError(`CFB: the DIFAT chain comes back to sector ${difatSector}`);
    }
    difatVisited[difatSector] = 1;
    const entriesPerSector = sectorSize / 4 - 1; // last 4 bytes = next DIFAT sector
    for (let j = 0; j < entriesPerSector && difat.length < fatSectorCount; j++) {
      const val = view.getUint32(off + j * 4, true);
      if (val !== FREESECT && val !== ENDOFCHAIN) {
        difat.push(val);
      }
    }
    difatSector = view.getUint32(off + entriesPerSector * 4, true);
  }
  if (difat.length > fileSectors) {
    throw new CfbError(
      `CFB: the DIFAT lists ${difat.length} FAT sectors; the file holds ${fileSectors}`
    );
  }

  // Every FAT sector must lie inside the file, so the table is never longer than the file can index — a header
  // claiming more FAT sectors than exist is malformed, not a reason to allocate.
  const fat: number[] = [];
  for (const fatSec of difat) {
    const off = sectorOffset(fatSec);
    if (off + sectorSize > buffer.length) {
      throw new CfbError(`CFB: FAT sector ${fatSec} lies outside the file`);
    }
    for (let i = 0; i < sectorSize / 4; i++) {
      fat.push(view.getUint32(off + i * 4, true));
    }
  }

  // The directory's chain, read in place: a sector seen twice stops a cycle, and only sectors inside the file are read.
  const entries: CfbDirectoryEntry[] = [];
  const seen = new Uint8Array(fat.length);
  let directorySize = 0;
  for (
    let sector = firstDirectorySector;
    sector !== ENDOFCHAIN && sector < fat.length && seen[sector] !== 1;
    sector = fat[sector]!
  ) {
    seen[sector] = 1;
    directorySize += sectorSize;
    if (directorySize > maxDirectorySize) {
      throw new CfbError(`CFB: the directory is larger than ${maxDirectorySize} bytes`);
    }
    const base = sectorOffset(sector);
    if (base + sectorSize > buffer.length) {
      continue;
    }
    for (let at = base; at < base + sectorSize; at += 128) {
      const nameSize = view.getUint16(at + 64, true); // bytes, including the null terminator
      // The name field is 64 bytes: a larger size read on into the entry's other fields.
      let name = "";
      const nameLen = Math.min(Math.max(0, nameSize - 2), 62);
      for (let j = 0; j < nameLen; j += 2) {
        name += String.fromCharCode(view.getUint16(at + j, true));
      }
      entries.push({
        name,
        type: buffer[at + 66]!,
        left: view.getUint32(at + 68, true),
        right: view.getUint32(at + 72, true),
        child: view.getUint32(at + 76, true),
        startSector: view.getUint32(at + 116, true),
        size:
          majorVersion === 4
            ? Number(view.getBigUint64(at + 120, true))
            : view.getUint32(at + 120, true)
      });
    }
  }

  return {
    majorVersion,
    sectorSize,
    miniStreamCutoff,
    firstMiniFatSector,
    miniFatSectorCount,
    fat,
    entries
  };
}

/**
 * The streams directly under the root storage, by lower-cased name — the root's children only, found by walking the
 * root entry's red-black tree of siblings. A stream of the same name inside a storage (an Excel object embedded in a
 * Word document) is not the file's own.
 */
export function rootStreamNames(directory: CfbDirectory): Set<string> {
  const { entries } = directory;
  const names = new Set<string>();
  const stack = [entries[0]?.child ?? NOSTREAM];
  const visited = new Set<number>();
  while (stack.length > 0) {
    const id = stack.pop()!;
    const entry = entries[id];
    if (entry === undefined || visited.has(id)) {
      continue;
    }
    visited.add(id);
    if (entry.type === CfbObjectType.Stream) {
      names.add(entry.name.toLowerCase());
    }
    stack.push(entry.left, entry.right);
  }
  return names;
}
