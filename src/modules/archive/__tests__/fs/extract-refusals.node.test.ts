import { spawnSync } from "node:child_process";
/**
 * An extraction the archive makes fail fails before it writes anything: a name that leaves the
 * directory, a path through a symbolic link (already there, or one the archive creates), a path
 * that must be both a file and a directory, and an existing file `overwrite: "error"` refuses
 * all used to be found only on reaching their entry, after the entries before it had been
 * written.
 */
import {
  chmodSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  readlinkSync,
  realpathSync,
  rmSync,
  statSync,
  symlinkSync,
  utimesSync,
  writeFileSync
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { Archive, ArchiveError } from "@archive";
import type { ExtractProgress, ExtractToOptions } from "@archive";
import { editTarHeader, setTarName } from "@archive/__tests__/fs/tar-bytes.helpers";
import { afterAll, describe, expect, it } from "vitest";

const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-extract-refusals-")));
/** A default ACL that gives a file created in `dir` no group or other bits, where one can be set. */
function setMaskingDefaultAcl(at: string): boolean {
  return (
    process.platform === "linux" &&
    spawnSync("setfacl", ["-d", "-m", "u::rwx,g::---,o::---", at]).status === 0
  );
}

const canSetDefaultAcl = ((): boolean => {
  const probe = path.join(dir, "acl-probe");
  mkdirSync(probe);
  const can = setMaskingDefaultAcl(probe);
  rmSync(probe, { recursive: true });
  return can;
})();

/** Whether the file system here takes `A.txt` and `a.txt` for one name. */
const foldsCase = ((): boolean => {
  writeFileSync(path.join(dir, "fold.txt"), "");
  const folds = existsSync(path.join(dir, "FOLD.txt"));
  rmSync(path.join(dir, "fold.txt"));
  return folds;
})();
afterAll(() => rmSync(dir, { recursive: true, force: true }));

let n = 0;
function target(): string {
  const t = path.join(dir, `case-${n++}`, "out");
  mkdirSync(t, { recursive: true });
  return t;
}

type Build = () => Promise<Uint8Array>;

function zip(build: (z: ReturnType<typeof Archive.createZip>) => unknown): Build {
  return () => {
    const z = Archive.createZip({ path: { mode: "posix" } });
    build(z);
    return z.toBuffer();
  };
}

function tar(build: (t: ReturnType<typeof Archive.createTar>) => unknown): Build {
  return () => {
    const t = Archive.createTar();
    build(t);
    return t.toBuffer();
  };
}

/** A TAR holding `first.txt` and then `../escaped.txt`, which the writer refuses to produce. */
async function tarWithTraversal(): Promise<Uint8Array> {
  const tar = await Archive.createTar().add("first.txt", "1").add("XX/escaped.txt", "x").toBuffer();
  return editTarHeader(tar, "XX/escaped.txt", header => setTarName(header, "../"));
}

/**
 * `zip` with the entry `from` renamed `to` (of the same length) in its local and central
 * headers, which no checksum covers: how to build a ZIP holding one name twice, which the
 * writer refuses to produce.
 */
function renameZipEntry(zip: Uint8Array, from: string, to: string): Uint8Array {
  const bytes = new Uint8Array(zip);
  const name = new TextEncoder().encode(from);
  const view = new DataView(bytes.buffer);
  for (let at = 0; at + 4 <= bytes.length; at++) {
    const signature = view.getUint32(at, true);
    const nameAt = signature === 0x04034b50 ? at + 30 : signature === 0x02014b50 ? at + 46 : -1;
    const length =
      nameAt < 0 ? 0 : view.getUint16(nameAt - (signature === 0x04034b50 ? 4 : 18), true);
    if (length === name.length && name.every((byte, i) => bytes[nameAt + i] === byte)) {
      bytes.set(new TextEncoder().encode(to), nameAt);
    }
  }
  return bytes;
}

async function zipWithDuplicateName(): Promise<Uint8Array> {
  const zip = await Archive.createZip()
    .add("first.txt", "1")
    .add("a.txt", "A")
    .add("b.txt", "B")
    .toBuffer();
  return renameZipEntry(zip, "b.txt", "a.txt");
}

async function extract(
  format: "zip" | "tar",
  sync: boolean,
  bytes: Uint8Array,
  into: string,
  options: ExtractToOptions = {}
): Promise<void> {
  const archive =
    format === "zip"
      ? Archive.ArchiveFile.fromBuffer(bytes)
      : Archive.ArchiveFile.fromBuffer(bytes, { format: "tar" });
  if (sync) {
    archive.extractToSync(into, options);
  } else {
    await archive.extractTo(into, options);
  }
}

/** What is in the directory, as names below it. */
function contents(root: string): string[] {
  return readdirSync(root, { recursive: true }).map(String).sort();
}

for (const sync of [false, true]) {
  describe(sync ? "sync" : "async", () => {
    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("../escaped.txt", "x"))],
      ["tar", tarWithTraversal]
    ] as const)("%s: a name leaving the directory writes nothing", async (format, build) => {
      const out = target();
      await expect(extract(format, sync, await build(), out)).rejects.toThrow(
        /Path traversal detected: \.\.\/escaped\.txt/
      );
      expect(contents(out)).toEqual([]);
      expect(existsSync(path.join(out, "..", "escaped.txt"))).toBe(false);
    });

    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("../escaped.txt", "x"))],
      ["tar", tarWithTraversal]
    ] as const)(
      "%s: a name leaving the directory is not refused when filtered out",
      async (format, build) => {
        const out = target();
        await extract(format, sync, await build(), out, { filter: name => name === "first.txt" });
        expect(contents(out)).toEqual(["first.txt"]);
      }
    );

    it.each([
      ["zip", zip(z => z.add("d/f.txt", "1").addSymlink("l", "d/f.txt"))],
      ["tar", tar(t => t.add("d/f.txt", "1").addSymlink("l", "d/f.txt"))]
    ] as const)('%s: an entry "skip" leaves counts as extracted', async (format, build) => {
      const out = target();
      const bytes = await build();
      await extract(format, sync, bytes, out);
      const progress: ExtractProgress[] = [];
      await extract(format, sync, bytes, out, {
        overwrite: "skip",
        onProgress: p => progress.push({ ...p })
      });
      expect(progress.map(p => p.currentEntry)).toEqual(["d/f.txt", "l"]);
      expect(progress.at(-1)).toMatchObject({
        extractedEntries: 2,
        totalEntries: 2,
        bytesWritten: 0
      });
    });

    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("out/x.txt", "x"))],
      ["tar", tar(t => t.add("first.txt", "1").add("out/x.txt", "x"))]
    ] as const)("%s: a path through a link already there writes nothing", async (format, build) => {
      const root = target();
      const outside = path.join(root, "..", "outside");
      mkdirSync(outside);
      symlinkSync(outside, path.join(root, "out"), "junction");
      await expect(extract(format, sync, await build(), root)).rejects.toThrow(
        /"out" is a symbolic link/
      );
      expect(contents(root)).toEqual(["out"]);
      expect(readdirSync(outside)).toEqual([]);
    });

    it('zip: an existing file overwrite: "error" refuses writes nothing', async () => {
      const out = target();
      writeFileSync(path.join(out, "z.txt"), "ORIGINAL");
      const bytes = await zip(z => z.add("a.txt", "1").add("z.txt", "2"))();
      await expect(extract("zip", sync, bytes, out)).rejects.toThrow(/File already exists/);
      expect(contents(out)).toEqual(["z.txt"]);
    });

    it('zip: two entries with one name under overwrite: "error" write nothing', async () => {
      const out = target();
      await expect(extract("zip", sync, await zipWithDuplicateName(), out)).rejects.toThrow(
        /File already exists: .*a\.txt/
      );
      expect(contents(out)).toEqual([]);
    });

    it('tar: overwrite: "error" is refused before writing too', async () => {
      const out = target();
      writeFileSync(path.join(out, "z.txt"), "ORIGINAL");
      const bytes = await tar(t => t.add("a.txt", "1").add("z.txt", "2"))();
      await expect(extract("tar", sync, bytes, out, { overwrite: "error" })).rejects.toBeInstanceOf(
        ArchiveError
      );
      expect(contents(out)).toEqual(["z.txt"]);
    });

    it.skipIf(process.platform === "win32").each([
      ["zip", zip(z => z.add("first.txt", "1").addSymlink("a", "sub").add("a/b.txt", "x"))],
      ["tar", tar(t => t.add("first.txt", "1").addSymlink("a", "sub").add("a/b.txt", "x"))]
    ] as const)(
      "%s: an entry below the archive's own link writes nothing",
      async (format, build) => {
        const out = target();
        await expect(extract(format, sync, await build(), out)).rejects.toThrow(
          /"a" is a symbolic link/
        );
        expect(contents(out)).toEqual([]);
      }
    );

    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("a", "2").add("a/b.txt", "3"))],
      ["tar", tar(t => t.add("first.txt", "1").add("a", "2").add("a/b.txt", "3"))],
      ["tar", tar(t => t.add("first.txt", "1").add("a/b.txt", "3").add("a", "2"))]
    ] as const)(
      "%s: a path the archive needs as both a file and a directory writes nothing",
      async (format, build) => {
        const out = target();
        await expect(extract(format, sync, await build(), out)).rejects.toThrow(
          /Path conflict: .*"a" is both a file and a directory/
        );
        expect(contents(out)).toEqual([]);
      }
    );

    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("b/x.txt", "2"))],
      ["tar", tar(t => t.add("first.txt", "1").addDirectory("b"))]
    ] as const)("%s: a file where a directory goes writes nothing", async (format, build) => {
      const out = target();
      writeFileSync(path.join(out, "b"), "FILE");
      await expect(extract(format, sync, await build(), out)).rejects.toThrow(
        /Path conflict: .*"b" is not a directory/
      );
      expect(contents(out)).toEqual(["b"]);
    });

    it.each([
      ["zip", zip(z => z.add("first.txt", "1").add("d", "2"))],
      ["tar", tar(t => t.add("first.txt", "1").add("d", "2"))]
    ] as const)("%s: a directory where a file goes writes nothing", async (format, build) => {
      const out = target();
      mkdirSync(path.join(out, "d"));
      await expect(
        extract(format, sync, await build(), out, { overwrite: "overwrite" })
      ).rejects.toThrow(/Path conflict: d \("d" is a directory\)/);
      expect(contents(out)).toEqual(["d"]);

      // "skip" leaves what is there, whatever it is.
      await extract(format, sync, await build(), out, { overwrite: "skip" });
      expect(contents(out)).toEqual(["d", "first.txt"]);
    });

    it.each([
      ["zip", (modTime: Date) => zip(z => z.add("first.txt", "1").add("d", "2", { modTime }))],
      ["tar", (mtime: Date) => tar(t => t.add("first.txt", "1").add("d", "2", { mtime }))]
    ] as const)(
      '%s: "newer" refuses only an entry that would replace a directory',
      async (format, build) => {
        const out = target();
        mkdirSync(path.join(out, "d"));
        const older = await build(new Date("2000-01-01T00:00:00Z"))();
        await extract(format, sync, older, out, { overwrite: "newer" });
        expect(contents(out)).toEqual(["d", "first.txt"]);

        const newer = await build(new Date(Date.now() + 86_400_000))();
        rmSync(path.join(out, "first.txt"));
        await expect(extract(format, sync, newer, out, { overwrite: "newer" })).rejects.toThrow(
          /Path conflict: d \("d" is a directory\)/
        );
        expect(contents(out)).toEqual(["d"]);
      }
    );

    it('zip: "newer" decides for each of two entries with one name', async () => {
      const out = target();
      mkdirSync(path.join(out, "d"));
      const zip = await Archive.createZip()
        .add("first.txt", "1")
        .add("d", "older", { modTime: new Date("2000-01-01T00:00:00") })
        .add("e", "newer", { modTime: new Date(Date.now() + 86_400_000) })
        .toBuffer();
      await expect(
        extract("zip", sync, renameZipEntry(zip, "e", "d"), out, { overwrite: "newer" })
      ).rejects.toThrow(/Path conflict: d \("d" is a directory\)/);
      expect(contents(out)).toEqual(["d"]);
    });

    it.skipIf(process.platform === "win32" || process.getuid?.() === 0)(
      'tar: "newer" does not read an entry it leaves',
      async () => {
        const out = target();
        writeFileSync(path.join(out, "f.txt"), "KEPT");
        const source = path.join(out, "..", "source.txt");
        writeFileSync(source, "x");
        utimesSync(source, new Date("2000-01-01Z"), new Date("2000-01-01Z"));
        const archive = new Archive.ArchiveFile({ format: "tar" }).addFile(source, {
          name: "f.txt"
        });
        // Its time can be read, its content cannot.
        chmodSync(source, 0o000);
        try {
          await (sync
            ? archive.extractToSync(out, { overwrite: "newer" })
            : archive.extractTo(out, { overwrite: "newer" }));
        } finally {
          chmodSync(source, 0o644);
        }
        expect(readFileSync(path.join(out, "f.txt"), "utf8")).toBe("KEPT");
      }
    );

    it.each(["posix", "safe"] as const)(
      "zip: a directory added under path mode %s stays a directory",
      async mode => {
        const out = target();
        const bytes = await Archive.createZip({ path: { mode } })
          .addDirectory("d")
          .add("d/f.txt", "x")
          .toBuffer();
        await extract("zip", sync, bytes, out);
        expect(readFileSync(path.join(out, "d", "f.txt"), "utf8")).toBe("x");
      }
    );

    it('tar: "skip" does not read an entry it leaves', async () => {
      const out = target();
      writeFileSync(path.join(out, "f.txt"), "KEPT");
      const source = path.join(out, "..", "source.txt");
      writeFileSync(source, "x");
      const archive = new Archive.ArchiveFile({ format: "tar" }).addFile(source, { name: "f.txt" });
      rmSync(source);
      await (sync
        ? archive.extractToSync(out, { overwrite: "skip" })
        : archive.extractTo(out, { overwrite: "skip" }));
      expect(readFileSync(path.join(out, "f.txt"), "utf8")).toBe("KEPT");
    });

    it.skipIf(process.platform === "win32")(
      'tar: "skip" does not read an entry it leaves at a dangling link',
      async () => {
        const out = target();
        symlinkSync("nowhere", path.join(out, "f.txt"));
        const source = path.join(out, "..", "source.txt");
        writeFileSync(source, "x");
        const archive = new Archive.ArchiveFile({ format: "tar" }).addFile(source, {
          name: "f.txt"
        });
        rmSync(source);
        await (sync
          ? archive.extractToSync(out, { overwrite: "skip" })
          : archive.extractTo(out, { overwrite: "skip" }));
        expect(readlinkSync(path.join(out, "f.txt"))).toBe("nowhere");
      }
    );

    it.runIf(foldsCase)(
      'zip: "newer" compares with what an entry of a folded name wrote',
      async () => {
        const out = target();
        writeFileSync(path.join(out, "a.txt"), "OLDEST");
        utimesSync(path.join(out, "a.txt"), new Date("2000-01-01Z"), new Date("2000-01-01Z"));
        const zip = await Archive.createZip()
          .add("A.txt", "NEWEST", { modTime: new Date("2020-01-01T00:00:00") })
          .add("a.txt", "MIDDLE", { modTime: new Date("2010-01-01T00:00:00") })
          .toBuffer();
        await extract("zip", sync, zip, out, { overwrite: "newer" });
        expect(readFileSync(path.join(out, "a.txt"), "utf8")).toBe("NEWEST");
      }
    );

    it.skipIf(process.platform === "win32" || process.getuid?.() === 0).each([
      [
        "zip",
        // The default path mode: "posix" drops a directory name's trailing slash.
        () =>
          Archive.createZip()
            .addDirectory("ro", { mode: 0o555 })
            .add("ro/run.sh", "x", { mode: 0o6755 })
            .toBuffer()
      ],
      [
        "tar",
        tar(t => t.addDirectory("ro", { mode: 0o555 }).add("ro/run.sh", "x", { mode: 0o6755 }))
      ]
    ] as const)(
      "%s: modes are applied without setuid, a directory's after what is below it is written",
      async (format, build) => {
        const out = target();
        await extract(format, sync, await build(), out);
        expect(statSync(path.join(out, "ro")).mode & 0o777).toBe(0o555);
        // Setuid and setgid are not applied.
        expect(statSync(path.join(out, "ro", "run.sh")).mode & 0o7777).toBe(0o755);
        chmodSync(path.join(out, "ro"), 0o755);
      }
    );

    // Each mode twice: the second of a kind is written once the umask's effect on it is known.
    const modes = [0o644, 0o755, 0o666, 0o777, 0o600, 0o640, 0o644, 0o666];
    it.skipIf(process.platform === "win32").each([
      ["zip", zip(z => modes.forEach((mode, i) => z.add(`f${i}`, "x", { mode })))],
      ["tar", tar(t => modes.forEach((mode, i) => t.add(`f${i}`, "x", { mode })))]
    ] as const)("%s: a file has its mode whatever the umask removes", async (format, build) => {
      const out = target();
      await extract(format, sync, await build(), out);
      expect(modes.map((_, i) => statSync(path.join(out, `f${i}`)).mode & 0o777)).toEqual(modes);
    });

    it.runIf(canSetDefaultAcl).each([
      ["zip", zip(z => z.add("a/x", "x", { mode: 0o755 }).add("b/y", "x", { mode: 0o755 }))],
      ["tar", tar(t => t.add("a/x", "x", { mode: 0o755 }).add("b/y", "x", { mode: 0o755 }))]
    ] as const)(
      "%s: a mode is right in a directory whose default ACL masks it",
      async (format, build) => {
        const out = target();
        mkdirSync(path.join(out, "b"));
        expect(setMaskingDefaultAcl(path.join(out, "b"))).toBe(true);
        await extract(format, sync, await build(), out);
        expect(statSync(path.join(out, "a", "x")).mode & 0o777).toBe(0o755);
        expect(statSync(path.join(out, "b", "y")).mode & 0o777).toBe(0o755);
      }
    );

    it.skipIf(process.platform === "win32").each([
      ["zip", zip(z => z.add("same", "x", { mode: 0o644 }).add("other", "x", { mode: 0o755 }))],
      ["tar", tar(t => t.add("same", "x", { mode: 0o644 }).add("other", "x", { mode: 0o755 }))]
    ] as const)("%s: a file written over gets the entry's mode", async (format, build) => {
      const out = target();
      for (const name of ["same", "other"]) {
        writeFileSync(path.join(out, name), "OLD");
        // Sticky, which a write leaves where the kernel clears setuid: the entry's mode has
        // none, so it is cleared.
        chmodSync(path.join(out, name), 0o1644);
      }
      await extract(format, sync, await build(), out, { overwrite: "overwrite" });
      expect(statSync(path.join(out, "same")).mode & 0o7777).toBe(0o644);
      expect(statSync(path.join(out, "other")).mode & 0o7777).toBe(0o755);
    });

    it.each([
      ["zip", zip(() => {})],
      ["tar", tar(() => {})]
    ] as const)("%s: an empty archive leaves the target directory", async (format, build) => {
      const out = path.join(target(), "new");
      await extract(format, sync, await build(), out);
      expect(contents(out)).toEqual([]);
    });

    it.each([
      [
        "zip",
        async () => {
          const bytes = new Uint8Array(await Archive.createZip().add("Xabs.txt", "x").toBuffer());
          return renameZipEntry(bytes, "Xabs.txt", "/abs.txt");
        }
      ],
      [
        "tar",
        async () =>
          editTarHeader(
            await Archive.createTar().add("Xabs.txt", "x").toBuffer(),
            "Xabs.txt",
            header => setTarName(header, "/")
          )
      ]
    ] as const)("%s: an absolute name is extracted below the directory", async (format, build) => {
      const out = target();
      await extract(format, sync, await build(), out);
      expect(readFileSync(path.join(out, "abs.txt"), "utf8")).toBe("x");
    });
  });
}
