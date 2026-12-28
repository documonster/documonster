/**
 * TAR entries beyond files and directories on extraction: a symbolic link is created under
 * the same rules as a ZIP's, a hard link becomes a second name for a member already written,
 * and a device or FIFO is reported — all three used to become empty files. A type nothing
 * recognises is a regular file, as POSIX reads it.
 */
import {
  existsSync,
  linkSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readlinkSync,
  realpathSync,
  rmSync,
  statSync,
  writeFileSync
} from "node:fs";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { Archive } from "@archive";
import type { ArchiveWarning, ExtractToOptions } from "@archive";
import { editTarHeader, setTarType } from "@archive/__tests__/fs/tar-bytes.helpers";
import { useFs } from "@utils/fs";
import { afterAll, describe, expect, it } from "vitest";

const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-tar-links-")));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

let n = 0;
function target(): string {
  const t = path.join(dir, `case-${n++}`, "out");
  mkdirSync(t, { recursive: true });
  return t;
}

/** What is in the directory, as names below it. */
function contents(root: string): string[] {
  return fs.readdirSync(root, { recursive: true }).map(String).sort();
}

type Tar = ReturnType<typeof Archive.createTar>;
type Extract = (tar: Tar, into: string, options?: ExtractToOptions) => Promise<ArchiveWarning[]>;

function hardLink(tar: Tar, name: string, linkname: string): Tar {
  return tar.add(name, new Uint8Array(0), { type: Archive.TarType.HARD_LINK, linkname });
}

const modes: Array<[string, Extract]> = [
  [
    "async",
    async (tar, into, options) => {
      const warnings: ArchiveWarning[] = [];
      await Archive.ArchiveFile.fromBuffer(await tar.toBuffer(), { format: "tar" }).extractTo(
        into,
        { onWarning: w => warnings.push(w), ...options }
      );
      return warnings;
    }
  ],
  [
    "sync",
    async (tar, into, options) => {
      const warnings: ArchiveWarning[] = [];
      Archive.ArchiveFile.fromBuffer(await tar.toBuffer(), { format: "tar" }).extractToSync(into, {
        onWarning: w => warnings.push(w),
        ...options
      });
      return warnings;
    }
  ]
];

for (const [mode, extract] of modes) {
  describe(`TAR link entries (${mode})`, () => {
    it("makes a hard link a second name for the member it names", async () => {
      const out = target();
      const warnings = await extract(
        hardLink(Archive.createTar().add("dir/f.txt", "shared"), "h.txt", "dir/f.txt"),
        out
      );
      expect(warnings).toEqual([]);
      expect(readFileSync(path.join(out, "h.txt"), "utf8")).toBe("shared");
      expect(statSync(path.join(out, "h.txt")).ino).toBe(statSync(path.join(out, "dir/f.txt")).ino);

      // TAR overwrites by default: a second extraction replaces the name, not the content.
      await extract(
        hardLink(Archive.createTar().add("dir/f.txt", "shared"), "h.txt", "dir/f.txt"),
        out
      );
      expect(statSync(path.join(out, "h.txt")).ino).toBe(statSync(path.join(out, "dir/f.txt")).ino);
    });

    it.each([
      ["../outside.txt", "not a member path"],
      ["/etc/hosts", "is not one of the archive's files"],
      ["s/../f.txt", "not a member path"],
      ["h.txt", "not another member"],
      ["", "not another member"]
    ])("refuses a hard link to %j", async (linkname, reason) => {
      const out = target();
      writeFileSync(path.join(out, "..", "outside.txt"), "OUTSIDE");
      const warnings = await extract(
        hardLink(Archive.createTar().add("f.txt", "x"), "h.txt", linkname),
        out
      );
      expect(warnings.map(w => w.message)).toEqual([expect.stringContaining(reason)]);
      expect(existsSync(path.join(out, "h.txt"))).toBe(false);
    });

    it("refuses a hard link to anything but a file the archive extracts", async () => {
      const out = target();
      writeFileSync(path.join(out, "already-there.txt"), "NOT FROM THE ARCHIVE");
      const tar = Archive.createTar().addDirectory("d").add("skipped.txt", "x");
      hardLink(tar, "h1", "missing.txt");
      hardLink(tar, "h2", "d");
      hardLink(tar, "h3", "already-there.txt");
      hardLink(tar, "h4", "skipped.txt");
      const warnings = await extract(tar, out, { filter: name => name !== "skipped.txt" });
      expect(warnings.map(w => [w.entryPath, w.message])).toEqual(
        ["h1", "h2", "h3", "h4"].map(name => [
          name,
          expect.stringContaining("is not one of the archive's files")
        ])
      );
      expect(contents(out)).toEqual(["already-there.txt", "d"]);
    });

    it("links to the member as it is in the directory, when overwrite left it there", async () => {
      const out = target();
      writeFileSync(path.join(out, "f.txt"), "KEPT");
      const tar = hardLink(Archive.createTar().add("f.txt", "NEW"), "h.txt", "f.txt");
      expect(await extract(tar, out, { overwrite: "skip" })).toEqual([]);
      expect(readFileSync(path.join(out, "h.txt"), "utf8")).toBe("KEPT");
      expect(statSync(path.join(out, "h.txt")).ino).toBe(statSync(path.join(out, "f.txt")).ino);
    });

    it("links to another hard link, and leaves nothing behind when re-extracted", async () => {
      const out = target();
      const tar = (): Tar => {
        const t = Archive.createTar().add("f.txt", "x");
        return hardLink(hardLink(t, "h1", "f.txt"), "h2", "h1");
      };
      expect(await extract(tar(), out)).toEqual([]);
      expect(await extract(tar(), out)).toEqual([]);
      const ino = statSync(path.join(out, "f.txt")).ino;
      expect([statSync(path.join(out, "h1")).ino, statSync(path.join(out, "h2")).ino]).toEqual([
        ino,
        ino
      ]);
      expect(contents(out)).toEqual(["f.txt", "h1", "h2"]);
    });

    it("reads a hard link's absolute target as below the directory, as a member's name", async () => {
      const out = target();
      const warnings = await extract(
        hardLink(Archive.createTar().add("f.txt", "x"), "h.txt", "/f.txt"),
        out
      );
      expect(warnings).toEqual([]);
      expect(statSync(path.join(out, "h.txt")).ino).toBe(statSync(path.join(out, "f.txt")).ino);
    });

    it("refuses a hard link to a member after it, rather than to what is at its name", async () => {
      const out = target();
      writeFileSync(path.join(out, "h1"), "NOT FROM THE ARCHIVE");
      const tar = hardLink(
        hardLink(Archive.createTar().add("f.txt", "x"), "h2", "h1"),
        "h1",
        "f.txt"
      );
      const warnings = await extract(tar, out);
      expect(warnings.map(w => [w.entryPath, w.message])).toEqual([
        ["h2", expect.stringContaining("is not one of the archive's files before it")]
      ]);
      expect(existsSync(path.join(out, "h2"))).toBe(false);
      expect(statSync(path.join(out, "h1")).ino).toBe(statSync(path.join(out, "f.txt")).ino);
    });

    it("extracts a type it does not know as a regular file, as POSIX reads one", async () => {
      const out = target();
      const tar = editTarHeader(
        await Archive.createTar().add("vendor.bin", "payload").toBuffer(),
        "vendor.bin",
        header => setTarType(header, "Q")
      );
      const warnings: ArchiveWarning[] = [];
      const archive = Archive.ArchiveFile.fromBuffer(tar, { format: "tar" });
      const options = { onWarning: (w: ArchiveWarning) => warnings.push(w) };
      await (mode === "sync"
        ? archive.extractToSync(out, options)
        : archive.extractTo(out, options));
      expect(warnings).toEqual([]);
      expect(readFileSync(path.join(out, "vendor.bin"), "utf8")).toBe("payload");
    });

    it("replaces a file that a hard link also names, leaving the other name as it was", async () => {
      const out = target();
      const elsewhere = path.join(out, "..", "elsewhere.txt");
      writeFileSync(elsewhere, "ORIGINAL");
      linkSync(elsewhere, path.join(out, "f.txt"));
      await extract(Archive.createTar().add("f.txt", "NEW"), out);
      expect(readFileSync(path.join(out, "f.txt"), "utf8")).toBe("NEW");
      expect(readFileSync(elsewhere, "utf8")).toBe("ORIGINAL");

      // ZIP replaces the same way.
      const zipOut = target();
      const zipElsewhere = path.join(zipOut, "..", "elsewhere.txt");
      writeFileSync(zipElsewhere, "ORIGINAL");
      linkSync(zipElsewhere, path.join(zipOut, "f.txt"));
      const zip = Archive.ArchiveFile.fromBuffer(
        await Archive.createZip().add("f.txt", "NEW").toBuffer()
      );
      await (mode === "sync"
        ? zip.extractToSync(zipOut, { overwrite: "overwrite" })
        : zip.extractTo(zipOut, { overwrite: "overwrite" }));
      expect(readFileSync(path.join(zipOut, "f.txt"), "utf8")).toBe("NEW");
      expect(readFileSync(zipElsewhere, "utf8")).toBe("ORIGINAL");
    });

    it("reports a device or FIFO entry instead of writing an empty file", async () => {
      const out = target();
      const tar = Archive.createTar()
        .add("fifo", new Uint8Array(0), { type: Archive.TarType.FIFO })
        .add("tty", new Uint8Array(0), { type: Archive.TarType.CHAR_DEVICE });
      const warnings = await extract(tar, out);
      expect(warnings.map(w => w.entryPath)).toEqual(["fifo", "tty"]);
      expect(existsSync(path.join(out, "fifo"))).toBe(false);
      expect(existsSync(path.join(out, "tty"))).toBe(false);
    });

    describe.skipIf(process.platform === "win32")("symbolic links", () => {
      it("creates a symbolic link instead of an empty file", async () => {
        const out = target();
        const warnings = await extract(
          Archive.createTar().add("a/f.txt", "hello").addSymlink("l", "a/f.txt"),
          out
        );
        expect(warnings).toEqual([]);
        expect(readlinkSync(path.join(out, "l"))).toBe("a/f.txt");
        expect(readFileSync(path.join(out, "l"), "utf8")).toBe("hello");
      });

      it("skips links that could leave the directory, and all of them with createSymlinks: false", async () => {
        const out = target();
        const tar = (): Tar =>
          Archive.createTar().addSymlink("s", ".").addSymlink("up", "s/..").addSymlink("x", "..");
        const warnings = await extract(tar(), out);
        expect(warnings.map(w => w.entryPath)).toEqual(["up", "x"]);
        expect(lstatSync(path.join(out, "s")).isSymbolicLink()).toBe(true);
        expect(existsSync(path.join(out, "up"))).toBe(false);

        const off = target();
        expect(await extract(tar(), off, { createSymlinks: false })).toEqual([]);
        expect(existsSync(path.join(off, "s"))).toBe(false);
      });

      it("refuses a hard link to a symbolic link, whose text was checked for its own place", async () => {
        const out = target();
        const warnings = await extract(
          hardLink(Archive.createTar().addSymlink("d/l", ".."), "h", "d/l"),
          out
        );
        expect(warnings.map(w => w.message)).toEqual([
          expect.stringContaining('"d/l" is not one of the archive\'s files')
        ]);
        expect(existsSync(path.join(out, "h"))).toBe(false);
      });

      it("refuses a hard link that would be read through one of the archive's links", async () => {
        const out = target();
        mkdirSync(path.join(out, "sub"));
        writeFileSync(path.join(out, "sub", "f.txt"), "x");
        const warnings = await extract(
          hardLink(Archive.createTar().addSymlink("s", "sub"), "h.txt", "s/f.txt"),
          out
        );
        expect(warnings.map(w => w.entryPath)).toEqual(["h.txt"]);
        expect(existsSync(path.join(out, "h.txt"))).toBe(false);
      });

      it("replaces something at a name near the file system's length limit", async () => {
        const out = target();
        const name = "n".repeat(240);
        writeFileSync(path.join(out, name), "OLD");
        expect(await extract(Archive.createTar().addSymlink(name, "elsewhere"), out)).toEqual([]);
        expect(readlinkSync(path.join(out, name))).toBe("elsewhere");
        expect(contents(out)).toEqual([name]);
      });

      it("keeps what a link would replace when the link cannot be made", async () => {
        const out = target();
        writeFileSync(path.join(out, "f.txt"), "ORIGINAL");
        const refuse = (): never => {
          throw Object.assign(new Error("symlink refused"), { code: "EPERM" });
        };
        useFs(
          { ...fs, symlinkSync: refuse } as typeof fs,
          { ...fs.promises, symlink: async () => refuse() } as typeof fs.promises
        );
        try {
          const warnings = await extract(Archive.createTar().addSymlink("f.txt", "elsewhere"), out);
          expect(warnings.map(w => w.entryPath)).toEqual(["f.txt"]);
        } finally {
          useFs();
        }
        expect(readFileSync(path.join(out, "f.txt"), "utf8")).toBe("ORIGINAL");
        expect(contents(out)).toEqual(["f.txt"]);
      });
    });
  });
}
