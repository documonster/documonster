/**
 * TAR link entries on extraction: a symbolic link is created under the same rules as a ZIP's,
 * a hard link becomes a second name for a member already written, and an entry type that is
 * not a file system object an extraction makes (a device, a FIFO) is reported, not written
 * as an empty file — which is what all three used to become.
 */
import {
  existsSync,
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
import { tmpdir } from "node:os";
import path from "node:path";

import { Archive } from "@archive";
import type { ArchiveWarning, ExtractToOptions } from "@archive";
import { afterAll, describe, expect, it } from "vitest";

const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-tar-links-")));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

let n = 0;
function target(): string {
  const t = path.join(dir, `case-${n++}`, "out");
  mkdirSync(t, { recursive: true });
  return t;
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
      ["/etc/hosts", "not a member path"],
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

    it("refuses a hard link to a member that is not a regular file", async () => {
      const out = target();
      const warnings = await extract(
        hardLink(Archive.createTar().addDirectory("d"), "h.txt", "missing.txt"),
        out
      );
      expect(warnings.map(w => w.message)).toEqual([
        expect.stringContaining('"missing.txt" is not a regular file')
      ]);
      expect(existsSync(path.join(out, "h.txt"))).toBe(false);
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
          expect.stringContaining('"d/l" is not a regular file')
        ]);
        expect(existsSync(path.join(out, "h"))).toBe(false);
      });

      it("refuses a hard link that would be read through one of the archive's links", async () => {
        const out = target();
        mkdirSync(path.join(out, "sub"));
        writeFileSync(path.join(out, "sub", "f.txt"), "x");
        await expect(
          extract(hardLink(Archive.createTar().addSymlink("s", "sub"), "h.txt", "s/f.txt"), out)
        ).rejects.toThrow(/"s" is a symbolic link/);
        expect(existsSync(path.join(out, "s"))).toBe(false);
      });
    });
  });
}
