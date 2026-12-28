/**
 * An extraction the archive makes fail fails before it writes anything: a name that leaves the
 * directory, a path through a symbolic link (already there, or one the archive creates), and an
 * existing file `overwrite: "error"` refuses all used to be found only on reaching their entry,
 * after the entries before it had been written.
 */
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  realpathSync,
  rmSync,
  symlinkSync,
  writeFileSync
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { Archive, ArchiveError } from "@archive";
import { afterAll, describe, expect, it } from "vitest";

const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-extract-refusals-")));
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

/**
 * A TAR holding `first.txt` and then `../escaped.txt`, which the writer refuses to produce:
 * the second name is patched into the header and its checksum recomputed.
 */
async function tarWithTraversal(): Promise<Uint8Array> {
  const bytes = new Uint8Array(
    await Archive.createTar().add("first.txt", "1").add("XX/escaped.txt", "x").toBuffer()
  );
  const header = bytes.indexOf(0x58 /* X */, 512);
  bytes.set(new TextEncoder().encode("../"), header);
  const block = bytes.subarray(header, header + 512);
  block.fill(0x20, 148, 156);
  const sum = block.reduce((total, byte) => total + byte, 0);
  block.set(new TextEncoder().encode(sum.toString(8).padStart(6, "0") + "\0 "), 148);
  return bytes;
}

async function extract(
  format: "zip" | "tar",
  sync: boolean,
  bytes: Uint8Array,
  into: string,
  options: { overwrite?: "error" } = {}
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
  });
}
