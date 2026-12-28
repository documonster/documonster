/**
 * The extraction side of symbolic links (GHSA-4fcx-2j56-mrxw): a check on path text alone
 * accepted `s -> .` and `up -> s/..`, while the file system follows `s` before applying the
 * `..`, so `up` was the destination's parent — and a later extraction wrote through it. These
 * cases hold that nothing an extraction creates, and nothing it writes, leaves the destination.
 */
import {
  existsSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  readlinkSync,
  realpathSync,
  rmSync,
  symlinkSync,
  writeFileSync
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { Archive, ArchiveError } from "@archive";
import type { ArchiveWarning, ExtractToOptions } from "@archive";
import {
  createExtractGuard,
  linkTargetRefusal,
  writeEntryFile,
  writeEntryFileSync
} from "@archive/fs/extract-guard";
import { afterAll, beforeEach, describe, expect, it } from "vitest";

const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-symlink-extract-")));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

let n = 0;
/** A fresh `home/app/uploads` with marker files above it; returns the paths. */
function layout(): { home: string; app: string; uploads: string } {
  const home = path.join(dir, `case-${n++}`, "home");
  const app = path.join(home, "app");
  const uploads = path.join(app, "uploads");
  mkdirSync(uploads, { recursive: true });
  writeFileSync(path.join(home, "profile.txt"), "MARKER-GRANDPARENT");
  writeFileSync(path.join(app, "secret.txt"), "MARKER-PARENT");
  writeFileSync(path.join(app, "config.txt"), "ORIGINAL");
  return { home, app, uploads };
}

function isLink(p: string): boolean {
  try {
    return lstatSync(p).isSymbolicLink();
  } catch {
    return false;
  }
}

/** Every link below `root` resolves inside it. */
function expectLinksInside(root: string): void {
  const real = realpathSync(root);
  const walk = (d: string): void => {
    for (const name of readdirSync(d)) {
      const p = path.join(d, name);
      if (isLink(p)) {
        let resolved: string;
        try {
          resolved = realpathSync.native(p);
        } catch {
          continue; // dangling: it leads nowhere
        }
        expect(resolved === real || resolved.startsWith(real + path.sep), p).toBe(true);
      } else if (lstatSync(p).isDirectory()) {
        walk(p);
      }
    }
  };
  walk(root);
}

async function zip(
  build: (z: ReturnType<typeof Archive.createZip>) => unknown
): Promise<Uint8Array> {
  const z = Archive.createZip();
  build(z);
  return z.toBuffer();
}

type Extract = (bytes: Uint8Array, target: string, options?: ExtractToOptions) => Promise<void>;

const modes: Array<[string, Extract]> = [
  [
    "async",
    (bytes, target, options) => Archive.ArchiveFile.fromBuffer(bytes).extractTo(target, options)
  ],
  [
    "sync",
    async (bytes, target, options) =>
      Archive.ArchiveFile.fromBuffer(bytes).extractToSync(target, options)
  ]
];

describe.skipIf(process.platform === "win32")("extracting symbolic links", () => {
  for (const [mode, extract] of modes) {
    describe(mode, () => {
      let paths: ReturnType<typeof layout>;
      beforeEach(() => {
        paths = layout();
      });

      it("refuses a link whose '..' follows another link, and creates nothing outside", async () => {
        const warnings: ArchiveWarning[] = [];
        await extract(
          await zip(z =>
            z
              .add("payload.txt", "FROM-THE-ZIP")
              .addSymlink("s", ".")
              .addSymlink("up", "s/..")
              .addSymlink("top", "up/..")
              .addSymlink("up/planted.txt", "uploads/payload.txt")
          ),
          paths.uploads,
          { onWarning: w => warnings.push(w) }
        );
        expect(new Set(warnings.map(w => w.entryPath))).toEqual(new Set(["top", "up"]));
        expect(warnings[0]!.message).toContain('".." after a name');
        expect(isLink(path.join(paths.uploads, "s"))).toBe(true);
        expect(isLink(path.join(paths.uploads, "up"))).toBe(false);
        expect(existsSync(path.join(paths.app, "planted.txt"))).toBe(false);
        expectLinksInside(paths.uploads);
      });

      it("refuses to write through a link already in the destination", async () => {
        // What an affected release left behind.
        symlinkSync(".", path.join(paths.uploads, "s"));
        symlinkSync("s/..", path.join(paths.uploads, "up"));

        for (const [entry, options] of [
          ["up/new.txt", {}],
          ["up/config.txt", { overwrite: "overwrite" }],
          ["up/sub/deep.txt", {}]
        ] as const) {
          await expect(
            extract(await zip(z => z.add(entry, "WRITTEN")), paths.uploads, options)
          ).rejects.toThrow(/Path traversal detected: .*"up" is a symbolic link/);
        }
        await expect(
          extract(await zip(z => z.addDirectory("up/dir")), paths.uploads)
        ).rejects.toBeInstanceOf(ArchiveError);

        expect(existsSync(path.join(paths.app, "new.txt"))).toBe(false);
        expect(existsSync(path.join(paths.app, "sub"))).toBe(false);
        expect(existsSync(path.join(paths.app, "dir"))).toBe(false);
        expect(readFileSync(path.join(paths.app, "config.txt"), "utf8")).toBe("ORIGINAL");
      });

      it("replaces a link at an entry's own path instead of writing to what it points at", async () => {
        symlinkSync("../config.txt", path.join(paths.uploads, "existing.txt"));
        symlinkSync("../created-outside.txt", path.join(paths.uploads, "dangling.txt"));

        // A dangling link used to count as "nothing there", so even the default wrote through it.
        await expect(
          extract(await zip(z => z.add("dangling.txt", "X")), paths.uploads)
        ).rejects.toThrow(/File already exists/);
        expect(existsSync(path.join(paths.app, "created-outside.txt"))).toBe(false);

        // "skip" leaves a dangling link too, rather than writing through it.
        await extract(await zip(z => z.add("dangling.txt", "X")), paths.uploads, {
          overwrite: "skip"
        });
        expect(isLink(path.join(paths.uploads, "dangling.txt"))).toBe(true);
        expect(existsSync(path.join(paths.app, "created-outside.txt"))).toBe(false);

        await extract(
          await zip(z => z.add("existing.txt", "NEW").add("dangling.txt", "NEW")),
          paths.uploads,
          { overwrite: "overwrite" }
        );
        for (const name of ["existing.txt", "dangling.txt"]) {
          const p = path.join(paths.uploads, name);
          expect(isLink(p)).toBe(false);
          expect(readFileSync(p, "utf8")).toBe("NEW");
        }
        expect(readFileSync(path.join(paths.app, "config.txt"), "utf8")).toBe("ORIGINAL");
        expect(existsSync(path.join(paths.app, "created-outside.txt"))).toBe(false);
      });

      it("refuses an entry below a link the same archive creates", async () => {
        mkdirSync(path.join(paths.uploads, "sub"));
        await expect(
          extract(await zip(z => z.addSymlink("a", "sub").addSymlink("a/b", "x")), paths.uploads)
        ).rejects.toThrow(/"a" is a symbolic link/);
        expect(existsSync(path.join(paths.uploads, "sub", "b"))).toBe(false);
      });

      it("refuses a link that climbs above a destination reached through a link", async () => {
        const real = path.join(paths.app, "real");
        mkdirSync(real);
        const viaLink = path.join(paths.uploads, "..", "via");
        symlinkSync(real, viaLink);
        const warnings: ArchiveWarning[] = [];
        // As text `../via/x` is inside `.../via`; on disk `..` of `real` is `app`, so it is not.
        await extract(await zip(z => z.addSymlink("x", "../via/x")), viaLink, {
          onWarning: w => warnings.push(w)
        });
        expect(warnings[0]?.message).toContain("points outside extraction directory");
        expect(isLink(path.join(real, "x"))).toBe(false);
      });

      it("still extracts links that stay inside, and replaces them on overwrite", async () => {
        const archive = await zip(z =>
          z
            .add("a/b.txt", "hello")
            .addSymlink("l", "a/b.txt")
            .addSymlink("./dot", "a")
            .addSymlink("d/up", "../a/b.txt")
            .addSymlink("d/e/up2", "../../a")
            .addSymlink("abs", path.join(paths.uploads, "a", "b.txt"))
            .addSymlink("dangling", "missing.txt")
            .addSymlink("chain", "l")
        );
        const warnings: ArchiveWarning[] = [];
        await extract(archive, paths.uploads, { onWarning: w => warnings.push(w) });
        expect(warnings).toEqual([]);
        const at = (p: string): string => path.join(paths.uploads, p);
        expect(readFileSync(at("l"), "utf8")).toBe("hello");
        expect(readFileSync(at("dot/b.txt"), "utf8")).toBe("hello");
        expect(readFileSync(at("d/up"), "utf8")).toBe("hello");
        expect(readFileSync(at("d/e/up2/b.txt"), "utf8")).toBe("hello");
        expect(readFileSync(at("abs"), "utf8")).toBe("hello");
        expect(readFileSync(at("chain"), "utf8")).toBe("hello");
        expect(readlinkSync(at("dangling"))).toBe("missing.txt");

        await extract(archive, paths.uploads, { overwrite: "overwrite" });
        expect(readFileSync(at("l"), "utf8")).toBe("hello");
        expectLinksInside(paths.uploads);
      });
    });
  }

  it("TAR does not write through a link already in the destination", async () => {
    const paths = layout();
    symlinkSync(".", path.join(paths.uploads, "s"));
    symlinkSync("s/..", path.join(paths.uploads, "up"));
    const tarOf = (name: string): Promise<Uint8Array> =>
      Archive.createTar().add(name, "OVERWRITTEN-BY-TAR").toBuffer();

    for (const extract of [
      (b: Uint8Array) =>
        Archive.ArchiveFile.fromBuffer(b, { format: "tar" }).extractTo(paths.uploads),
      async (b: Uint8Array) =>
        Archive.ArchiveFile.fromBuffer(b, { format: "tar" }).extractToSync(paths.uploads)
    ]) {
      rmSync(path.join(paths.uploads, "secret.txt"), { force: true });
      symlinkSync("../secret.txt", path.join(paths.uploads, "secret.txt"));
      await expect(extract(await tarOf("up/secret.txt"))).rejects.toThrow(
        /"up" is a symbolic link/
      );
      // TAR overwrites by default: the link at the entry's path is replaced, not followed.
      await extract(await tarOf("secret.txt"));
      expect(isLink(path.join(paths.uploads, "secret.txt"))).toBe(false);
      expect(readFileSync(path.join(paths.app, "secret.txt"), "utf8")).toBe("MARKER-PARENT");
    }
  });
});

// A junction is a directory link Windows creates without privileges (and a plain symlink
// elsewhere), so this case also runs where the ones above are skipped.
describe("extracting through a directory link already in the destination", () => {
  it.each([
    [
      "zip",
      async () =>
        Archive.ArchiveFile.fromBuffer(
          await Archive.createZip().add("out/x.txt", "WRITTEN").toBuffer()
        )
    ],
    [
      "tar",
      async () =>
        Archive.ArchiveFile.fromBuffer(
          await Archive.createTar().add("out/x.txt", "WRITTEN").toBuffer(),
          { format: "tar" }
        )
    ]
  ] as const)("%s is refused and writes nothing outside", async (_format, open) => {
    const paths = layout();
    const outside = path.join(paths.app, "outside");
    mkdirSync(outside);
    symlinkSync(outside, path.join(paths.uploads, "out"), "junction");
    const archive = await open();
    await expect(archive.extractTo(paths.uploads)).rejects.toThrow(/"out" is a symbolic link/);
    expect(() => archive.extractToSync(paths.uploads)).toThrow(/"out" is a symbolic link/);
    expect(readdirSync(outside)).toEqual([]);
  });
});

describe("linkTargetRefusal", () => {
  const root = path.resolve("/dest");
  const guard = createExtractGuard(root);
  const at = (p: string): string => path.join(root, p);

  it.each([
    ["l", "a/b"],
    ["l", "./a"],
    ["l", "."],
    ["d/l", ".."],
    ["d/e/l", "../../a/b"],
    ["d/l", "../a/./b"],
    ["l", path.join(root, "a")]
  ])("accepts %s -> %s", (link, target) => {
    expect(linkTargetRefusal(guard, at(link), target)).toBeUndefined();
  });

  it.each([
    ["l", "..", "outside"],
    ["d/l", "../..", "outside"],
    ["d/l", "../../dest/a", "outside"],
    ["l", "/etc/passwd", "outside"],
    ["up", "s/..", "after a name"],
    ["l", "a/../b", "after a name"],
    ["d/l", "../a/..", "after a name"],
    ["l", `${root}/a/..`, "is absolute"]
  ])("refuses %s -> %s (%s)", (link, target, reason) => {
    expect(linkTargetRefusal(guard, at(link), target)).toContain(reason);
  });

  it.runIf(process.platform === "win32")("reads Windows targets as Windows does", () => {
    expect(linkTargetRefusal(guard, at("l"), "C:foo")).toContain("drive's current directory");
    expect(linkTargetRefusal(guard, at("up"), "s\\..")).toContain("after a name");
    expect(linkTargetRefusal(guard, at("d\\l"), "..\\a")).toBeUndefined();
  });
});

describe.skipIf(process.platform === "win32")("writeEntryFile", () => {
  const data = new TextEncoder().encode("WRITTEN");

  it.each([false, true])(
    "never writes through what takes a path it creates (sync: %s)",
    async sync => {
      const dir = realpathSync(mkdtempSync(path.join(tmpdir(), "documonster-write-entry-")));
      const outside = path.join(dir, "outside.txt");
      const target = path.join(dir, "f.txt");
      // Taken by a dangling link after the path was planned as empty, and reported empty again.
      symlinkSync(outside, target);
      const write = sync
        ? async () => writeEntryFileSync(target, data, "create", () => "create")
        : () => writeEntryFile(target, data, "create", async () => "create");
      await expect(write()).rejects.toThrow(/was taken again while being written/);
      expect(existsSync(outside)).toBe(false);
      rmSync(dir, { recursive: true, force: true });
    }
  );
});
