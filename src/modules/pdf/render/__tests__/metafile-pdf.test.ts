import type { DrawPathCommand } from "@draw/types";
/**
 * A metafile's marks as content-stream operators: what the stream says, and that it stays bounded and valid for a
 * picture whose numbers are hostile.
 */
import { PdfContentStream } from "@pdf/core/pdf-stream";
import { FontManager } from "@pdf/font/font-manager";
import { imageExtensionOfMime } from "@pdf/render/embeddable-image";
import { drawMetafile } from "@pdf/render/metafile-pdf";
import type {
  MetafileClip,
  MetafileMark,
  MetafilePathMark,
  MetafilePicture
} from "@pdf/render/metafile/picture";
import { describe, expect, it } from "vitest";

function square(x: number, y: number, size: number): DrawPathCommand[] {
  return [
    { op: "move", x, y },
    { op: "line", x: x + size, y },
    { op: "line", x: x + size, y: y + size },
    { op: "line", x, y: y + size },
    { op: "close" }
  ];
}

function draw(marks: readonly MetafileMark[]): string {
  const picture: MetafilePicture = {
    bounds: { x: 0, y: 0, width: 100, height: 100 },
    marks,
    skipped: []
  };
  const stream = new PdfContentStream();
  drawMetafile(
    picture,
    { x: 0, y: 0, width: 100, height: 100 },
    { stream, fontManager: new FontManager(), alphaValues: new Set(), addImage: () => "Im1" }
  );
  return stream.toString();
}

const filled = (clip: readonly MetafileClip[], x: number): MetafilePathMark => ({
  kind: "path",
  commands: square(x, 0, 5),
  fill: { color: { r: 1, g: 0, b: 0 }, rule: "nonzero" },
  clip
});

describe("drawMetafile", () => {
  it("clips a run of marks that share a clip list once", () => {
    const clip: MetafileClip[] = [{ commands: square(0, 0, 50), rule: "nonzero" }];
    const other: MetafileClip[] = [{ commands: square(10, 10, 50), rule: "nonzero" }];
    const content = draw([filled(clip, 0), filled(clip, 10), filled(clip, 20), filled(other, 30)]);
    // The picture's own box, then one clip for the first three marks and one for the last.
    expect(content.match(/\bW\b/g)).toHaveLength(3);
  });

  it("writes a valid miter limit and leaves out a dash of no length", () => {
    const content = draw([
      {
        kind: "path",
        commands: square(0, 0, 10),
        stroke: {
          color: { r: 0, g: 0, b: 0 },
          width: 1,
          cap: "butt",
          join: "miter",
          miterLimit: Number.NaN,
          dash: [0, 0]
        },
        clip: []
      }
    ]);
    expect(content).not.toContain("NaN");
    expect(content).toMatch(/\b10 M\b/);
    expect(content).not.toMatch(/\] \S+ d\b/);
  });

  it("fills a gradient repeated past what a page can show with the average of its colours", () => {
    const content = draw([
      {
        kind: "path",
        commands: square(0, 0, 100),
        gradient: {
          kind: "linear",
          from: { x: 0, y: 0 },
          to: { x: 1e-9, y: 0 },
          stops: [
            { offset: 0, color: { r: 1, g: 0, b: 0 }, alpha: 1 },
            { offset: 1, color: { r: 0, g: 0, b: 1 }, alpha: 1 }
          ],
          wrap: "tile"
        },
        clip: []
      }
    ]);
    expect(content.length).toBeLessThan(2000);
    expect(content).toContain("0.5 0 0.5 rg");
  });

  it("draws a pattern's tiles by count at a coordinate where one more is no different", () => {
    const content = draw([
      {
        kind: "path",
        commands: square(0, 0, 8),
        pattern: {
          width: 1,
          height: 1,
          rgba: Uint8Array.of(0, 0, 0, 255),
          transform: { a: 1, b: 0, c: 0, d: 1, e: -(2 ** 54), f: 0 }
        },
        clip: []
      }
    ]);
    // 2^54 + 1 is 2^54: stepping the coordinate never reached the last tile.
    expect(content.match(/ Do\b/g)!.length).toBeLessThanOrEqual(64);
  });

  it("clips a clip of nothing with a path of no area, as a clip needs a path", () => {
    const content = draw([filled([{ commands: [], rule: "nonzero" }], 0)]);
    expect(content).toMatch(/0 0 0 0 re\s+W\s+n/);
    expect(content).not.toMatch(/q\s+W\s/);
  });

  it("puts a hatch's diagonals on the device grid wherever the shape ends", () => {
    const hatched = (size: number): string[] =>
      draw([
        {
          kind: "path",
          commands: square(0, 0, size),
          hatch: { color: { r: 0, g: 0, b: 0 }, lines: ["down"] },
          clip: []
        }
      ])
        .split("\n")
        .filter(line => line.endsWith(" m"));
    // The same lines start the hatch of a 13-unit square and of a 16-unit one.
    const small = hatched(13);
    expect(hatched(16).slice(0, small.length - 1)).toEqual(small.slice(0, -1));
  });

  it("draws a hatch only over the shape it fills", () => {
    const content = draw([
      {
        kind: "path",
        commands: square(0, 0, 16),
        hatch: { color: { r: 0, g: 0, b: 0 }, lines: ["horizontal"] },
        clip: []
      }
    ]);
    // The shape's three sides as the clip, then lines at 0.5, 8.5 and 16.5 at most — not every eight units down the
    // whole picture.
    expect(content.match(/ l\b/g)!.length).toBeLessThanOrEqual(6);
  });
});

describe("imageExtensionOfMime", () => {
  it("names a picture's format by its MIME type, Windows' bitmap types included", () => {
    expect(imageExtensionOfMime("image/x-ms-bmp")).toBe("bmp");
    expect(imageExtensionOfMime("image/bmp")).toBe("bmp");
    expect(imageExtensionOfMime("image/x-emf")).toBe("emf");
    expect(imageExtensionOfMime("image/TIFF")).toBe("tiff");
    expect(imageExtensionOfMime("text/plain")).toBeUndefined();
  });
});
