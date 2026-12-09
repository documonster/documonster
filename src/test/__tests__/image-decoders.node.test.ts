import { createHash } from "node:crypto";
import { readdirSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { decodePngPixels } from "@archive/png-decode";
import { decodeTiff } from "@archive/tiff-decode";
import { decodeBmp } from "@utils/dib";
import { decodeJpeg } from "@utils/jpeg";
import { describe, expect, it } from "vitest";

const directory = fileURLToPath(new URL("../fixtures/images/", import.meta.url));
const expected = JSON.parse(readFileSync(`${directory}decoded.json`, "utf8")) as Record<
  string,
  { width: number; height: number; sha256: string } | null
>;

const decoders: Record<
  string,
  (bytes: Uint8Array) => { width: number; height: number; rgba: Uint8Array } | undefined
> = {
  png: decodePngPixels,
  jpg: decodeJpeg,
  bmp: decodeBmp,
  tif: decodeTiff
};

describe("image decoders", () => {
  const files = readdirSync(directory).filter(name => /\.(png|jpg|bmp|tif)$/.test(name));

  it("has an expectation for every fixture", () => {
    expect(files.sort()).toEqual(Object.keys(expected).sort());
  });

  for (const name of files) {
    it(`decodes ${name} to the pixels an independent decoder gives`, () => {
      const decode = decoders[name.split(".").pop()!]!;
      const pixels = decode(new Uint8Array(readFileSync(`${directory}${name}`)));
      const want = expected[name];
      if (want === null) {
        expect(pixels).toBeUndefined();
        return;
      }
      expect(pixels).toBeDefined();
      expect({
        width: pixels!.width,
        height: pixels!.height,
        sha256: createHash("sha256").update(pixels!.rgba).digest("hex")
      }).toEqual(want);
    });
  }
});
