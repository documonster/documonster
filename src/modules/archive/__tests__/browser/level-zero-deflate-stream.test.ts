/**
 * `createDeflateStream({ level: 0 })` stores, in a browser as on Node and as `compress` and `compressSync` do. A
 * `CompressionStream` takes no level, so it compressed what the caller asked to store; level 0 is now written as
 * DEFLATE's stored blocks, emitted as the input arrives.
 */
import { Compression } from "@archive";
import { describe, expect, it } from "vitest";

function collect(codec: ReturnType<typeof Compression.createDeflateStream>, pieces: Uint8Array[]) {
  return new Promise<{ parts: Uint8Array[]; whole: Uint8Array }>((resolve, reject) => {
    const parts: Uint8Array[] = [];
    codec.on("data", (part: Uint8Array) => parts.push(part));
    codec.on("error", reject);
    codec.on("end", () => {
      const whole = new Uint8Array(parts.reduce((n, part) => n + part.length, 0));
      let at = 0;
      for (const part of parts) {
        whole.set(part, at);
        at += part.length;
      }
      resolve({ parts, whole });
    });
    for (const piece of pieces) {
      codec.write(piece);
    }
    codec.end();
  });
}

describe("a level-0 DEFLATE stream in a browser", () => {
  it("stores as the input arrives, and inflates back", async () => {
    const text = new TextEncoder().encode("compressible text ".repeat(4000));
    const pieces = [text.subarray(0, 30_000), text.subarray(30_000)];
    const { parts, whole } = await collect(Compression.createDeflateStream({ level: 0 }), pieces);
    // Stored blocks: the input and a few bytes of framing per block, not a compressed fraction of it.
    expect(whole.length).toBeGreaterThan(text.length);
    expect(whole.length).toBeLessThan(text.length + 64);
    // Emitted before the end, not held until it.
    expect(parts.length).toBeGreaterThan(1);
    expect(await Compression.inflate(whole)).toEqual(text);
  });
});
