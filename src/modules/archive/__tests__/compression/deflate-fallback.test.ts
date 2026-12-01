import { deflateRawSync, inflateRawSync } from "zlib";

import {
  inflateRaw,
  deflateRawStore,
  deflateRawCompressed,
  SyncDeflater
} from "@archive/compression/deflate-fallback";
import { describe, it, expect } from "vitest";

describe("DEFLATE Fallback", () => {
  describe("inflateRaw (decompression)", () => {
    it("should decompress data compressed with Node.js zlib", () => {
      const original = Buffer.from("Hello, World! This is a test string for compression.");
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should decompress empty data", () => {
      const original = Buffer.from("");
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(result.length).toBe(0);
    });

    it("should decompress single byte", () => {
      const original = Buffer.from("A");
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe("A");
    });

    it("should decompress repeated data (tests LZ77)", () => {
      const original = Buffer.from("ABCABCABCABCABCABCABCABCABCABC");
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should decompress large data", () => {
      const original = Buffer.from("x".repeat(10000) + "y".repeat(10000));
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should decompress binary data", () => {
      const original = Buffer.alloc(256);
      for (let i = 0; i < 256; i++) {
        original[i] = i;
      }
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    it("should decompress random binary data", () => {
      const original = Buffer.alloc(1000);
      for (let i = 0; i < 1000; i++) {
        original[i] = Math.floor(Math.random() * 256);
      }
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    // Edge cases for decompression
    it("should handle data with long back-references (distance up to 32768)", () => {
      // Create data that will have long distance references
      const pattern = "ABCDEFGHIJKLMNOP";
      const original = Buffer.from(pattern.repeat(2500)); // 40000 bytes
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should handle maximum length references (258 bytes)", () => {
      // Create data that will trigger maximum length matches
      const original = Buffer.from("X".repeat(300) + "Y".repeat(300) + "X".repeat(300));
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should decompress data with dynamic Huffman codes", () => {
      // Large varied data typically uses dynamic Huffman
      const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
      let data = "";
      for (let i = 0; i < 5000; i++) {
        data += chars[i % chars.length];
      }
      const original = Buffer.from(data);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(original.toString());
    });

    it("should handle data compressed with different compression levels", () => {
      const original = Buffer.from("Test data ".repeat(100));

      // Test with level 1 (fastest)
      const compressed1 = deflateRawSync(original, { level: 1 });
      expect(Buffer.from(inflateRaw(new Uint8Array(compressed1)))).toEqual(original);

      // Test with level 9 (best)
      const compressed9 = deflateRawSync(original, { level: 9 });
      expect(Buffer.from(inflateRaw(new Uint8Array(compressed9)))).toEqual(original);
    });

    it("should handle data with all zero bytes", () => {
      const original = Buffer.alloc(10000, 0);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    it("should handle data with all 0xFF bytes", () => {
      const original = Buffer.alloc(10000, 0xff);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    it("should handle alternating byte patterns", () => {
      const original = Buffer.alloc(10000);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 2 === 0 ? 0xaa : 0x55;
      }
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    it("should handle UTF-8 encoded text with multibyte characters", () => {
      const original = Buffer.from("你好世界！Hello 世界 🌍🎉 émojis et accénts");
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString("utf8")).toBe(original.toString("utf8"));
    });

    it("should handle exactly 65535 bytes (max stored block size)", () => {
      const original = Buffer.alloc(65535, 0x42);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });

    it("should handle data just over 65535 bytes", () => {
      const original = Buffer.alloc(65536, 0x42);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result)).toEqual(original);
    });
  });

  describe("deflateRawStore (STORE mode compression)", () => {
    it("should create valid DEFLATE STORE data", () => {
      const original = new Uint8Array([1, 2, 3, 4, 5]);
      const compressed = deflateRawStore(original);

      // Decompress with Node.js zlib
      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle empty data", () => {
      const original = new Uint8Array([]);
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(result.length).toBe(0);
    });

    it("should handle large data (multiple blocks)", () => {
      // Create data larger than 65535 bytes (max block size)
      const original = new Uint8Array(70000);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should be decompressable by our inflateRaw", () => {
      const original = new Uint8Array([72, 101, 108, 108, 111]); // "Hello"
      const compressed = deflateRawStore(original);

      const result = inflateRaw(compressed);

      expect(result).toEqual(original);
    });

    // Edge cases for STORE mode
    it("should handle exactly 65535 bytes (single max block)", () => {
      const original = new Uint8Array(65535);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle 65536 bytes (requires 2 blocks)", () => {
      const original = new Uint8Array(65536);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle 200000 bytes (multiple blocks)", () => {
      const original = new Uint8Array(200000);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle single byte", () => {
      const original = new Uint8Array([0x42]);
      const compressed = deflateRawStore(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });
  });

  describe("deflateRawCompressed (LZ77 + fixed Huffman)", () => {
    it("should create valid DEFLATE compressed data", () => {
      const original = new TextEncoder().encode("Hello, World! This is a test.");
      const compressed = deflateRawCompressed(original);

      // Decompress with Node.js zlib
      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle empty data", () => {
      const original = new Uint8Array([]);
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(result.length).toBe(0);
    });

    it("should compress repeated data efficiently", () => {
      // Use data larger than 100 bytes to trigger actual compression (not STORE mode)
      const original = new TextEncoder().encode("ABCABCABCABCABCABCABCABCABCABC".repeat(5));
      const compressed = deflateRawCompressed(original);

      // Verify decompression works
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Verify compression actually happened (compressed should be smaller)
      expect(compressed.length).toBeLessThan(original.length);
    });

    it("should handle all byte values", () => {
      const original = new Uint8Array(256);
      for (let i = 0; i < 256; i++) {
        original[i] = i;
      }
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should be decompressable by our inflateRaw", () => {
      const original = new TextEncoder().encode("Testing round-trip compression");
      const compressed = deflateRawCompressed(original);

      const result = inflateRaw(compressed);

      expect(new TextDecoder().decode(result)).toBe("Testing round-trip compression");
    });

    it("should handle large data", () => {
      const original = new TextEncoder().encode("Hello World! ".repeat(1000));
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    // Edge cases for LZ77 compression
    it("should handle data with varying match lengths", () => {
      // Create data with different repetition patterns
      let data = "";
      for (let len = 3; len <= 20; len++) {
        const pattern = "X".repeat(len);
        data += pattern + "Y" + pattern + "Z";
      }
      const original = new TextEncoder().encode(data.repeat(10));
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data with varying distances", () => {
      // Create data that will have various distance values
      let data = "";
      for (let i = 0; i < 100; i++) {
        data += "A".repeat(10) + "B".repeat((i % 50) + 1) + "A".repeat(10);
      }
      const original = new TextEncoder().encode(data);
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data with no repeating patterns (worst case)", () => {
      // Random-ish data with no patterns
      const original = new Uint8Array(500);
      for (let i = 0; i < original.length; i++) {
        original[i] = (i * 31 + 17) % 256;
      }
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data exactly at STORE mode threshold (99 bytes)", () => {
      const original = new TextEncoder().encode("X".repeat(99));
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data just above STORE mode threshold (100 bytes)", () => {
      const original = new TextEncoder().encode("X".repeat(100));
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle long runs of single character", () => {
      const original = new TextEncoder().encode("A".repeat(50000));
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Should achieve good compression
      expect(compressed.length).toBeLessThan(original.length / 10);
    });
  });

  describe("round-trip (compress then decompress)", () => {
    it("should round-trip with STORE mode", () => {
      const original = new TextEncoder().encode("Test data for round-trip");
      const compressed = deflateRawStore(original);
      const result = inflateRaw(compressed);

      expect(result).toEqual(original);
    });

    it("should round-trip with LZ77 compression", () => {
      const original = new TextEncoder().encode("Repeated text repeated text repeated text");
      const compressed = deflateRawCompressed(original);
      const result = inflateRaw(compressed);

      expect(result).toEqual(original);
    });

    it("should round-trip binary data", () => {
      const original = new Uint8Array(500);
      for (let i = 0; i < original.length; i++) {
        original[i] = (i * 7 + 13) % 256;
      }

      const compressedStore = deflateRawStore(original);
      const resultStore = inflateRaw(compressedStore);
      expect(resultStore).toEqual(original);

      const compressedLZ = deflateRawCompressed(original);
      const resultLZ = inflateRaw(compressedLZ);
      expect(resultLZ).toEqual(original);
    });

    // Additional round-trip edge cases
    it("should round-trip large binary data", () => {
      const original = new Uint8Array(100000);
      for (let i = 0; i < original.length; i++) {
        original[i] = (i * 13 + 7) % 256;
      }

      const compressed = deflateRawCompressed(original);
      const result = inflateRaw(compressed);

      expect(result).toEqual(original);
    });

    it("should round-trip data with all byte values repeated", () => {
      const original = new Uint8Array(256 * 10);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }

      const compressed = deflateRawCompressed(original);
      const result = inflateRaw(compressed);

      expect(result).toEqual(original);
    });

    it("should round-trip UTF-8 text", () => {
      const text = "Hello 世界! Привет мир! 🌍🎉 Ñoño señor";
      const original = new TextEncoder().encode(text.repeat(100));

      const compressed = deflateRawCompressed(original);
      const result = inflateRaw(compressed);

      expect(new TextDecoder().decode(result)).toBe(text.repeat(100));
    });
  });

  describe("interoperability with Node.js zlib", () => {
    /**
     * zlib rejects an incomplete Huffman code ("invalid literal/lengths set"), and so does every browser's
     * DecompressionStream. The length limiting that caps codes at 15 bits used to leave the code incomplete whenever
     * the tree came out deeper than that — a worksheet of a few MB was enough — and only this library's own lenient
     * inflater could read the result back. Fibonacci-weighted bytes force the deepest trees there are.
     */
    function fibonacciWeighted(symbols: number): Uint8Array {
      const fibonacci = [1, 1];
      while (fibonacci.length < symbols) {
        fibonacci.push(fibonacci[fibonacci.length - 1] + fibonacci[fibonacci.length - 2]);
      }
      let seed = 7;
      const random = () => (seed = (seed * 1103515245 + 12345) >>> 0) / 2 ** 32;
      // 400 000 bytes: the size is what the case needs, not slack — at 40 000 the literals left after
      // LZ77 no longer build a tree deeper than 15 bits at any level, and the repair goes untested.
      const total = fibonacci.reduce((x, y) => x + y, 0);
      const scale = 400_000 / total;
      const bytes: number[] = [];
      fibonacci.forEach((weight, symbol) => {
        for (let k = Math.max(1, Math.round(weight * scale)); k > 0; k--) {
          bytes.push(symbol * 6);
        }
      });
      for (let i = bytes.length - 1; i > 0; i--) {
        const j = Math.floor(random() * (i + 1));
        [bytes[i], bytes[j]] = [bytes[j], bytes[i]];
      }
      return Uint8Array.from(bytes);
    }

    // One case per input and level rather than one test over all twenty-four compressions: together they took
    // about 5 s on a quiet machine, which a loaded one stretched past the 30 s test timeout. Each is a fraction of
    // a second; the work is the same.
    const inputs: Array<[string, () => Uint8Array]> = [
      ["20 Fibonacci-weighted symbols", () => fibonacciWeighted(20)],
      ["30 Fibonacci-weighted symbols", () => fibonacciWeighted(30)],
      ["40 Fibonacci-weighted symbols", () => fibonacciWeighted(40)],
      // A worksheet: long repeated runs, which also stretches the length and distance trees.
      [
        "a worksheet",
        () =>
          new TextEncoder().encode(
            Array.from(
              { length: 60_000 },
              (_, i) => `<row r="${i}"><c r="A${i}" t="s"><v>${i % 997}</v></c></row>`
            ).join("")
          )
      ]
    ];
    const cases = inputs.flatMap(([name, make]) =>
      [1, 6, 9].map(level => [name, level, make] as const)
    );
    it.each(cases)(
      "produces codes zlib accepts when the Huffman tree is deeper than 15 bits (%s, level %i)",
      (_name, level, make) => {
        const input = make();
        const compressed = deflateRawCompressed(input, level);
        expect(Buffer.compare(inflateRawSync(compressed), Buffer.from(input))).toBe(0);
        const deflater = new SyncDeflater(level);
        const streamed = Buffer.concat([deflater.write(input), deflater.finish()]);
        expect(Buffer.compare(inflateRawSync(streamed), Buffer.from(input))).toBe(0);
      }
    );

    it("should decompress zlib output correctly for various data sizes", () => {
      const sizes = [1, 10, 100, 1000, 10000, 50000];

      for (const size of sizes) {
        const original = Buffer.alloc(size);
        for (let i = 0; i < size; i++) {
          original[i] = (i * 17 + 23) % 256;
        }

        const compressed = deflateRawSync(original);
        const result = inflateRaw(new Uint8Array(compressed));

        expect(Buffer.from(result)).toEqual(original);
      }
    });

    it("should produce output that zlib can decompress for various data sizes", () => {
      const sizes = [1, 10, 100, 1000, 10000, 50000];

      for (const size of sizes) {
        const original = new Uint8Array(size);
        for (let i = 0; i < size; i++) {
          original[i] = (i * 17 + 23) % 256;
        }

        // Test STORE mode
        const compressedStore = deflateRawStore(original);
        const resultStore = inflateRawSync(Buffer.from(compressedStore));
        expect(Buffer.from(resultStore)).toEqual(Buffer.from(original));

        // Test LZ77 mode (for sizes >= 100)
        const compressedLZ = deflateRawCompressed(original);
        const resultLZ = inflateRawSync(Buffer.from(compressedLZ));
        expect(Buffer.from(resultLZ)).toEqual(Buffer.from(original));
      }
    });

    it("should handle zlib compressed XML-like data (Excel use case)", () => {
      const xmlData = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>100</v></c>
      <c r="B2"><v>200</v></c>
    </row>
  </sheetData>
</worksheet>`.repeat(50);

      const original = Buffer.from(xmlData);
      const compressed = deflateRawSync(original);

      const result = inflateRaw(new Uint8Array(compressed));

      expect(Buffer.from(result).toString()).toBe(xmlData);
    });

    it("should compress XML-like data that zlib can decompress", () => {
      const xmlData = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`.repeat(20);

      const original = new TextEncoder().encode(xmlData);
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));

      expect(Buffer.from(result).toString()).toBe(xmlData);
    });
  });

  describe("error handling", () => {
    it("should throw on invalid block type", () => {
      // Create invalid DEFLATE data with block type 3 (reserved)
      const invalidData = new Uint8Array([0x07]); // BFINAL=1, BTYPE=11

      expect(() => inflateRaw(invalidData)).toThrow("Invalid DEFLATE block type");
    });

    it("should throw on truncated data", () => {
      const original = Buffer.from("Hello, World!");
      const compressed = deflateRawSync(original);

      // Truncate the compressed data
      const truncated = new Uint8Array(compressed.subarray(0, compressed.length - 5));

      expect(() => inflateRaw(truncated)).toThrow();
    });

    it("should throw on corrupted stored block length", () => {
      // Create a stored block with mismatched LEN/NLEN
      const invalidData = new Uint8Array([
        0x01, // BFINAL=1, BTYPE=00 (stored)
        0x05,
        0x00, // LEN = 5
        0x00,
        0x00 // NLEN should be 0xFFFA, but we use 0x0000
      ]);

      expect(() => inflateRaw(invalidData)).toThrow("Invalid stored block length");
    });

    /** A fixed-Huffman block (BFINAL=1, BTYPE=01) from Huffman codes written MSB-first. */
    function fixedBlock(codes: ReadonlyArray<readonly [code: number, bits: number]>): Uint8Array {
      const bits: number[] = [1, 1, 0];
      for (const [code, length] of codes) {
        for (let i = length - 1; i >= 0; i--) {
          bits.push((code >> i) & 1);
        }
      }
      const out = new Uint8Array(Math.ceil(bits.length / 8) + 4);
      bits.forEach((bit, i) => (out[i >> 3] |= bit << (i & 7)));
      return out;
    }
    const LITERAL_A: readonly [number, number] = [0x30 + 0x41, 8];
    const LENGTH_3: readonly [number, number] = [0b0000001, 7];

    // RFC 1951 §3.2.6: distance codes 30-31 and length codes 286-287 "will never actually
    // occur in the compressed data". Looking them up found no extra-bit count, the bit
    // counter became NaN, every later read returned without consuming input, and 80 bytes
    // of noise decoded until the output limit — 256 MiB in a PDF stream.
    it.each([30, 31])("rejects distance code %i", distCode => {
      const data = fixedBlock([LITERAL_A, LENGTH_3, [distCode, 5]]);
      expect(() => inflateRaw(data, 1 << 20)).toThrow("Invalid DEFLATE distance code");
    });

    it.each([286, 287])("rejects length code %i", symbol => {
      const data = fixedBlock([LITERAL_A, [0b11000000 + (symbol - 280), 8], [0, 5]]);
      expect(() => inflateRaw(data, 1 << 20)).toThrow("Invalid DEFLATE length code");
    });

    it("rejects a distance reaching back before the start of the output", () => {
      // Literal "A", then length 3 at distance 2 (code 1) with only one byte written.
      const data = fixedBlock([LITERAL_A, LENGTH_3, [1, 5], [0, 7]]);
      expect(() => inflateRaw(data, 1 << 20)).toThrow("Invalid DEFLATE distance too far back");
    });
  });

  describe("Dynamic Huffman encoding", () => {
    it("should produce smaller output than fixed Huffman for XML data", () => {
      const xmlData = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2"><v>100</v></c><c r="B2"><v>200</v></c></row>
  </sheetData>
</worksheet>`.repeat(50);

      const original = new TextEncoder().encode(xmlData);
      const dynamicCompressed = deflateRawCompressed(original);
      const zlibCompressed = deflateRawSync(Buffer.from(original), { level: 6 });

      // Verify correctness
      const result = inflateRawSync(Buffer.from(dynamicCompressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Dynamic Huffman should be in the same ballpark as zlib (within 2x)
      expect(dynamicCompressed.length).toBeLessThan(zlibCompressed.length * 2);

      // Dynamic Huffman should be significantly smaller than the original
      expect(dynamicCompressed.length).toBeLessThan(original.length * 0.3);
    });

    it("should decompress correctly via our own inflateRaw", () => {
      const data = "Hello World! ".repeat(500);
      const original = new TextEncoder().encode(data);
      const compressed = deflateRawCompressed(original);

      const result = inflateRaw(compressed);
      expect(new TextDecoder().decode(result)).toBe(data);
    });

    it("should handle data with highly skewed symbol frequencies", () => {
      // Mostly 'a' with occasional other chars — Dynamic Huffman excels here
      let text = "";
      for (let i = 0; i < 10000; i++) {
        text += i % 100 === 0 ? "xyz" : "a";
      }
      const original = new TextEncoder().encode(text);
      const compressed = deflateRawCompressed(original);

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Should compress very well
      expect(compressed.length).toBeLessThan(original.length * 0.1);
    });
  });

  describe("deflateRawCompressed level parameter", () => {
    it("should accept an optional level parameter", () => {
      const original = new TextEncoder().encode("Test data ".repeat(100));

      for (const level of [1, 3, 6, 9]) {
        const compressed = deflateRawCompressed(original, level);
        const result = inflateRawSync(Buffer.from(compressed));
        expect(Buffer.from(result)).toEqual(Buffer.from(original));
      }
    });

    it("should produce smaller output at higher levels", () => {
      const original = new TextEncoder().encode(
        "ABCDEFGHIJ".repeat(200) + "KLMNOPQRST".repeat(200)
      );

      const compressedL1 = deflateRawCompressed(original, 1);
      const compressedL9 = deflateRawCompressed(original, 9);

      // Both should decompress correctly
      expect(Buffer.from(inflateRawSync(Buffer.from(compressedL1)))).toEqual(Buffer.from(original));
      expect(Buffer.from(inflateRawSync(Buffer.from(compressedL9)))).toEqual(Buffer.from(original));

      // Higher level should produce equal or smaller output
      expect(compressedL9.length).toBeLessThanOrEqual(compressedL1.length);
    });
  });

  describe("SyncDeflater", () => {
    it("should produce valid DEFLATE output for a single chunk", () => {
      const deflater = new SyncDeflater(6);
      const original = new TextEncoder().encode("Hello World! ".repeat(100));

      const part1 = deflater.write(original);
      const part2 = deflater.finish();

      const compressed = new Uint8Array(part1.length + part2.length);
      compressed.set(part1);
      compressed.set(part2, part1.length);

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should produce valid DEFLATE output across multiple chunks", () => {
      const deflater = new SyncDeflater(6);
      const chunks = [
        new TextEncoder().encode("First chunk of data ".repeat(50)),
        new TextEncoder().encode("Second chunk of data ".repeat(50)),
        new TextEncoder().encode("Third chunk of data ".repeat(50))
      ];

      const fullOriginal = new Uint8Array(chunks.reduce((sum, c) => sum + c.length, 0));
      let offset = 0;
      for (const chunk of chunks) {
        fullOriginal.set(chunk, offset);
        offset += chunk.length;
      }

      const compressedParts: Uint8Array[] = [];
      for (const chunk of chunks) {
        const part = deflater.write(chunk);
        if (part.length > 0) {
          compressedParts.push(part);
        }
      }
      compressedParts.push(deflater.finish());

      const totalLen = compressedParts.reduce((sum, p) => sum + p.length, 0);
      const compressed = new Uint8Array(totalLen);
      let pos = 0;
      for (const p of compressedParts) {
        compressed.set(p, pos);
        pos += p.length;
      }

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(fullOriginal));
    });

    it("should respect compression level", () => {
      const original = new TextEncoder().encode("Test data for level testing. ".repeat(200));

      const compress = (level: number): Uint8Array => {
        const deflater = new SyncDeflater(level);
        const part1 = deflater.write(original);
        const part2 = deflater.finish();
        const result = new Uint8Array(part1.length + part2.length);
        result.set(part1);
        result.set(part2, part1.length);
        return result;
      };

      const compressedL1 = compress(1);
      const compressedL6 = compress(6);
      const compressedL9 = compress(9);

      // All should decompress correctly
      for (const compressed of [compressedL1, compressedL6, compressedL9]) {
        const result = inflateRawSync(Buffer.from(compressed));
        expect(Buffer.from(result)).toEqual(Buffer.from(original));
      }

      // Higher levels should produce smaller or equal output
      expect(compressedL9.length).toBeLessThanOrEqual(compressedL6.length);
      expect(compressedL6.length).toBeLessThanOrEqual(compressedL1.length);
    });

    it("should handle level=0 (store mode)", () => {
      const deflater = new SyncDeflater(0);
      const original = new TextEncoder().encode("Store mode test data ".repeat(50));

      const part1 = deflater.write(original);
      const part2 = deflater.finish();

      const compressed = new Uint8Array(part1.length + part2.length);
      compressed.set(part1);
      compressed.set(part2, part1.length);

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Store mode should be larger than original (overhead from block headers)
      expect(compressed.length).toBeGreaterThanOrEqual(original.length);
    });

    it("should handle empty write calls", () => {
      const deflater = new SyncDeflater(6);
      const result1 = deflater.write(new Uint8Array(0));
      expect(result1.length).toBe(0);

      const original = new TextEncoder().encode("Some data ".repeat(50));
      const part1 = deflater.write(original);
      const part2 = deflater.finish();

      const compressed = new Uint8Array(part1.length + part2.length);
      compressed.set(part1);
      compressed.set(part2, part1.length);

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should use Dynamic Huffman (BTYPE=2) for compressed blocks", () => {
      const deflater = new SyncDeflater(6);
      const original = new TextEncoder().encode("Test ".repeat(500));

      const part1 = deflater.write(original);
      // Check the first block header bits: BFINAL=0, BTYPE=10 (dynamic)
      // In LSB-first bit order: bits 0=BFINAL, bits 1-2=BTYPE
      // BFINAL=0, BTYPE=10 → binary 100 → first byte & 0x07 = 0x04
      expect(part1[0] & 0x07).toBe(0x04); // BFINAL=0, BTYPE=10

      deflater.finish();
    });

    it("should produce better compression than fixed Huffman for XML content", () => {
      const xmlData = `<?xml version="1.0"?>
<worksheet><sheetData>
  <row r="1"><c r="A1"><v>42</v></c></row>
</sheetData></worksheet>`.repeat(100);

      const original = new TextEncoder().encode(xmlData);

      // Dynamic Huffman SyncDeflater
      const dynamicDeflater = new SyncDeflater(6);
      const dp1 = dynamicDeflater.write(original);
      const dp2 = dynamicDeflater.finish();
      const dynamicSize = dp1.length + dp2.length;

      // Verify correctness
      const compressed = new Uint8Array(dynamicSize);
      compressed.set(dp1);
      compressed.set(dp2, dp1.length);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));

      // Should be significantly smaller than original
      expect(dynamicSize).toBeLessThan(original.length * 0.3);
    });
  });

  describe("edge cases for Dynamic Huffman", () => {
    it("should handle data that produces very deep Huffman trees (pathological frequencies)", () => {
      // Fibonacci-like frequencies: each symbol appears in fibonacci sequence
      // This can produce very deep trees that need length limiting
      const data: number[] = [];
      let a = 1;
      let b = 1;
      for (let sym = 0; sym < 50 && data.length < 50000; sym++) {
        for (let j = 0; j < a && data.length < 50000; j++) {
          data.push(sym & 0xff);
        }
        const temp = a + b;
        a = b;
        b = temp;
      }
      const original = new Uint8Array(data);
      const compressed = deflateRawCompressed(original);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data with only 1 unique byte value (single literal + EOB)", () => {
      const original = new Uint8Array(1000).fill(0x42);
      const compressed = deflateRawCompressed(original);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle data with all 256 byte values equally distributed", () => {
      const original = new Uint8Array(256 * 40);
      for (let i = 0; i < original.length; i++) {
        original[i] = i % 256;
      }
      const compressed = deflateRawCompressed(original);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle SyncDeflater with very small chunks (1-3 bytes)", () => {
      const deflater = new SyncDeflater(6);
      const chunks = [
        new Uint8Array([0x41]),
        new Uint8Array([0x42, 0x43]),
        new Uint8Array([0x44, 0x45, 0x46])
      ];

      const fullOriginal = new Uint8Array([0x41, 0x42, 0x43, 0x44, 0x45, 0x46]);

      const compressedParts: Uint8Array[] = [];
      for (const chunk of chunks) {
        const part = deflater.write(chunk);
        if (part.length > 0) {
          compressedParts.push(part);
        }
      }
      compressedParts.push(deflater.finish());

      const totalLen = compressedParts.reduce((sum, p) => sum + p.length, 0);
      const compressed = new Uint8Array(totalLen);
      let pos = 0;
      for (const p of compressedParts) {
        compressed.set(p, pos);
        pos += p.length;
      }

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(fullOriginal));
    });

    it("should handle SyncDeflater level=0 with multiple chunks", () => {
      const deflater = new SyncDeflater(0);
      const chunk1 = new TextEncoder().encode("First chunk ".repeat(20));
      const chunk2 = new TextEncoder().encode("Second chunk ".repeat(20));

      const fullOriginal = new Uint8Array(chunk1.length + chunk2.length);
      fullOriginal.set(chunk1);
      fullOriginal.set(chunk2, chunk1.length);

      const compressedParts: Uint8Array[] = [];
      compressedParts.push(deflater.write(chunk1));
      compressedParts.push(deflater.write(chunk2));
      compressedParts.push(deflater.finish());

      const totalLen = compressedParts.reduce((sum, p) => sum + p.length, 0);
      const compressed = new Uint8Array(totalLen);
      let pos = 0;
      for (const p of compressedParts) {
        compressed.set(p, pos);
        pos += p.length;
      }

      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(fullOriginal));
    });

    it("should produce valid output for literal-only data (no matches, distance tree unused)", () => {
      // Random-like data with no repeating patterns — no LZ77 matches
      const original = new Uint8Array(500);
      for (let i = 0; i < original.length; i++) {
        original[i] = (i * 179 + 83) % 256;
      }
      const compressed = deflateRawCompressed(original);

      // Verify both zlib and our own inflateRaw can decompress
      const result1 = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result1)).toEqual(Buffer.from(original));

      const result2 = inflateRaw(compressed);
      expect(result2).toEqual(original);
    });

    it("should handle data larger than 32KB window size", () => {
      // Create data with long-distance repeated patterns
      const pattern = new TextEncoder().encode("LongDistancePattern_");
      const original = new Uint8Array(100000);
      for (let i = 0; i < original.length; i++) {
        original[i] = pattern[i % pattern.length];
      }

      const compressed = deflateRawCompressed(original);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
      expect(compressed.length).toBeLessThan(original.length * 0.1);
    });
  });

  describe("buildCodeLengths stability (round-trip via diverse frequency distributions)", () => {
    // These tests exercise buildCodeLengths indirectly by compressing data
    // that produces specific frequency distributions, then verifying the
    // output is valid DEFLATE that zlib can decompress.

    it("should handle exponentially growing frequencies (triggers length limiting)", () => {
      // Symbol i appears 2^i times — produces a very lopsided tree that
      // likely exceeds maxBits=15 before limiting kicks in.
      const data: number[] = [];
      for (let sym = 0; sym < 20 && data.length < 100000; sym++) {
        const count = Math.min(1 << sym, 100000 - data.length);
        for (let j = 0; j < count; j++) {
          data.push(sym & 0xff);
        }
      }
      const original = new Uint8Array(data);
      const compressed = deflateRawCompressed(original);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(original));
    });

    it("should handle two symbols with extremely unequal frequencies", () => {
      // 99999 'A's and 1 'B' — tests single-dominant-symbol edge case
      const data = new Uint8Array(100000);
      data.fill(0x41);
      data[50000] = 0x42;

      const compressed = deflateRawCompressed(data);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(data));
    });

    it("should handle exactly 2 symbols with equal frequencies", () => {
      const data = new Uint8Array(10000);
      for (let i = 0; i < data.length; i++) {
        data[i] = i % 2 === 0 ? 0x30 : 0x31;
      }
      const compressed = deflateRawCompressed(data);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(data));
    });

    it("should produce consistent output across multiple compressions of the same data", () => {
      const original = new TextEncoder().encode("Determinism test ".repeat(200));

      const compressed1 = deflateRawCompressed(original, 6);
      const compressed2 = deflateRawCompressed(original, 6);

      // Same input + same level → same output (no randomness in the algorithm)
      expect(compressed1).toEqual(compressed2);
    });

    it("should handle data that generates many distinct distance codes", () => {
      // Interleave unique bytes with back-references at various distances
      // to exercise the distance Huffman tree with many active codes.
      const size = 65536;
      const data = new Uint8Array(size);
      for (let i = 0; i < size; i++) {
        // Create patterns at distances 1, 2, 4, 8, 16, ...
        if (i >= 32 && i % 7 === 0) {
          // Copy from varying distances back
          const dist = 1 << ((i >> 3) % 15);
          if (dist <= i) {
            data[i] = data[i - dist];
          } else {
            data[i] = i & 0xff;
          }
        } else {
          data[i] = i & 0xff;
        }
      }
      const compressed = deflateRawCompressed(data);
      const result = inflateRawSync(Buffer.from(compressed));
      expect(Buffer.from(result)).toEqual(Buffer.from(data));
    });
  });
});
