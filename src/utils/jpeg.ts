/**
 * A JPEG's pixels as RGBA: baseline, extended (8-bit) and progressive Huffman-coded JPEG/JFIF and Adobe files, with
 * one (greyscale), three (YCbCr or RGB) or four (CMYK or YCCK) components at any sampling factors, and restart
 * intervals. What a format with no JPEG form needs of one: an `.xls` sheet background is a bitmap, so a JPEG has to
 * become pixels before Excel can show it.
 *
 * The arithmetic is libjpeg's, so the pixels are the ones libjpeg (and Pillow, and most viewers built on it) produce:
 * the accurate integer inverse DCT (`jidctint.c`), "fancy" triangle-filter upsampling of 2:1 chroma (`jdsample.c`, with
 * libjpeg-turbo's vertical 1×2 filter) and its fixed-point YCbCr conversion (`jdcolor.c`).
 *
 * Lossless, hierarchical, arithmetic-coded and 12-bit JPEGs are not read: they are rare outside medical imaging, and
 * no Office application writes them.
 */

import { MAX_IMAGE_PIXELS } from "./image-pixels";

/** Decoded pixels: `width × height × 4` bytes, rows top first. */
export interface JpegPixels {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
}

/** The zig-zag order: the position in a block of the n-th coefficient a scan carries. */
const ZIGZAG = Uint8Array.from([
  0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20,
  13, 6, 7, 14, 21, 28, 35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59, 52,
  45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63
]);

interface Component {
  readonly id: number;
  readonly h: number;
  readonly v: number;
  readonly table: number;
  blocksPerLine: number;
  blocksPerColumn: number;
  /** Allocated by the first scan to carry the component: a frame header alone allocates nothing. */
  coefficients: Int16Array;
  /** Its quantization table as it stood at that first scan, as libjpeg latches it. */
  quantization?: Uint16Array;
  dcTable?: Huffman;
  acTable?: Huffman;
  prediction: number;
}

interface Frame {
  readonly progressive: boolean;
  readonly width: number;
  readonly height: number;
  readonly components: Component[];
  readonly hMax: number;
  readonly vMax: number;
  readonly mcusPerLine: number;
  readonly mcusPerColumn: number;
}

/** A Huffman table: a 9-bit lookahead for short codes, and libjpeg's `maxcode` / `valptr` for the rest. */
interface Huffman {
  /** For each 9-bit prefix: the symbol and its code length, packed `length << 8 | symbol`; 0 when longer. */
  readonly fast: Uint16Array;
  readonly maxCode: Int32Array;
  readonly offset: Int32Array;
  readonly values: Uint8Array;
}

const FAST_BITS = 9;

function buildHuffman(counts: Uint8Array, values: Uint8Array): Huffman {
  const fast = new Uint16Array(1 << FAST_BITS);
  const maxCode = new Int32Array(17).fill(-1);
  const offset = new Int32Array(17);
  let code = 0;
  let index = 0;
  for (let length = 1; length <= 16; length++) {
    const count = counts[length - 1]!;
    offset[length] = index - code;
    for (let n = 0; n < count; n++, code++, index++) {
      if (code >= 1 << length) {
        throw new Malformed("a Huffman table with more codes than its lengths allow");
      }
      if (length <= FAST_BITS) {
        const shift = FAST_BITS - length;
        for (let fill = 0; fill < 1 << shift; fill++) {
          fast[(code << shift) | fill] = (length << 8) | values[index]!;
        }
      }
    }
    maxCode[length] = count === 0 ? -1 : code - 1;
    code <<= 1;
  }
  return { fast, maxCode, offset, values };
}

class Malformed extends Error {}

/** Entropy-coded data, read a bit at a time across `0xFF00` stuffing; past a marker or the end it reads zeros. */
class BitReader {
  private buffer = 0;
  private count = 0;
  /** Set once a marker is reached: no more data bits follow. */
  private ended = false;
  /** How many of the buffered bits are zeros standing in for data that is not there. */
  private padding = 0;
  /**
   * Set once a read took bits the data does not have — libjpeg's `insufficient_data` — and cleared at the next
   * restart: the blocks after it are left empty, as libjpeg leaves them, rather than decoded from zeros.
   */
  exhausted = false;

  constructor(
    private readonly bytes: Uint8Array,
    public position: number
  ) {}

  private fill(): void {
    while (this.count <= 24) {
      let byte = 0;
      if (this.ended || this.position >= this.bytes.length) {
        this.padding += 8;
      } else {
        byte = this.bytes[this.position]!;
        if (byte === 0xff) {
          const next = this.bytes[this.position + 1];
          if (next === 0x00) {
            this.position += 2;
          } else {
            this.ended = true;
            byte = 0;
            this.padding += 8;
          }
        } else {
          this.position++;
        }
      }
      this.buffer |= byte << (24 - this.count);
      this.count += 8;
    }
  }

  bit(): number {
    return this.bits(1);
  }

  bits(length: number): number {
    if (length === 0) {
      return 0;
    }
    this.fill();
    const value = this.buffer >>> (32 - length);
    this.consume(length);
    return value;
  }

  /** A value `length` bits long, sign-extended as JPEG codes a difference or a coefficient (`EXTEND`). */
  received(length: number): number {
    const value = this.bits(length);
    return value < 1 << (length - 1) ? value - (1 << length) + 1 : value;
  }

  private consume(length: number): void {
    this.buffer = (this.buffer << length) | 0;
    this.count -= length;
    if (this.count < this.padding) {
      this.exhausted = true;
    }
  }

  decode(table: Huffman): number {
    this.fill();
    const entry = table.fast[this.buffer >>> (32 - FAST_BITS)]!;
    if (entry !== 0) {
      this.consume(entry >> 8);
      return entry & 0xff;
    }
    let code = 0;
    for (let length = 1; length <= 16; length++) {
      code = (code << 1) | this.bit();
      if (code <= table.maxCode[length]!) {
        return table.values[table.offset[length]! + code] ?? 0;
      }
    }
    throw new Malformed("a Huffman code no table has");
  }

  /**
   * Discard what is buffered and step over the restart marker the data has reached. A marker that is not a restart
   * is left where it is: the data ran out early, and what follows is the next segment, not more of this scan.
   */
  restart(): void {
    this.buffer = 0;
    this.count = 0;
    this.padding = 0;
    while (this.position + 1 < this.bytes.length) {
      const next = this.bytes[this.position + 1]!;
      if (this.bytes[this.position] === 0xff && next !== 0x00 && next !== 0xff) {
        if (next >= 0xd0 && next <= 0xd7) {
          // Data again: what was missing before the marker does not carry past it.
          this.position += 2;
          this.ended = false;
          this.exhausted = false;
        } else {
          this.ended = true;
        }
        return;
      }
      this.position++;
    }
    // No marker before the end: there is no more data, and the units after this one have none either.
    this.ended = true;
  }

  /** The offset of the next marker, where the next segment starts. */
  nextMarker(): number {
    let at = this.position;
    while (
      at + 1 < this.bytes.length &&
      !(
        this.bytes[at] === 0xff &&
        this.bytes[at + 1] !== 0x00 &&
        !(this.bytes[at + 1]! >= 0xd0 && this.bytes[at + 1]! <= 0xd7)
      )
    ) {
      at++;
    }
    return at;
  }
}

/** Options for {@link decodeJpeg}. */
export interface JpegDecodeOptions {
  /**
   * Whether three components are YCbCr, to be converted to RGB, when the container knows better than the stream: a
   * TIFF says so in its own tags, and its JPEG strips carry no Adobe marker. By default the stream decides.
   */
  readonly transform?: boolean;
}

/** The pixels of the JPEG in `bytes`, or `undefined` when it is not one this reads. */
export function decodeJpeg(bytes: Uint8Array, options?: JpegDecodeOptions): JpegPixels | undefined {
  try {
    return decode(bytes, options?.transform);
  } catch (error) {
    if (error instanceof Malformed || error instanceof RangeError) {
      return undefined;
    }
    throw error;
  }
}

/** Whether `bytes` starts as a JPEG does (`SOI` and a marker). */
export function isJpeg(bytes: Uint8Array): boolean {
  return bytes.length > 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
}

function decode(bytes: Uint8Array, transform: boolean | undefined): JpegPixels | undefined {
  if (!isJpeg(bytes)) {
    return undefined;
  }
  const quantization: (Uint16Array | undefined)[] = [];
  const dcTables: (Huffman | undefined)[] = [];
  const acTables: (Huffman | undefined)[] = [];
  let frame: Frame | undefined;
  let restartInterval = 0;
  let adobeTransform: number | undefined;
  let at = 2;
  const u16 = (offset: number): number => (bytes[offset]! << 8) | bytes[offset + 1]!;
  while (at + 4 <= bytes.length) {
    if (bytes[at] !== 0xff) {
      at++;
      continue;
    }
    const marker = bytes[at + 1]!;
    if (
      marker === 0xff ||
      marker === 0x00 ||
      (marker >= 0xd0 && marker <= 0xd7) ||
      marker === 0x01
    ) {
      at++;
      continue;
    }
    if (marker === 0xd9) {
      break;
    }
    const length = u16(at + 2);
    const start = at + 4;
    const end = at + 2 + length;
    if (end > bytes.length) {
      throw new Malformed("a segment runs past the end");
    }
    switch (marker) {
      case 0xdb: {
        // DQT: tables of 8-bit or 16-bit values, in zig-zag order.
        let p = start;
        while (p < end) {
          const precision = bytes[p]! >> 4;
          const id = bytes[p]! & 15;
          if (precision > 1 || id > 3 || p + 1 + (precision === 0 ? 64 : 128) > end) {
            throw new Malformed("a quantization table cut short or out of range");
          }
          p++;
          const table = new Uint16Array(64);
          for (let k = 0; k < 64; k++) {
            table[ZIGZAG[k]!] = precision === 0 ? bytes[p + k]! : u16(p + k * 2);
          }
          p += precision === 0 ? 64 : 128;
          quantization[id] = table;
        }
        break;
      }
      case 0xc4: {
        // DHT
        let p = start;
        while (p + 17 <= end) {
          const kind = bytes[p]! >> 4;
          const id = bytes[p]! & 15;
          const counts = bytes.subarray(p + 1, p + 17);
          const total = counts.reduce((sum, count) => sum + count, 0);
          if (p + 17 + total > end || kind > 1 || id > 3) {
            throw new Malformed("a Huffman table cut short or out of range");
          }
          const table = buildHuffman(counts, bytes.subarray(p + 17, p + 17 + total));
          (kind === 0 ? dcTables : acTables)[id] = table;
          p += 17 + total;
        }
        break;
      }
      case 0xdd:
        if (length < 4) {
          throw new Malformed("a restart interval cut short");
        }
        restartInterval = u16(start);
        break;
      case 0xee:
        // APP14 "Adobe": its transform says whether three components are YCbCr (1) and four YCCK (2), or neither (0).
        // "Adobe", the version, two flag words, then the transform byte: twelve bytes after the length.
        if (length >= 14 && String.fromCharCode(...bytes.subarray(start, start + 5)) === "Adobe") {
          adobeTransform = bytes[start + 11];
        }
        break;
      case 0xc0:
      case 0xc1:
      case 0xc2: {
        if (bytes[start] !== 8 || length < 8 + 3 * bytes[start + 5]!) {
          return undefined;
        }
        frame = readFrame(bytes, start, marker === 0xc2);
        if (frame === undefined) {
          return undefined;
        }
        break;
      }
      case 0xda: {
        if (frame === undefined) {
          throw new Malformed("a scan before the frame");
        }
        const count = bytes[start]!;
        // The count, two bytes a component, then the spectral selection and the approximation.
        if (start + 1 + count * 2 + 3 > end) {
          throw new Malformed("a scan header cut short");
        }
        const components: Component[] = [];
        for (let index = 0; index < count; index++) {
          const id = bytes[start + 1 + index * 2]!;
          const tables = bytes[start + 2 + index * 2]!;
          const component = frame.components.find(candidate => candidate.id === id);
          if (component === undefined) {
            throw new Malformed("a scan names a component the frame does not have");
          }
          component.dcTable = dcTables[tables >> 4];
          component.acTable = acTables[tables & 15];
          if (component.quantization === undefined) {
            const table = quantization[component.table];
            if (table === undefined) {
              throw new Malformed("a component names a quantization table that was not defined");
            }
            component.quantization = table;
            component.coefficients = new Int16Array(
              component.blocksPerLine * component.blocksPerColumn * 64
            );
          }
          components.push(component);
        }
        const p = start + 1 + count * 2;
        const scan = {
          start: bytes[p]!,
          end: bytes[p + 1]!,
          high: bytes[p + 2]! >> 4,
          low: bytes[p + 2]! & 15
        };
        const reader = new BitReader(bytes, end);
        decodeScan(reader, frame, components, restartInterval, scan);
        at = reader.nextMarker();
        continue;
      }
      default:
        if (
          (marker >= 0xc3 &&
            marker <= 0xcf &&
            marker !== 0xc4 &&
            marker !== 0xc8 &&
            marker !== 0xcc) ||
          marker === 0xde
        ) {
          // Lossless, hierarchical or arithmetic-coded.
          return undefined;
        }
        break;
    }
    at = end;
  }
  // A frame with a component no scan carried is not an image, however its header reads.
  if (
    frame === undefined ||
    frame.components.some(component => component.quantization === undefined)
  ) {
    return undefined;
  }
  return toPixels(frame, adobeTransform, transform);
}

function readFrame(bytes: Uint8Array, start: number, progressive: boolean): Frame | undefined {
  const height = (bytes[start + 1]! << 8) | bytes[start + 2]!;
  const width = (bytes[start + 3]! << 8) | bytes[start + 4]!;
  const count = bytes[start + 5]!;
  if (
    width === 0 ||
    height === 0 ||
    width * height > MAX_IMAGE_PIXELS ||
    ![1, 3, 4].includes(count)
  ) {
    return undefined;
  }
  const components: Component[] = [];
  for (let index = 0; index < count; index++) {
    const p = start + 6 + index * 3;
    const h = bytes[p + 1]! >> 4;
    const v = bytes[p + 1]! & 15;
    if (h < 1 || h > 4 || v < 1 || v > 4) {
      return undefined;
    }
    components.push({
      id: bytes[p]!,
      h,
      v,
      table: bytes[p + 2]!,
      blocksPerLine: 0,
      blocksPerColumn: 0,
      coefficients: new Int16Array(0),
      prediction: 0
    });
  }
  const hMax = Math.max(...components.map(component => component.h));
  const vMax = Math.max(...components.map(component => component.v));
  const mcusPerLine = Math.ceil(width / (8 * hMax));
  const mcusPerColumn = Math.ceil(height / (8 * vMax));
  for (const component of components) {
    component.blocksPerLine = mcusPerLine * component.h;
    component.blocksPerColumn = mcusPerColumn * component.v;
  }
  return { progressive, width, height, components, hMax, vMax, mcusPerLine, mcusPerColumn };
}

interface Scan {
  /** The first and last coefficient it carries (`Ss`, `Se`), and the successive-approximation bits (`Ah`, `Al`). */
  readonly start: number;
  readonly end: number;
  readonly high: number;
  readonly low: number;
}

function decodeScan(
  reader: BitReader,
  frame: Frame,
  components: readonly Component[],
  restartInterval: number,
  scan: Scan
): void {
  let eobRun = 0;
  // Each scan's DC prediction starts from zero.
  for (const component of components) {
    component.prediction = 0;
  }
  const table = (huffman: Huffman | undefined): Huffman => {
    if (huffman === undefined) {
      throw new Malformed("a scan uses a Huffman table that was not defined");
    }
    return huffman;
  };

  /** A DC difference's magnitude category: 0 to 11 for 8-bit samples; past 16 the stream is not JPEG. */
  const category = (t: number): number => {
    if (t > 16) {
      throw new Malformed("a DC difference wider than sixteen bits");
    }
    return t;
  };

  const baseline = (component: Component, at: number): void => {
    const blocks = component.coefficients;
    const t = category(reader.decode(table(component.dcTable)));
    component.prediction += t === 0 ? 0 : reader.received(t);
    blocks[at] = component.prediction;
    const ac = table(component.acTable);
    for (let k = 1; k < 64;) {
      const rs = reader.decode(ac);
      const size = rs & 15;
      const run = rs >> 4;
      if (size === 0) {
        if (run < 15) {
          break;
        }
        k += 16;
        continue;
      }
      k += run;
      if (k > 63) {
        break;
      }
      blocks[at + ZIGZAG[k]!] = reader.received(size);
      k++;
    }
  };

  const dcFirst = (component: Component, at: number): void => {
    const t = category(reader.decode(table(component.dcTable)));
    component.prediction += t === 0 ? 0 : reader.received(t);
    component.coefficients[at] = component.prediction * (1 << scan.low);
  };

  const dcRefine = (component: Component, at: number): void => {
    if (reader.bit() !== 0) {
      component.coefficients[at]! |= 1 << scan.low;
    }
  };

  const acFirst = (component: Component, at: number): void => {
    if (eobRun > 0) {
      eobRun--;
      return;
    }
    const ac = table(component.acTable);
    for (let k = scan.start; k <= scan.end;) {
      const rs = reader.decode(ac);
      const size = rs & 15;
      const run = rs >> 4;
      if (size === 0) {
        if (run < 15) {
          eobRun = (1 << run) - 1 + reader.bits(run);
          break;
        }
        k += 16;
        continue;
      }
      k += run;
      if (k > 63) {
        break;
      }
      component.coefficients[at + ZIGZAG[k]!] = reader.received(size) * (1 << scan.low);
      k++;
    }
  };

  // `decode_mcu_AC_refine` (jdphuff.c): correction bits for the coefficients already non-zero, and the new ones.
  const acRefine = (component: Component, at: number): void => {
    const blocks = component.coefficients;
    const plus = 1 << scan.low;
    const minus = -1 << scan.low;
    const correct = (position: number): void => {
      const value = blocks[position]!;
      if (reader.bit() !== 0 && (value & plus) === 0) {
        blocks[position] = value >= 0 ? value + plus : value + minus;
      }
    };
    let k = scan.start;
    if (eobRun === 0) {
      const ac = table(component.acTable);
      for (; k <= scan.end; k++) {
        const rs = reader.decode(ac);
        let run = rs >> 4;
        let value = 0;
        if ((rs & 15) !== 0) {
          value = reader.bit() !== 0 ? plus : minus;
        } else if (run !== 15) {
          eobRun = 1 << run;
          if (run !== 0) {
            eobRun += reader.bits(run);
          }
          break;
        }
        while (k <= scan.end) {
          const position = at + ZIGZAG[k]!;
          if (blocks[position] !== 0) {
            correct(position);
          } else {
            if (--run < 0) {
              break;
            }
          }
          k++;
        }
        if (value !== 0 && k <= 63) {
          blocks[at + ZIGZAG[k]!] = value;
        }
      }
    }
    if (eobRun > 0) {
      for (; k <= scan.end; k++) {
        const position = at + ZIGZAG[k]!;
        if (blocks[position] !== 0) {
          correct(position);
        }
      }
      eobRun--;
    }
  };

  const decodeBlock = !frame.progressive
    ? baseline
    : scan.start === 0
      ? scan.high === 0
        ? dcFirst
        : dcRefine
      : scan.high === 0
        ? acFirst
        : acRefine;

  const reset = (): void => {
    for (const component of components) {
      component.prediction = 0;
    }
    eobRun = 0;
  };

  let units = 0;
  /** Steps to the next unit, past a restart marker when one is due; whether there is data to decode it from. */
  const step = (): boolean => {
    if (restartInterval > 0 && units > 0 && units % restartInterval === 0) {
      reader.restart();
      reset();
    }
    units++;
    return !reader.exhausted;
  };

  if (components.length === 1) {
    // A non-interleaved scan: the component's blocks that hold the image, left to right, top to bottom.
    const component = components[0]!;
    const columns = Math.ceil(Math.ceil((frame.width * component.h) / frame.hMax) / 8);
    const rows = Math.ceil(Math.ceil((frame.height * component.v) / frame.vMax) / 8);
    for (let row = 0; row < rows; row++) {
      for (let column = 0; column < columns; column++) {
        if (step()) {
          decodeBlock(component, (row * component.blocksPerLine + column) * 64);
        }
      }
    }
    return;
  }
  for (let mcuRow = 0; mcuRow < frame.mcusPerColumn; mcuRow++) {
    for (let mcuColumn = 0; mcuColumn < frame.mcusPerLine; mcuColumn++) {
      if (!step()) {
        continue;
      }
      for (const component of components) {
        for (let y = 0; y < component.v; y++) {
          for (let x = 0; x < component.h; x++) {
            const row = mcuRow * component.v + y;
            const column = mcuColumn * component.h + x;
            decodeBlock(component, (row * component.blocksPerLine + column) * 64);
          }
        }
      }
    }
  }
}

// `jidctint.c`: CONST_BITS 13, PASS1_BITS 2, and its constants.
const F_0_298631336 = 2446;
const F_0_390180644 = 3196;
const F_0_541196100 = 4433;
const F_0_765366865 = 6270;
const F_0_899976223 = 7373;
const F_1_175875602 = 9633;
const F_1_501321110 = 12299;
const F_1_847759065 = 15137;
const F_1_961570560 = 16069;
const F_2_053119869 = 16819;
const F_2_562915447 = 20995;
const F_3_072711026 = 25172;

/**
 * libjpeg's accurate integer inverse DCT of one block, dequantizing as it goes, into 8×8 samples at `out[at]` with
 * rows `stride` apart. The arithmetic is `jpeg_idct_islow` step for step, so the samples are libjpeg's.
 */
function inverseDct(
  coefficients: Int16Array,
  start: number,
  quantization: Uint16Array,
  workspace: Int32Array,
  out: Uint8Array,
  at: number,
  stride: number
): void {
  const pass = (
    read: (index: number) => number,
    write: (index: number, value: number) => void,
    shift: number
  ): void => {
    // libjpeg's `DESCALE` in 64-bit arithmetic: a shift here would cut a corrupt block's sums to 32 bits.
    const round = 2 ** (shift - 1);
    const scale = 2 ** shift;
    const descale = (value: number): number => Math.floor((value + round) / scale);
    for (let line = 0; line < 8; line++) {
      const c = (index: number): number => read(index * 8 + line);
      let z2 = c(2);
      let z3 = c(6);
      let z1 = (z2 + z3) * F_0_541196100;
      let tmp2 = z1 - z3 * F_1_847759065;
      let tmp3 = z1 + z2 * F_0_765366865;
      z2 = c(0);
      z3 = c(4);
      let tmp0 = (z2 + z3) * 8192;
      let tmp1 = (z2 - z3) * 8192;
      const tmp10 = tmp0 + tmp3;
      const tmp13 = tmp0 - tmp3;
      const tmp11 = tmp1 + tmp2;
      const tmp12 = tmp1 - tmp2;
      tmp0 = c(7);
      tmp1 = c(5);
      tmp2 = c(3);
      tmp3 = c(1);
      z1 = tmp0 + tmp3;
      z2 = tmp1 + tmp2;
      z3 = tmp0 + tmp2;
      let z4 = tmp1 + tmp3;
      const z5 = (z3 + z4) * F_1_175875602;
      tmp0 *= F_0_298631336;
      tmp1 *= F_2_053119869;
      tmp2 *= F_3_072711026;
      tmp3 *= F_1_501321110;
      z1 *= -F_0_899976223;
      z2 *= -F_2_562915447;
      z3 = z3 * -F_1_961570560 + z5;
      z4 = z4 * -F_0_390180644 + z5;
      tmp0 += z1 + z3;
      tmp1 += z2 + z4;
      tmp2 += z2 + z3;
      tmp3 += z1 + z4;
      write(line, descale(tmp10 + tmp3));
      write(line + 7 * 8, descale(tmp10 - tmp3));
      write(line + 8, descale(tmp11 + tmp2));
      write(line + 6 * 8, descale(tmp11 - tmp2));
      write(line + 2 * 8, descale(tmp12 + tmp1));
      write(line + 5 * 8, descale(tmp12 - tmp1));
      write(line + 3 * 8, descale(tmp13 + tmp0));
      write(line + 4 * 8, descale(tmp13 - tmp0));
    }
  };
  // Pass 1, the columns: coefficient (row r, column c) is at r * 8 + c.
  pass(
    index => coefficients[start + index]! * quantization[index]!,
    (index, value) => {
      workspace[index] = value;
    },
    11
  );
  // Pass 2, the rows: the workspace transposed, so the same "column" walk reads a row.
  pass(
    index => workspace[(index % 8) * 8 + (index >> 3)]!,
    (index, value) => {
      const sample = value + 128;
      out[at + (index % 8) * stride + (index >> 3)] = sample < 0 ? 0 : sample > 255 ? 255 : sample;
    },
    18
  );
}

/** Each component's samples, one plane a component, `blocksPerLine × 8` wide. */
function componentPlanes(frame: Frame): Uint8Array[] {
  const workspace = new Int32Array(64);
  return frame.components.map(component => {
    const table = component.quantization!;
    const stride = component.blocksPerLine * 8;
    const plane = new Uint8Array(stride * component.blocksPerColumn * 8);
    for (let row = 0; row < component.blocksPerColumn; row++) {
      for (let column = 0; column < component.blocksPerLine; column++) {
        inverseDct(
          component.coefficients,
          (row * component.blocksPerLine + column) * 64,
          table,
          workspace,
          plane,
          row * 8 * stride + column * 8,
          stride
        );
      }
    }
    return plane;
  });
}

/**
 * A component's plane at the image's full size, as `jdsample.c` upsamples it: a full-size component as it is; 2:1
 * horizontally, vertically or both by the triangle filter (horizontally only when the component is wider than two
 * samples); any other ratio by replication.
 */
function upsample(frame: Frame, component: Component, plane: Uint8Array): Uint8Array {
  const { width, height, hMax, vMax } = frame;
  const stride = component.blocksPerLine * 8;
  const out = new Uint8Array(width * height);
  const sampledWidth = Math.ceil((width * component.h) / hMax);
  const sampledHeight = Math.ceil((height * component.v) / vMax);
  const hRatio = hMax / component.h;
  const vRatio = vMax / component.v;
  const sample = (x: number, y: number): number => plane[y * stride + x]!;
  const fancyWide = sampledWidth > 2;
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      let value: number;
      if (hRatio === 1 && vRatio === 1) {
        value = sample(x, y);
      } else if (hRatio === 2 && vRatio === 1 && fancyWide) {
        const c = x >> 1;
        value =
          (x & 1) === 0
            ? c === 0
              ? sample(0, y)
              : (sample(c, y) * 3 + sample(c - 1, y) + 1) >> 2
            : c === sampledWidth - 1
              ? sample(c, y)
              : (sample(c, y) * 3 + sample(c + 1, y) + 2) >> 2;
      } else if (hRatio === 1 && vRatio === 2) {
        const r = y >> 1;
        const lower = (y & 1) === 1;
        const neighbour = lower ? Math.min(r + 1, sampledHeight - 1) : Math.max(r - 1, 0);
        value = (sample(x, r) * 3 + sample(x, neighbour) + (lower ? 2 : 1)) >> 2;
      } else if (hRatio === 2 && vRatio === 2 && fancyWide) {
        const r = y >> 1;
        const neighbour = (y & 1) === 1 ? Math.min(r + 1, sampledHeight - 1) : Math.max(r - 1, 0);
        const column = (c: number): number => sample(c, r) * 3 + sample(c, neighbour);
        const c = x >> 1;
        value =
          (x & 1) === 0
            ? c === 0
              ? (column(0) * 4 + 8) >> 4
              : (column(c) * 3 + column(c - 1) + 8) >> 4
            : c === sampledWidth - 1
              ? (column(c) * 4 + 7) >> 4
              : (column(c) * 3 + column(c + 1) + 7) >> 4;
      } else {
        value = sample(Math.floor(x / hRatio), Math.floor(y / vRatio));
      }
      out[y * width + x] = value;
    }
  }
  return out;
}

// `jdcolor.c`'s YCbCr tables: SCALEBITS 16, rounded, for Cb and Cr centred on 128.
const CR_R = new Int32Array(256);
const CB_B = new Int32Array(256);
const CR_G = new Int32Array(256);
const CB_G = new Int32Array(256);
for (let index = 0; index < 256; index++) {
  const x = index - 128;
  CR_R[index] = (91881 * x + 32768) >> 16;
  CB_B[index] = (116130 * x + 32768) >> 16;
  CR_G[index] = -46802 * x;
  CB_G[index] = -22554 * x + 32768;
}

function clamp(value: number): number {
  return value < 0 ? 0 : value > 255 ? 255 : value;
}

function toPixels(
  frame: Frame,
  adobeTransform: number | undefined,
  transform: boolean | undefined
): JpegPixels {
  const planes = componentPlanes(frame).map((plane, index) =>
    upsample(frame, frame.components[index]!, plane)
  );
  const { width, height } = frame;
  const rgba = new Uint8Array(width * height * 4);
  const count = frame.components.length;
  // Three components are YCbCr unless the container says otherwise, an Adobe marker does, or their ids spell R, G, B
  // (libjpeg-turbo's rule); four are YCCK when an Adobe marker gives any transform but none (0), as libjpeg reads it,
  // else CMYK. Adobe's CMYK is stored inverted.
  const ids = frame.components.map(component => component.id);
  const rgb =
    count === 3 &&
    (transform !== undefined
      ? !transform
      : adobeTransform === 0 || (adobeTransform === undefined && ids.join() === "82,71,66"));
  const ycck = count === 4 && adobeTransform !== undefined && adobeTransform !== 0;
  const inverted = count === 4 && adobeTransform !== undefined;
  for (let index = 0; index < width * height; index++) {
    const out = index * 4;
    if (count === 1) {
      rgba[out] = rgba[out + 1] = rgba[out + 2] = planes[0]![index]!;
    } else if (count === 3 && rgb) {
      rgba[out] = planes[0]![index]!;
      rgba[out + 1] = planes[1]![index]!;
      rgba[out + 2] = planes[2]![index]!;
    } else {
      let r: number;
      let g: number;
      let b: number;
      const y = planes[0]![index]!;
      const cb = planes[1]![index]!;
      const cr = planes[2]![index]!;
      if (count === 3 || ycck) {
        r = clamp(y + CR_R[cr]!);
        g = clamp(y + ((CB_G[cb]! + CR_G[cr]!) >> 16));
        b = clamp(y + CB_B[cb]!);
      } else {
        r = y;
        g = cb;
        b = cr;
      }
      if (count === 4) {
        // CMYK (YCCK's colour is the complement of the RGB its YCC gives): each ink times the black, as an RGB.
        const k = planes[3]![index]!;
        const [c, m, yellow] = ycck ? [255 - r, 255 - g, 255 - b] : [r, g, b];
        const ink = (value: number): number => (inverted ? value : 255 - value);
        const black = inverted ? k : 255 - k;
        r = Math.round((ink(c) * black) / 255);
        g = Math.round((ink(m) * black) / 255);
        b = Math.round((ink(yellow) * black) / 255);
      }
      rgba[out] = r;
      rgba[out + 1] = g;
      rgba[out + 2] = b;
    }
    rgba[out + 3] = 255;
  }
  return { width, height, rgba };
}
