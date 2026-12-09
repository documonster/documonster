/**
 * The RC4 machinery a BIFF8 `Workbook` stream is encrypted with ([MS-XLS] 2.2.10, [MS-OFFCRYPTO] 2.3.5–2.3.6),
 * shared by the `.xls` reader (`xls/read/crypto.ts`) and writer (`xls/write/crypto.ts`).
 *
 * The key stream is positional: it is re-keyed every {@link RC4_BLOCK_SIZE} bytes of the *stream*, by block number,
 * and record headers advance it without being encrypted, which is why a stream is transformed as a whole rather than
 * record by record. RC4 is its own inverse, so the same pass encrypts and decrypts.
 */

import { BiffId } from "@excel/xls/biff/record-ids";
import { concatUint8Arrays, stringToUtf16Le, writeUint32LE } from "@utils/binary";
import { hash, rc4 } from "@utils/crypto";

/** The bytes of stream each block key covers. */
const RC4_BLOCK_SIZE = 1024;

/**
 * The records [MS-XLS] 2.2.10 leaves in the clear: `BOF`, `FilePass`, `UsrExcl`, `FileLock`, `InterfaceHdr`,
 * `RRDInfo` and `RRDHead`. The first four bytes (`lbPlyPos`) of each `BoundSheet8` are clear as well.
 */
const CLEAR_RECORDS: ReadonlySet<number> = new Set<number>([
  BiffId.Bof,
  BiffId.FilePass,
  0x0194, // UsrExcl
  0x0195, // FileLock
  BiffId.InterfaceHdr,
  0x0196, // RRDInfo
  BiffId.RRDHead
]);

/** The clear bytes at the start of a `BoundSheet8` payload — its `lbPlyPos`. */
const BOUND_SHEET_CLEAR_BYTES = 4;

/**
 * Which bytes of a workbook stream are ciphertext, whatever the scheme ([MS-XLS] 2.2.10): every record's data except
 * the clear records' and each `BoundSheet8`'s `lbPlyPos`. Record headers are always clear. `1` marks ciphertext.
 */
export function encryptedBytes(stream: Uint8Array): Uint8Array {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  const encrypted = new Uint8Array(stream.length);
  let offset = 0;
  while (offset + 4 <= stream.length) {
    const id = view.getUint16(offset, true);
    const length = view.getUint16(offset + 2, true);
    const start = offset + 4;
    const end = Math.min(stream.length, start + length);
    if (!CLEAR_RECORDS.has(id)) {
      encrypted.fill(
        1,
        id === BiffId.BoundSheet8 ? Math.min(end, start + BOUND_SHEET_CLEAR_BYTES) : start,
        end
      );
    }
    offset = end;
  }
  return encrypted;
}

/** Derives the RC4 key for a block. */
export type Rc4BlockKey = (block: number) => Uint8Array;

/** [MS-OFFCRYPTO] 2.3.5.2: the RC4 CryptoAPI block key for `password`, `salt` and a key of `keyBits`. */
export function cryptoApiBlockKey(
  salt: Uint8Array,
  password: string,
  keyBits: number
): Rc4BlockKey {
  const h0 = hash("sha1", concatUint8Arrays([salt, stringToUtf16Le(password)]));
  return block => {
    const final = hash("sha1", concatUint8Arrays([h0, writeUint32LE(block)]));
    if (keyBits === 40) {
      // A 40-bit key is used as 128 bits, zero-padded ([MS-OFFCRYPTO] 2.3.5.2).
      const key = new Uint8Array(16);
      key.set(final.subarray(0, 5));
      return key;
    }
    return final.subarray(0, keyBits / 8);
  };
}

/**
 * A copy of `stream` with every encrypted byte run through the key stream — record headers, clear records and each
 * `BoundSheet8`'s `lbPlyPos` kept as they are.
 */
export function transformWorkbookStream(stream: Uint8Array, keyFor: Rc4BlockKey): Uint8Array {
  const output = new Uint8Array(stream);
  // Running the whole stream through the key stream and restoring the clear ranges would be simpler, but it would also
  // transform the headers, so the ranges are applied as a mask.
  const encrypted = encryptedBytes(stream);
  for (
    let blockStart = 0, block = 0;
    blockStart < stream.length;
    blockStart += RC4_BLOCK_SIZE, block++
  ) {
    const blockEnd = Math.min(stream.length, blockStart + RC4_BLOCK_SIZE);
    const transformed = rc4(keyFor(block), stream.subarray(blockStart, blockEnd));
    for (let index = blockStart; index < blockEnd; index++) {
      if (encrypted[index] === 1) {
        output[index] = transformed[index - blockStart]!;
      }
    }
  }
  return output;
}
