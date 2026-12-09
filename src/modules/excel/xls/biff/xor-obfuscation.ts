/**
 * XOR obfuscation ([MS-OFFCRYPTO] 2.3.7, Method 1): Excel 5.0/95's "password to open", which a few later writers still
 * put in a BIFF8 file. A 16-bit key and a 16-bit verifier come from the password; the key and the password make a
 * 16-byte array every encrypted byte is combined with.
 *
 * [MS-OFFCRYPTO] gives the procedures; where in the array a record's data starts is [MS-XLS] 2.2.10's rule for XOR,
 * which LibreOffice implements the same way (`XclImpBiff5Decrypter::OnUpdate`): at the stream position just past the
 * record's data, modulo 16, then one entry a byte. Checked against a workbook Excel 16 saved as BIFF5 with a password.
 */

import { encodingsOf } from "@excel/xls/biff/code-page";
import { encryptedBytes } from "@excel/xls/biff/rc4";

const PAD_ARRAY = [
  0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00
];

const INITIAL_CODE = [
  0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9,
  0x280c, 0xa96a, 0x4ec3
];

const XOR_MATRIX = [
  0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7,
  0x9dcf, 0x2bbf, 0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0, 0x0375, 0x06ea, 0x0dd4,
  0x1ba8, 0x3750, 0x6ea0, 0xdd40, 0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5, 0x6f45,
  0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a, 0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc,
  0x5fd9, 0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0, 0xb861, 0x60e3, 0xc1c6, 0x93ad,
  0x377b, 0x6ef6, 0xddec, 0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10, 0xaa51, 0x4483,
  0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c,
  0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373,
  0x06e6, 0x0dcc, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4
];

/**
 * The byte strings `password` may have been obfuscated with, most likely first. [MS-OFFCRYPTO] takes an ASCII string;
 * Excel encodes a password in the code page it runs in — Windows-1252 on Windows, Mac Roman on a Mac, where `café` ends
 * in 0x8E — which the file states only in its `CodePage` record, one of the records the password encrypts. So each code
 * page that can spell the password is a candidate, and the 16-bit key and 16-bit verifier decide. At most 15 bytes
 * count.
 */
export function xorPasswordCandidates(password: string): number[][] {
  const lowBytes = Array.from(password, character => character.charCodeAt(0) & 0xff);
  const candidates = [lowBytes];
  if ([...password].some(character => character.charCodeAt(0) > 0x7f)) {
    candidates.push(...encodingsOf(password));
  }
  const unique = new Map<string, number[]>();
  for (const bytes of candidates) {
    const counted = bytes.slice(0, 15);
    unique.set(counted.join(","), unique.get(counted.join(",")) ?? counted);
  }
  return [...unique.values()];
}

/** `CreatePasswordVerifier_Method1` ([MS-OFFCRYPTO] 2.3.7.1). */
export function xorPasswordVerifier(password: readonly number[]): number {
  let verifier = 0;
  for (const byte of [password.length, ...password].reverse()) {
    const high = (verifier & 0x4000) === 0 ? 0 : 1;
    verifier = (high | ((verifier * 2) & 0x7fff)) ^ byte;
  }
  return verifier ^ 0xce4b;
}

/** `CreateXorKey_Method1` ([MS-OFFCRYPTO] 2.3.7.2). */
export function xorKey(password: readonly number[]): number {
  if (password.length === 0) {
    return 0;
  }
  let key = INITIAL_CODE[password.length - 1]!;
  let element = 0x68;
  for (let index = password.length - 1; index >= 0; index--) {
    let character = password[index]!;
    for (let bit = 0; bit < 7; bit++) {
      if ((character & 0x40) !== 0) {
        key ^= XOR_MATRIX[element]!;
      }
      character *= 2;
      element--;
    }
  }
  return key;
}

const ror = (byte: number): number => ((byte >> 1) | (byte << 7)) & 0xff;

/** `CreateXorArray_Method1` ([MS-OFFCRYPTO] 2.3.7.2). */
export function xorArray(password: readonly number[]): Uint8Array {
  const key = xorKey(password);
  const high = key >> 8;
  const low = key & 0xff;
  const array = new Uint8Array(16);
  let index = password.length;
  if (index % 2 === 1) {
    array[index] = ror(PAD_ARRAY[0]! ^ high);
    index--;
    array[index] = ror(password[password.length - 1]! ^ low);
  }
  while (index > 0) {
    index--;
    array[index] = ror(password[index]! ^ high);
    index--;
    array[index] = ror(password[index]! ^ low);
  }
  index = 15;
  let pad = 15 - password.length;
  while (pad > 0) {
    array[index] = ror(PAD_ARRAY[pad]! ^ high);
    index--;
    pad--;
    array[index] = ror(PAD_ARRAY[pad]! ^ low);
    index--;
    pad--;
  }
  return array;
}

/** `stream` with every encrypted byte decrypted by `DecryptData_Method1` ([MS-OFFCRYPTO] 2.3.7.3). */
export function deobfuscateWorkbookStream(stream: Uint8Array, array: Uint8Array): Uint8Array {
  const output = new Uint8Array(stream);
  const encrypted = encryptedBytes(stream);
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  let offset = 0;
  while (offset + 4 <= stream.length) {
    const length = view.getUint16(offset + 2, true);
    const start = offset + 4;
    const end = Math.min(stream.length, start + length);
    for (let at = start; at < end; at++) {
      if (encrypted[at] === 1) {
        const value = stream[at]! ^ array[(at + length) % 16]!;
        output[at] = ((value >> 5) | (value << 3)) & 0xff;
      }
    }
    offset = end;
  }
  return output;
}
