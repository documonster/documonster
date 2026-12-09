/**
 * Decrypting a BIFF8 workbook stream protected by a `FilePass` record ([MS-XLS] 2.2.10, 2.4.117).
 *
 * Two RC4 schemes are read, which is everything Excel 97 to 2003 writes for "password to open":
 *
 * - **RC4** ([MS-OFFCRYPTO] 2.3.6): an MD5 key derivation over the password and a 16-byte salt, 40 bits of key.
 * - **RC4 CryptoAPI** ([MS-OFFCRYPTO] 2.3.5): SHA-1 over salt and password, the key size the header states.
 *
 * Both re-key every 1,024 bytes of the stream, by block number, and both count *stream* positions — record headers
 * are never encrypted but still advance the key stream, which is why the stream is decrypted as a whole rather than
 * record by record (`xls/biff/rc4.ts`). A few records are stored in the clear ([MS-XLS] 2.2.10): `BOF`, `FilePass`, `UsrExcl`,
 * `FileLock`, `InterfaceHdr`, `RRDInfo`, `RRDHead`, and the first four bytes (`lbPlyPos`) of each `BoundSheet8`.
 *
 * A workbook saved with "protect workbook" but no password to open is still encrypted, with the password Excel
 * assumes when none is given: `VelvetSweatshop` ([MS-OFFCRYPTO] 2.3.7.1). It is tried after any password the read
 * gives, so such a file opens with or without one.
 *
 * XOR obfuscation ([MS-OFFCRYPTO] 2.3.7) is read too: Excel 5.0/95's scheme, the only one a BIFF5 workbook has, and one a
 * few later writers still put in a BIFF8 file (`wEncryptionType` 0). See `xls/biff/xor-obfuscation.ts`.
 */

import { ExcelDecryptionError, ExcelEncryptedError } from "@excel/errors";
import { cryptoApiBlockKey, transformWorkbookStream } from "@excel/xls/biff/rc4";
import type { Rc4BlockKey } from "@excel/xls/biff/rc4";
import {
  deobfuscateWorkbookStream,
  xorArray,
  xorKey,
  xorPasswordCandidates,
  xorPasswordVerifier
} from "@excel/xls/biff/xor-obfuscation";
import { concatUint8Arrays, stringToUtf16Le, uint8ArrayEquals, writeUint32LE } from "@utils/binary";
import { hash, md5, rc4 } from "@utils/crypto";

/** The password Excel encrypts with when the author set none ([MS-OFFCRYPTO] 2.3.7.1). */
const DEFAULT_XLS_PASSWORD = "VelvetSweatshop";

/**
 * `stream` decrypted, given the payload of its `FilePass` record.
 *
 * @throws {ExcelEncryptedError} when the workbook needs a password and none was given.
 * @throws {ExcelDecryptionError} when the password is wrong (`"password"`) or the header is damaged (`"malformed"`).
 * @throws {ExcelDecryptionError} for an encryption version this reader does not know (`"unsupported"`).
 */
export function decryptWorkbookStream(
  stream: Uint8Array,
  filePass: Uint8Array,
  password: string | undefined,
  source: string,
  version: 5 | 8
): Uint8Array {
  const view = new DataView(filePass.buffer, filePass.byteOffset, filePass.byteLength);
  if (filePass.length < 2) {
    throw new ExcelDecryptionError(source, "malformed", "the FilePass record is empty");
  }
  // BIFF5's `FilePass` is the XOR key and verifier alone: XOR is the only scheme it has, so it names none.
  const type = version === 5 ? 0 : view.getUint16(0, true);
  if (type === 0) {
    const at = version === 5 ? 0 : 2;
    if (filePass.length < at + 4) {
      throw new ExcelDecryptionError(
        source,
        "malformed",
        "the XOR obfuscation header is truncated"
      );
    }
    return deobfuscate(
      stream,
      view.getUint16(at, true),
      view.getUint16(at + 2, true),
      password,
      source
    );
  }
  if (type !== 1 || filePass.length < 6) {
    throw new ExcelDecryptionError(source, "unsupported", `FilePass encryption type ${type}`);
  }
  const major = view.getUint16(2, true);
  const minor = view.getUint16(4, true);
  const keyFor =
    major === 1 && minor === 1
      ? rc4Standard(filePass, password, source)
      : (major === 2 || major === 3 || major === 4) && minor === 2
        ? rc4CryptoApi(filePass, password, source)
        : undefined;
  if (keyFor === undefined) {
    throw new ExcelDecryptionError(
      source,
      "unsupported",
      `RC4 encryption version ${major}.${minor}, which is not one Excel writes into an .xls`
    );
  }
  return transformWorkbookStream(stream, keyFor);
}

/**
 * The passwords to try: the read's, then Excel's default — a workbook protected with no password to open is encrypted
 * with it whatever the reader was told, and Excel opens one when given a password anyway.
 */
function candidates(password: string | undefined): string[] {
  return password === undefined || password === DEFAULT_XLS_PASSWORD
    ? [DEFAULT_XLS_PASSWORD]
    : [password, DEFAULT_XLS_PASSWORD];
}

/** [MS-OFFCRYPTO] 2.3.6.2 key derivation and 2.3.6.4 password verification. */
function rc4Standard(
  filePass: Uint8Array,
  password: string | undefined,
  source: string
): Rc4BlockKey {
  if (filePass.length < 6 + 48) {
    throw new ExcelDecryptionError(source, "malformed", "the RC4 encryption header is truncated");
  }
  const salt = filePass.subarray(6, 22);
  const verifier = filePass.subarray(22, 38);
  const verifierHash = filePass.subarray(38, 54);
  for (const candidate of candidates(password)) {
    const h0 = md5(stringToUtf16Le(candidate)).subarray(0, 5);
    const repeated = new Uint8Array(16 * 21);
    for (let index = 0; index < 16; index++) {
      repeated.set(h0, index * 21);
      repeated.set(salt, index * 21 + 5);
    }
    const truncated = md5(repeated).subarray(0, 5);
    const keyFor: Rc4BlockKey = block => md5(concatUint8Arrays([truncated, writeUint32LE(block)]));
    const plain = rc4(keyFor(0), concatUint8Arrays([verifier, verifierHash]));
    if (uint8ArrayEquals(md5(plain.subarray(0, 16)), plain.subarray(16, 32))) {
      return keyFor;
    }
  }
  return refuse(password, source);
}

/** [MS-OFFCRYPTO] 2.3.5.2 key derivation and 2.3.5.6 password verification. */
function rc4CryptoApi(
  filePass: Uint8Array,
  password: string | undefined,
  source: string
): Rc4BlockKey {
  const view = new DataView(filePass.buffer, filePass.byteOffset, filePass.byteLength);
  if (filePass.length < 14) {
    throw new ExcelDecryptionError(source, "malformed", "the RC4 CryptoAPI header is truncated");
  }
  const headerSize = view.getUint32(10, true);
  const headerStart = 14;
  const verifierStart = headerStart + headerSize;
  if (headerSize < 32 || filePass.length < verifierStart + 4 + 16 + 16 + 4 + 20) {
    throw new ExcelDecryptionError(source, "malformed", "the RC4 CryptoAPI header is truncated");
  }
  const keyBits = view.getUint32(headerStart + 16, true) || 40;
  const saltSize = view.getUint32(verifierStart, true);
  if (saltSize !== 16) {
    throw new ExcelDecryptionError(source, "malformed", `the salt is ${saltSize} bytes, not 16`);
  }
  const salt = filePass.subarray(verifierStart + 4, verifierStart + 20);
  const verifier = filePass.subarray(verifierStart + 20, verifierStart + 36);
  const hashSize = view.getUint32(verifierStart + 36, true);
  // The verifier hash is SHA-1's, 20 bytes ([MS-OFFCRYPTO] 2.3.4.9); anything else is not a header Excel wrote.
  if (hashSize !== 20) {
    throw new ExcelDecryptionError(
      source,
      "malformed",
      `the verifier hash is ${hashSize} bytes, not SHA-1's 20`
    );
  }
  const verifierHash = filePass.subarray(verifierStart + 40, verifierStart + 60);
  for (const candidate of candidates(password)) {
    const keyFor = cryptoApiBlockKey(salt, candidate, keyBits);
    const plain = rc4(keyFor(0), concatUint8Arrays([verifier, verifierHash]));
    if (uint8ArrayEquals(hash("sha1", plain.subarray(0, 16)), plain.subarray(16, 16 + 20))) {
      return keyFor;
    }
  }
  return refuse(password, source);
}

/** XOR obfuscation: the first candidate password whose key and verifier are the header's decrypts the stream. */
function deobfuscate(
  stream: Uint8Array,
  key: number,
  verifier: number,
  password: string | undefined,
  source: string
): Uint8Array {
  for (const candidate of candidates(password)) {
    for (const bytes of xorPasswordCandidates(candidate)) {
      if (xorKey(bytes) === key && xorPasswordVerifier(bytes) === verifier) {
        return deobfuscateWorkbookStream(stream, xorArray(bytes));
      }
    }
  }
  return refuse(password, source);
}

function refuse(password: string | undefined, source: string): never {
  if (password === undefined) {
    throw new ExcelEncryptedError(source);
  }
  throw new ExcelDecryptionError(source, "password", "the password is incorrect");
}
