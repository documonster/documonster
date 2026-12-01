/**
 * Encrypting a BIFF8 workbook stream with RC4 CryptoAPI — what Excel 2003 and later write for "password to open"
 * in an `.xls` ([MS-OFFCRYPTO] 2.3.5, [MS-XLS] 2.2.10). The counterpart of `xls/read/crypto.ts`.
 *
 * The stream is written in the clear first, with a `FilePass` record of {@link FILE_PASS_SIZE} bytes reserved after
 * the globals' `BOF` (so every offset the writer computed — `BoundSheet8.lbPlyPos`, `Index`, `DbCell`, `ExtSST` — is
 * already final); {@link encryptWorkbookStream} then fills that record in and encrypts every record payload except
 * the ones [MS-XLS] 2.2.10 keeps in the clear. The key stream is positional: it is re-keyed every 1,024 bytes of the
 * *stream*, by block number, and record headers advance it without being encrypted.
 */
import { ExcelError } from "@excel/errors";
import { cryptoApiBlockKey, transformWorkbookStream } from "@excel/xls/biff/rc4";
import { BiffId } from "@excel/xls/biff/record-ids";
import { concatUint8Arrays, stringToUtf16Le } from "@utils/binary";
import { hash, randomBytes, rc4 } from "@utils/crypto";

/** The provider Excel names in the header; its name is informational, the algorithm ids decide. */
const CSP_NAME = "Microsoft Enhanced Cryptographic Provider v1.0";
const KEY_BITS = 128;

const HEADER_SIZE = 32 + (CSP_NAME.length + 1) * 2;
/** The payload size of the `FilePass` record {@link encryptWorkbookStream} fills in. */
const FILE_PASS_SIZE = 2 + 4 + 4 + 4 + HEADER_SIZE + 4 + 16 + 16 + 4 + 20;

/** A `FilePass` payload of the right size, to reserve the record while the stream is laid out. */
export function filePassPlaceholder(): Uint8Array {
  return new Uint8Array(FILE_PASS_SIZE);
}

/**
 * `stream` — a `Workbook` stream whose first record after the globals' `BOF` is a reserved `FilePass` — encrypted
 * under `password`. `salt` is for tests; a write draws a fresh one.
 */
export function encryptWorkbookStream(
  stream: Uint8Array,
  password: string,
  salt: Uint8Array = randomBytes(16)
): Uint8Array {
  const output = new Uint8Array(stream);
  const view = new DataView(output.buffer, output.byteOffset, output.byteLength);
  const filePassAt = 4 + view.getUint16(2, true);
  if (
    view.getUint16(filePassAt, true) !== BiffId.FilePass ||
    view.getUint16(filePassAt + 2, true) !== FILE_PASS_SIZE
  ) {
    // The package writer reserves it; a stream without one is a bug there, not something a caller can cause.
    throw new ExcelError(
      "Write XLS: the workbook stream has no FilePass record reserved after its BOF"
    );
  }
  const keyFor = cryptoApiBlockKey(salt, password, KEY_BITS);
  output.set(filePass(salt, keyFor(0)), filePassAt + 4);
  return transformWorkbookStream(output, keyFor);
}

/** The `FilePass` payload: RC4 CryptoAPI version 2.2, header and verifier ([MS-OFFCRYPTO] 2.3.5.1, 2.3.5.5). */
function filePass(salt: Uint8Array, key: Uint8Array): Uint8Array {
  const verifier = randomBytes(16);
  const sealed = rc4(key, concatUint8Arrays([verifier, hash("sha1", verifier)]));
  const bytes = new Uint8Array(FILE_PASS_SIZE);
  const view = new DataView(bytes.buffer);
  let at = 0;
  const u16 = (value: number): void => {
    view.setUint16(at, value, true);
    at += 2;
  };
  const u32 = (value: number): void => {
    view.setUint32(at, value, true);
    at += 4;
  };
  u16(1); // wEncryptionType: RC4
  u16(2); // major
  u16(2); // minor
  u32(0x04); // Flags: fCryptoAPI
  u32(HEADER_SIZE);
  u32(0x04); // EncryptionHeader.Flags
  u32(0); // SizeExtra
  u32(0x6801); // AlgID: RC4
  u32(0x8004); // AlgIDHash: SHA-1
  u32(KEY_BITS);
  u32(1); // ProviderType: PROV_RSA_FULL
  u32(0);
  u32(0);
  bytes.set(stringToUtf16Le(`${CSP_NAME}\0`), at);
  at += (CSP_NAME.length + 1) * 2;
  u32(16);
  bytes.set(salt, at);
  at += 16;
  bytes.set(sealed.subarray(0, 16), at);
  at += 16;
  u32(20);
  bytes.set(sealed.subarray(16), at);
  return bytes;
}
