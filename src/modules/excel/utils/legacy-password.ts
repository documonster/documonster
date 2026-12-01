/**
 * The legacy 16-bit password verifier ([MS-XLS] 2.2.9, [MS-OFFCRYPTO] 2.3.7.1): what a BIFF8 `Password` record, a
 * BIFF12 `protpwd` and the XLSX `password` / `workbookPassword` attributes hold, as four upper-case hex digits.
 *
 * It is the only form of a protection password a `.xls` can carry, so `protect` computes it beside the SHA-512 hash and
 * keeps it in the model. **It is written only where it is the only form**: to a `.xls`, and to an XLSX or XLSB whose
 * protection has no modern hash (one read from a `.xls` or an Excel 2003 file). Beside a SHA-512 hash it is left out,
 * as Excel 365 leaves it out, because it would undo the hash: the verifier has 15 bits, so a brute force finds a
 * password that opens the protection in milliseconds — and, since a short password has few verifiers, often narrows
 * down the real one, which a user may have reused elsewhere.
 *
 * Neither form makes the protection a security boundary: the file is not encrypted, and protection can be removed by
 * editing the package without any password. Use workbook encryption (`password` on write) to keep content private.
 *
 * A password longer than 15 characters is hashed whole, by the same steps, as Excel hashes it: Excel for Mac protecting
 * a sheet with `abcdefghijklmnopqrst` and saving it as `.xls` writes `CDA3`, the verifier of all twenty characters
 * (not of the first fifteen, `C6BC`, which [MS-OFFCRYPTO] 2.3.7.1's 15-character limit would suggest), and that
 * password unlocks the sheet. Up to 255 characters, the longest Excel accepts.
 *
 * `undefined` for a password Excel would not hash the same way everywhere: an empty one, one longer than 255
 * characters, or one with a character outside ASCII — whose byte is the code page of the machine that typed it:
 * `pässwörd` is `BD43` from Excel for Mac (Mac Roman) and `A7FB` in Windows-1252, so no one verifier opens it in both.
 */
export function legacyPasswordHash(password: string): string | undefined {
  if (password.length === 0 || password.length > 255 || !/^[\x20-\x7e]*$/.test(password)) {
    return undefined;
  }
  let hash = 0;
  for (let i = password.length - 1; i >= 0; i--) {
    hash = rotate(hash) ^ password.charCodeAt(i);
  }
  hash = rotate(hash) ^ password.length ^ 0xce4b;
  return hash.toString(16).toUpperCase().padStart(4, "0");
}

/** Rotate a 15-bit value left by one. */
function rotate(hash: number): number {
  return ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
}

/** A stored legacy verifier (`"CC1A"`) as a number, or `undefined` when it is not 1–4 hex digits. */
export function parseLegacyPasswordHash(text: string | undefined): number | undefined {
  return text !== undefined && /^[0-9A-Fa-f]{1,4}$/.test(text)
    ? Number.parseInt(text, 16)
    : undefined;
}

/** A verifier read from a file (non-zero) in its stored form, or `undefined` for 0 (no password). */
export function formatLegacyPasswordHash(value: number): string | undefined {
  return value === 0 ? undefined : value.toString(16).toUpperCase().padStart(4, "0");
}
