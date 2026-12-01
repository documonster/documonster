/** A GUID (`79EAC9D0-BAF9-11CE-8C82-00AA004BA90B`) in its little-endian on-disk form ([MS-DTYP] 2.3.4). */
export function guidBytes(guid: string): Uint8Array {
  const hex = guid.replaceAll("-", "");
  const bytes = new Uint8Array(16);
  const part = (start: number, length: number): number[] =>
    Array.from({ length }, (_, index) =>
      Number.parseInt(hex.slice(start + index * 2, start + index * 2 + 2), 16)
    );
  bytes.set(part(0, 4).reverse(), 0);
  bytes.set(part(8, 2).reverse(), 4);
  bytes.set(part(12, 2).reverse(), 6);
  bytes.set(part(16, 8), 8);
  return bytes;
}
