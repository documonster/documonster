/**
 * Edit a TAR header the writer refuses to produce (a `..` name, a type it does not know) and
 * recompute its checksum, so a test can extract what a hostile or foreign archive holds.
 */
const encoder = new TextEncoder();

/** Apply `edit` to the header of the member called `name`, then fix that header's checksum. */
export function editTarHeader(
  tar: Uint8Array,
  name: string,
  edit: (header: Uint8Array) => void
): Uint8Array {
  const bytes = new Uint8Array(tar);
  const wanted = encoder.encode(name + "\0");
  for (let at = 0; at + 512 <= bytes.length; at += 512) {
    const header = bytes.subarray(at, at + 512);
    if (wanted.every((byte, i) => header[i] === byte)) {
      edit(header);
      header.fill(0x20, 148, 156);
      const sum = header.reduce((total, byte) => total + byte, 0);
      header.set(encoder.encode(sum.toString(8).padStart(6, "0") + "\0 "), 148);
      return bytes;
    }
  }
  throw new Error(`no TAR header for ${name}`);
}

/** Write `text` at the start of a header's name field. */
export function setTarName(header: Uint8Array, text: string): void {
  header.set(encoder.encode(text));
}

/** Set a header's type flag. */
export function setTarType(header: Uint8Array, type: string): void {
  header.set(encoder.encode(type), 156);
}
