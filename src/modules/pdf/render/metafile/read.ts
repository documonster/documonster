/** Reading a metafile, whichever of the two formats it is in. */

import { readEmf } from "@pdf/render/metafile/emf";
import type { MetafilePicture } from "@pdf/render/metafile/picture";
import { readWmf } from "@pdf/render/metafile/wmf";

/** The picture formats a page draws as vectors. */
export type MetafileFormat = "emf" | "wmf";

export function isMetafileFormat(format: string | undefined): format is MetafileFormat {
  return format === "emf" || format === "wmf";
}

/** The picture an EMF or a WMF draws, or `undefined` when the data is not one this reads. */
export function readMetafile(
  data: Uint8Array,
  format: MetafileFormat
): MetafilePicture | undefined {
  return format === "emf" ? readEmf(data) : readWmf(data);
}
