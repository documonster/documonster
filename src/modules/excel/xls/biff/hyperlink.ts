/**
 * The identifiers of a `Hyperlink Object` ([MS-OSHARED] 2.3.7.1), shared by the `.xls` reader and writer.
 */

import { guidBytes } from "@excel/xls/biff/guid";

/** `StdHlink` {79EAC9D0-BAF9-11CE-8C82-00AA004BA90B}. */
export const HLINK_CLSID = /* @__PURE__ */ guidBytes("79EAC9D0-BAF9-11CE-8C82-00AA004BA90B");
/** `URLMoniker` {79EAC9E0-BAF9-11CE-8C82-00AA004BA90B}. */
export const URL_MONIKER = /* @__PURE__ */ guidBytes("79EAC9E0-BAF9-11CE-8C82-00AA004BA90B");
/** `FileMoniker` {00000303-0000-0000-C000-000000000046}. */
export const FILE_MONIKER = /* @__PURE__ */ guidBytes("00000303-0000-0000-C000-000000000046");

/** The `Hyperlink Object` flags ([MS-OSHARED] 2.3.7.1). */
export const HyperlinkFlag = {
  HasMoniker: 0x01,
  IsAbsolute: 0x02,
  SiteGaveDisplayName: 0x04,
  HasLocationStr: 0x08,
  HasDisplayName: 0x10,
  HasFrameName: 0x80,
  MonikerSavedAsStr: 0x100
} as const;
