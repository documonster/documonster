/**
 * `documonster/utils` — format-neutral building blocks, with one behaviour on Node, Bun and every
 * browser this package supports: bytes and text the platforms offer unevenly (`Bytes`), and the
 * signing material no document format owns — the DER codec (`Der`), X.509 certificates (`X509`)
 * and detached CMS (PKCS #7) signatures (`Pkcs7`).
 *
 * `import { Bytes } from "documonster/utils"` → `Bytes.fromBase64(text)`, `Bytes.concat(parts)`, …
 * `import { Der } from "documonster/utils"` → `Der.parse(bytes)`, `Der.sequence([...])`, …
 * `import { X509 } from "documonster/utils"` → `X509.create(options)`
 * `import { Pkcs7 } from "documonster/utils"` → `Pkcs7.signDetached(data, options)`
 */

export * as Bytes from "./surface/bytes";
export * as Der from "./surface/der";
export * as Pkcs7 from "./surface/pkcs7";
export * as X509 from "./surface/x509";

export type {
  UtilsBase64Alphabet,
  UtilsDerBitStringOptions,
  UtilsDerNode,
  UtilsFromBase64Options,
  UtilsPkcs7SignOptions,
  UtilsToBase64Options,
  UtilsToTextOptions,
  UtilsX509CreateOptions,
  UtilsX509Name
} from "./surface/types";

export { UtilsError, UtilsArgumentError, isUtilsError } from "./surface/errors";

// The options every error constructor of this entry takes (`{ cause }`), named so a subclass can pass them on.
export type { BaseErrorOptions } from "./errors";
