import { createEcCertificate } from "@test/x509-chain";
/**
 * `X509.create` from `documonster/utils`: the certificate RFC 5280 describes — version, serial,
 * names, validity, the extensions a chain is built from — signed by the key it was given, and
 * wrong material refused as `UtilsArgumentError` naming the field.
 */
import { rsaVerify } from "@utils/crypto";
import { Der, UtilsArgumentError, X509 } from "@utils/index";
import type { UtilsDerNode, UtilsX509CreateOptions } from "@utils/index";
import { certificateCommonName, certificateSpki, certificateValidity } from "@utils/x509";
import { beforeAll, describe, expect, it } from "vitest";

const RSA = {
  name: "RSASSA-PKCS1-v1_5",
  hash: "SHA-256",
  modulusLength: 2048,
  publicExponent: new Uint8Array([1, 0, 1])
} as const;

interface Keys {
  spki: Uint8Array;
  pkcs8: Uint8Array;
}

async function keys(): Promise<Keys> {
  const pair = await globalThis.crypto.subtle.generateKey(RSA, true, ["sign", "verify"]);
  return {
    spki: new Uint8Array(await globalThis.crypto.subtle.exportKey("spki", pair.publicKey)),
    pkcs8: new Uint8Array(await globalThis.crypto.subtle.exportKey("pkcs8", pair.privateKey))
  };
}

async function refusal(run: () => Promise<unknown>): Promise<UtilsArgumentError> {
  try {
    await run();
  } catch (error) {
    expect(error).toBeInstanceOf(UtilsArgumentError);
    return error as UtilsArgumentError;
  }
  throw new Error("expected a refusal");
}

/** The parts of a certificate a test reads. */
function fields(certificate: Uint8Array) {
  const [tbs, algorithm, signature] = Der.parse(certificate).children;
  const [version, serial, tbsAlgorithm, issuer, validity, subject, spki, extensionsTag] =
    tbs.children;
  const extensions = new Map<string, { critical: boolean; value: UtilsDerNode }>();
  for (const extension of extensionsTag.children[0].children) {
    const [oid, ...rest] = extension.children;
    const critical = rest.length === 2 && rest[0].bytes[0] === 0xff;
    extensions.set(Der.getOid(oid), { critical, value: Der.parse(rest[rest.length - 1].bytes) });
  }
  return {
    tbs,
    algorithm,
    signature,
    version,
    serial,
    tbsAlgorithm,
    issuer,
    validity,
    subject,
    spki,
    extensions
  };
}

const encodeNode = (node: UtilsDerNode) => Der.encode(node.tag, node.bytes);

/**
 * `certificate` with its TBSCertificate's fields replaced, the signature left as it was — for
 * material whose structure is all that is read before signing.
 */
function withTbs(
  certificate: Uint8Array,
  edit: (children: UtilsDerNode[]) => Uint8Array[]
): Uint8Array {
  const { tbs, algorithm, signature } = fields(certificate);
  return Der.sequence([
    Der.sequence(edit([...tbs.children])),
    encodeNode(algorithm),
    encodeNode(signature)
  ]);
}

/** An rsaEncryption SubjectPublicKeyInfo whose key is not an RSAPublicKey. */
const garbageRsaSpki = Der.sequence([
  Der.sequence([Der.oid("1.2.840.113549.1.1.1"), Der.null()]),
  Der.bitString(new Uint8Array([1, 2, 3, 4]))
]);

export function defineX509Suite(): void {
  describe("X509.create", () => {
    let rootKeys: Keys;
    let leafKeys: Keys;
    let root: Uint8Array;

    beforeAll(async () => {
      [rootKeys, leafKeys] = await Promise.all([keys(), keys()]);
      root = await X509.create({
        subject: {
          commonName: "Test Root",
          organization: "Example Pty Ltd",
          organizationalUnit: "QA",
          country: "AU"
        },
        publicKey: rootKeys.spki,
        signingKey: rootKeys.pkcs8,
        serialNumber: 0x1234n,
        notBefore: new Date("2026-01-01T00:00:00.900Z"),
        notAfter: new Date("2056-01-01T00:00:00Z"),
        ca: true
      });
    }, 60_000);

    const leafOptions = (): UtilsX509CreateOptions => ({
      subject: { commonName: "Test Signer" },
      publicKey: leafKeys.spki,
      signingKey: rootKeys.pkcs8,
      issuerCertificate: root
    });

    it("writes a self-signed v3 CA certificate as RFC 5280 describes it", async () => {
      const f = fields(root);
      expect(f.version.tag).toBe(0xa0);
      expect(Der.getInteger(f.version.children[0])).toBe(2n); // v3
      expect(Der.getInteger(f.serial)).toBe(0x1234n);
      expect(Der.getOid(f.tbsAlgorithm.children[0])).toBe("1.2.840.113549.1.1.11");
      expect(encodeNode(f.tbsAlgorithm)).toEqual(encodeNode(f.algorithm));
      expect(encodeNode(f.issuer)).toEqual(encodeNode(f.subject));
      expect(encodeNode(f.spki)).toEqual(rootKeys.spki);

      // C, O, OU, CN — one attribute per RDN; countryName a PrintableString, the rest UTF8String.
      const attributes = f.subject.children.map(rdn => rdn.children[0].children);
      expect(attributes.map(([oid]) => Der.getOid(oid))).toEqual([
        "2.5.4.6",
        "2.5.4.10",
        "2.5.4.11",
        "2.5.4.3"
      ]);
      expect(attributes.map(([, value]) => value.tag)).toEqual([0x13, 0x0c, 0x0c, 0x0c]);
      expect(certificateCommonName(root)).toBe("Test Root");

      // Validity to the second; 2056 is past UTCTime's range.
      expect(f.validity.children.map(t => t.tag)).toEqual([0x17, 0x18]);
      expect(certificateValidity(root)).toEqual({
        notBefore: new Date("2026-01-01T00:00:00Z"),
        notAfter: new Date("2056-01-01T00:00:00Z")
      });

      const basic = f.extensions.get("2.5.29.19")!;
      expect(basic.critical).toBe(true);
      expect(basic.value.children.map(c => c.bytes[0])).toEqual([0xff]); // cA TRUE
      const usage = f.extensions.get("2.5.29.15")!;
      expect(usage.critical).toBe(true);
      expect([...usage.value.bytes]).toEqual([1, 0x06]); // keyCertSign, cRLSign
      const ski = f.extensions.get("2.5.29.14")!;
      expect(ski.critical).toBe(false);
      expect(ski.value.bytes).toHaveLength(20);
      // A self-signed certificate is its own authority.
      expect(f.extensions.get("2.5.29.35")!.value.children[0].bytes).toEqual(ski.value.bytes);

      expect(await rsaVerify(rootKeys.spki, f.signature.bytes.subarray(1), encodeNode(f.tbs))).toBe(
        true
      );
    });

    it("issues an end-entity certificate in the issuer's name, linked by key identifier", async () => {
      const leaf = await X509.create({
        ...leafOptions(),
        notBefore: new Date("2026-06-01T00:00:00Z")
      });
      const f = fields(leaf);
      const r = fields(root);
      expect(encodeNode(f.issuer)).toEqual(encodeNode(r.subject));
      expect(encodeNode(f.spki)).toEqual(leafKeys.spki);
      expect(f.extensions.get("2.5.29.35")!.value.children[0].bytes).toEqual(
        r.extensions.get("2.5.29.14")!.value.bytes
      );
      // basicConstraints present and empty (cA DEFAULT FALSE); keyUsage digitalSignature.
      expect(f.extensions.get("2.5.29.19")!.value.children).toHaveLength(0);
      expect([...f.extensions.get("2.5.29.15")!.value.bytes]).toEqual([7, 0x80]);
      expect(
        await rsaVerify(certificateSpki(root), f.signature.bytes.subarray(1), encodeNode(f.tbs))
      ).toBe(true);

      // Default validity: a year from notBefore.
      expect(certificateValidity(leaf)).toEqual({
        notBefore: new Date("2026-06-01T00:00:00Z"),
        notAfter: new Date("2027-06-01T00:00:00Z")
      });
    });

    it("defaults the serial number to 16 random octets, positive", async () => {
      const serials = await Promise.all(
        [0, 1].map(async () => Der.getInteger(fields(await X509.create(leafOptions())).serial))
      );
      for (const serial of serials) {
        expect(serial > 0n && serial < 1n << 128n).toBe(true);
      }
      expect(serials[0]).not.toBe(serials[1]);
    });

    it("certifies a key of any algorithm when an RSA issuer signs", async () => {
      const ec = await createEcCertificate({ certificate: root, privateKey: rootKeys.pkcs8 });
      expect(certificateCommonName(ec)).toBe("documonster test ec");
      const spki = fields(ec).spki;
      expect(Der.getOid(spki.children[0].children[0])).toBe("1.2.840.10045.2.1"); // id-ecPublicKey
    });

    it("refuses options of the wrong type, naming the field", async () => {
      const cases: [() => Promise<unknown>, string][] = [
        [() => X509.create(undefined as never), "options"],
        [
          () => X509.create({ ...leafOptions(), subject: { commonName: "" } }),
          "options.subject.commonName"
        ],
        [
          () => X509.create({ ...leafOptions(), subject: { commonName: "x", country: "AUS" } }),
          "options.subject.country"
        ],
        [() => X509.create({ ...leafOptions(), publicKey: "x" as never }), "options.publicKey"],
        [() => X509.create({ ...leafOptions(), serialNumber: 0n }), "options.serialNumber"],
        [() => X509.create({ ...leafOptions(), serialNumber: 1n << 160n }), "options.serialNumber"],
        [() => X509.create({ ...leafOptions(), serialNumber: 5 as never }), "options.serialNumber"],
        [
          () => X509.create({ ...leafOptions(), notBefore: new Date(Number.NaN) }),
          "options.notBefore"
        ],
        [() => X509.create({ ...leafOptions(), ca: "yes" as never }), "options.ca"]
      ];
      for (const [run, field] of cases) {
        const error = await refusal(run);
        expect(error.field).toBe(field);
        expect(error.message.startsWith(`X509.create: ${field} must be `)).toBe(true);
      }
    });

    it("refuses a validity that ends before it starts, or past GeneralizedTime", async () => {
      const at = new Date("2026-06-01T00:00:00Z");
      const backwards = await refusal(() =>
        X509.create({ ...leafOptions(), notBefore: at, notAfter: new Date(at.getTime() + 999) })
      );
      expect(backwards.field).toBe("options.notAfter");
      const overflow = await refusal(() =>
        X509.create({ ...leafOptions(), notBefore: new Date("9999-06-01T00:00:00Z") })
      );
      // The caller gave no notAfter; it is the notBefore that leaves no room for the default.
      expect(overflow.field).toBe("options.notBefore");
      expect(overflow.message).toBe(
        'X509.create: options.notBefore must be a time a year before the year 10000 when options.notAfter is omitted, got "9999-06-01T00:00:00.000Z"'
      );
      const late = await refusal(() =>
        X509.create({ ...leafOptions(), notAfter: new Date("+010000-01-01T00:00:00Z") })
      );
      expect(late.field).toBe("options.notAfter");
    });

    it("refuses material that is not what it names, before signing", async () => {
      const cases: [Partial<UtilsX509CreateOptions>, string, RegExp][] = [
        [
          { publicKey: Der.sequence([Der.null()]) },
          "options.publicKey",
          /is not a DER SubjectPublicKeyInfo — /
        ],
        [{ signingKey: root }, "options.signingKey", /is not a DER PKCS#8 RSA private key — /],
        [
          { issuerCertificate: Der.sequence([Der.integer(1)]) },
          "options.issuerCertificate",
          /is not a DER X\.509 certificate — /
        ]
      ];
      for (const [patch, field, message] of cases) {
        const error = await refusal(() => X509.create({ ...leafOptions(), ...patch }));
        expect(error.field).toBe(field);
        expect(error.message).toMatch(message);
      }
    });

    it("refuses material with bytes after it, which would be written into the certificate", async () => {
      const cases: [Partial<UtilsX509CreateOptions>, string][] = [
        [{ publicKey: new Uint8Array([...leafKeys.spki, 0, 0]) }, "options.publicKey"],
        [{ signingKey: new Uint8Array([...rootKeys.pkcs8, 0]) }, "options.signingKey"],
        [{ issuerCertificate: new Uint8Array([...root, 0]) }, "options.issuerCertificate"]
      ];
      for (const [patch, field] of cases) {
        const error = await refusal(() => X509.create({ ...leafOptions(), ...patch }));
        expect(error.field).toBe(field);
        expect(error.message).toMatch(/bytes? after the element/);
      }
    });

    it("refuses an RSA key the platform cannot import as the option that holds it", async () => {
      const selfSigned = await refusal(() =>
        X509.create({
          subject: { commonName: "x" },
          publicKey: garbageRsaSpki,
          signingKey: rootKeys.pkcs8
        })
      );
      expect(selfSigned.field).toBe("options.publicKey");
      expect(selfSigned.message).toMatch(
        /^X509\.create: options\.publicKey is an RSA public key the platform cannot import — /
      );
      // The issuer's key is read from its certificate, at the SubjectPublicKeyInfo's place.
      const issuer = withTbs(root, children => {
        const encoded = children.map(encodeNode);
        encoded[6] = garbageRsaSpki;
        return encoded;
      });
      const issued = await refusal(() =>
        X509.create({ ...leafOptions(), issuerCertificate: issuer })
      );
      expect(issued.field).toBe("options.issuerCertificate");
      expect(issued.message).toMatch(/holds an RSA public key the platform cannot import — /);
      // An rsaEncryption algorithm with no key at all is refused as structure, before signing.
      const keyless = withTbs(root, children => {
        const encoded = children.map(encodeNode);
        encoded[6] = Der.sequence([Der.sequence([Der.oid("1.2.840.113549.1.1.1"), Der.null()])]);
        return encoded;
      });
      const noKey = await refusal(() =>
        X509.create({ ...leafOptions(), issuerCertificate: keyless })
      );
      expect(noKey.field).toBe("options.issuerCertificate");
      expect(noKey.message).toMatch(/holds no DER SubjectPublicKeyInfo — /);
    });

    it("accepts an issuer with no extensions, naming it by the identifier of its key", async () => {
      // An X.509 v1 root: no version, no extensions — a trust anchor verifiers accept.
      const v1 = withTbs(root, children => children.slice(1, 7).map(encodeNode));
      const leaf = fields(await X509.create({ ...leafOptions(), issuerCertificate: v1 }));
      // RFC 5280 §4.2.1.2 method (1), as the root's own subjectKeyIdentifier was computed.
      expect(leaf.extensions.get("2.5.29.35")!.value.children[0].bytes).toEqual(
        fields(root).extensions.get("2.5.29.14")!.value.bytes
      );
    });

    it("refuses an issuer whose keyUsage lacks keyCertSign", async () => {
      const extension = (oid: string, value: Uint8Array) =>
        Der.sequence([Der.oid(oid), Der.boolean(true), Der.octetString(value)]);
      const issuer = withTbs(root, children => [
        ...children.slice(0, 7).map(encodeNode),
        Der.explicit(
          3,
          Der.sequence([
            extension("2.5.29.19", Der.sequence([Der.boolean(true)])),
            extension("2.5.29.15", Der.bitString(new Uint8Array([0x80]), { unusedBits: 7 }))
          ])
        )
      ]);
      const error = await refusal(() =>
        X509.create({ ...leafOptions(), issuerCertificate: issuer })
      );
      expect(error.message).toBe(
        "X509.create: options.issuerCertificate cannot issue certificates — its keyUsage does not include keyCertSign"
      );
    });

    it("writes the same certificate for the same input", async () => {
      const options = {
        ...leafOptions(),
        serialNumber: 7n,
        notBefore: new Date("2026-01-01T00:00:00Z")
      };
      expect(await X509.create(options)).toEqual(await X509.create(options));
    });

    it("refuses an issuer whose key is not RSA, and a self-signed key that is not", async () => {
      const ec = await createEcCertificate({ certificate: root, privateKey: rootKeys.pkcs8 });
      const issuer = await refusal(() => X509.create({ ...leafOptions(), issuerCertificate: ec }));
      expect(issuer.field).toBe("options.issuerCertificate");
      const ecSpki = encodeNode(fields(ec).spki);
      const selfSigned = await refusal(() =>
        X509.create({ subject: { commonName: "x" }, publicKey: ecSpki, signingKey: rootKeys.pkcs8 })
      );
      expect(selfSigned.field).toBe("options.publicKey");
    });

    it("refuses an issuer certificate that cannot issue", async () => {
      const leaf = await X509.create({ ...leafOptions(), signingKey: rootKeys.pkcs8 });
      const error = await refusal(() =>
        X509.create({
          subject: { commonName: "Grandchild" },
          publicKey: rootKeys.spki,
          signingKey: leafKeys.pkcs8,
          issuerCertificate: leaf
        })
      );
      expect(error.field).toBe("options.issuerCertificate");
      expect(error.message).toBe(
        "X509.create: options.issuerCertificate cannot issue certificates — its basicConstraints do not mark it a CA"
      );
    });

    it("refuses a signing key that is not the issuer's, or not the self-signed subject's", async () => {
      const notIssuers = await refusal(() =>
        X509.create({ ...leafOptions(), signingKey: leafKeys.pkcs8 })
      );
      expect(notIssuers.field).toBe("options.signingKey");
      expect(notIssuers.message).toBe(
        "X509.create: options.signingKey is not the private key of options.issuerCertificate"
      );
      const notOwn = await refusal(() =>
        X509.create({
          subject: { commonName: "x" },
          publicKey: leafKeys.spki,
          signingKey: rootKeys.pkcs8
        })
      );
      expect(notOwn.message).toBe(
        "X509.create: options.signingKey is not the private key of options.publicKey"
      );
    });
  });
}
