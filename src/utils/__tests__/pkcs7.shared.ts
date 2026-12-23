import { createChain, createEcCertificate, createIdentity } from "@test/x509-chain";
import type { TestChain, TestIdentity } from "@test/x509-chain";
/**
 * `Pkcs7` from `documonster/utils`: the SignedData it builds reads back through the parser PDF
 * verifies with, is DER (every SET OF sorted, the signed attributes signed as embedded), carries
 * the chain it is given, and refuses wrong material as `UtilsArgumentError` naming the field.
 *
 * Shared by the Node run (`pkcs7.test.ts`) and the browser run (`browser/pkcs7.test.ts`): signing
 * is `node:crypto` in one and Web Crypto in the other.
 */
import { parseCmsSignedData } from "@utils/cms";
import { rsaVerify, sha256 } from "@utils/crypto";
import { TAG_SET, asn1Parse, asn1Reencode, compareDer, decodeOid } from "@utils/der";
import type { Asn1Node } from "@utils/der";
import { Der, Pkcs7, UtilsArgumentError, isUtilsError } from "@utils/index";
import { certificateSpki } from "@utils/x509";
import { beforeAll, describe, expect, it } from "vitest";

const DATA = new TextEncoder().encode('{"pass.json":"0123456789abcdef"}');
const AT = new Date("2026-06-01T12:34:56.789Z");

async function refusal(run: () => Promise<unknown>): Promise<UtilsArgumentError> {
  try {
    await run();
  } catch (error) {
    expect(error).toBeInstanceOf(UtilsArgumentError);
    expect(isUtilsError(error)).toBe(true);
    return error as UtilsArgumentError;
  }
  throw new Error("expected a refusal");
}

/** The parts of a ContentInfo → SignedData a test reads. */
function structure(der: Uint8Array): {
  signedData: Asn1Node;
  digestAlgorithms: Asn1Node;
  certificates: Asn1Node;
  signerInfo: Asn1Node;
  signedAttrs: Asn1Node;
} {
  const root = asn1Parse(der);
  expect(decodeOid(root.children[0].bytes)).toBe("1.2.840.113549.1.7.2");
  expect(root.children[1].tag).toBe(0xa0);
  const signedData = root.children[1].children[0];
  const [version, digestAlgorithms, encap, certificates, signerInfos] = signedData.children;
  expect(signedData.children).toHaveLength(5);
  expect([...version.bytes]).toEqual([1]);
  // Detached: encapContentInfo is id-data with no eContent.
  expect(encap.children).toHaveLength(1);
  expect(decodeOid(encap.children[0].bytes)).toBe("1.2.840.113549.1.7.1");
  expect(signerInfos.tag).toBe(TAG_SET);
  expect(signerInfos.children).toHaveLength(1);
  const signerInfo = signerInfos.children[0];
  return {
    signedData,
    digestAlgorithms,
    certificates,
    signerInfo,
    signedAttrs: signerInfo.children[3]
  };
}

function expectSorted(nodes: readonly Asn1Node[]): void {
  const encodings = nodes.map(asn1Reencode);
  const sorted = [...encodings].sort(compareDer);
  expect(encodings).toEqual(sorted);
}

function attribute(signedAttrs: Asn1Node, oid: string): Asn1Node {
  const found = signedAttrs.children.find(attr => decodeOid(attr.children[0].bytes) === oid);
  expect(found).toBeDefined();
  return found!.children[1].children[0];
}

export function definePkcs7Suite(): void {
  describe("Pkcs7.signDetached", () => {
    let chain: TestChain;
    let stranger: TestIdentity;

    beforeAll(async () => {
      chain = await createChain();
      stranger = await createIdentity("documonster test stranger", 7, { ca: false });
    }, 60_000);

    const signer = () => ({
      certificate: chain.leaf.certificate,
      privateKey: chain.leaf.privateKey
    });

    it("round-trips through the CMS parser: the signer by IssuerAndSerialNumber, the digest, the signature", async () => {
      const signature = await Pkcs7.signDetached(DATA, signer());
      const parsed = parseCmsSignedData(signature);
      expect(parsed.certificate).toEqual(chain.leaf.certificate);
      expect(parsed.digestAlgorithmOid).toBe("2.16.840.1.101.3.4.2.1");
      expect(parsed.messageDigest).toEqual(sha256(DATA));
      expect(
        await rsaVerify(
          certificateSpki(chain.leaf.certificate),
          parsed.signature,
          parsed.signedAttrsRaw
        )
      ).toBe(true);

      const { signerInfo } = structure(signature);
      const [version, sid, digestAlgorithm, , signatureAlgorithm] = signerInfo.children;
      expect([...version.bytes]).toEqual([1]);
      expect(sid.tag).toBe(0x30); // IssuerAndSerialNumber, not a [0] subjectKeyIdentifier
      expect(decodeOid(digestAlgorithm.children[0].bytes)).toBe("2.16.840.1.101.3.4.2.1");
      expect(decodeOid(signatureAlgorithm.children[0].bytes)).toBe("1.2.840.113549.1.1.11");
    });

    it("signs exactly the SET form of the [0] IMPLICIT signed attributes, sorted, with the three RFC 5652 attributes", async () => {
      const signature = await Pkcs7.signDetached(DATA, { ...signer(), signingTime: AT });
      const { signedAttrs } = structure(signature);
      expect(signedAttrs.tag).toBe(0xa0);
      const parsed = parseCmsSignedData(signature);
      expect(parsed.signedAttrsRaw[0]).toBe(TAG_SET);
      expect(asn1Parse(parsed.signedAttrsRaw).bytes).toEqual(signedAttrs.bytes);

      expect(new Set(signedAttrs.children.map(attr => decodeOid(attr.children[0].bytes)))).toEqual(
        new Set(["1.2.840.113549.1.9.3", "1.2.840.113549.1.9.4", "1.2.840.113549.1.9.5"])
      );
      expectSorted(signedAttrs.children);
      expect(decodeOid(attribute(signedAttrs, "1.2.840.113549.1.9.3").bytes)).toBe(
        "1.2.840.113549.1.7.1"
      );
      expect(attribute(signedAttrs, "1.2.840.113549.1.9.4").bytes).toEqual(sha256(DATA));
    });

    it("embeds the signer and every additional certificate once, sorted, under [0] IMPLICIT", async () => {
      const { leaf, intermediate, root } = chain;
      const signature = await Pkcs7.signDetached(DATA, {
        ...signer(),
        additionalCertificates: [root.certificate, intermediate.certificate, leaf.certificate],
        signingTime: AT
      });
      const { certificates, digestAlgorithms } = structure(signature);
      // [0] IMPLICIT SET OF: the certificates sit directly under the tag, not inside a SET.
      expect(certificates.tag).toBe(0xa0);
      const embedded = certificates.children.map(asn1Reencode);
      expect(embedded).toHaveLength(3);
      for (const certificate of [leaf, intermediate, root].map(id => id.certificate)) {
        expect(embedded).toContainEqual(certificate);
      }
      expectSorted(certificates.children);
      expectSorted(digestAlgorithms.children);
      expect(parseCmsSignedData(signature).certificate).toEqual(leaf.certificate);

      const reordered = await Pkcs7.signDetached(DATA, {
        ...signer(),
        additionalCertificates: [intermediate.certificate, root.certificate],
        signingTime: AT
      });
      expect(reordered).toEqual(signature);
    });

    it("is deterministic for a fixed signingTime, and the default is now", async () => {
      const first = await Pkcs7.signDetached(DATA, { ...signer(), signingTime: AT });
      expect(await Pkcs7.signDetached(DATA, { ...signer(), signingTime: AT })).toEqual(first);

      const before = Math.floor(Date.now() / 1000) * 1000;
      const { signedAttrs } = structure(await Pkcs7.signDetached(DATA, signer()));
      const after = Date.now();
      const text = new TextDecoder().decode(attribute(signedAttrs, "1.2.840.113549.1.9.5").bytes);
      const match = /^(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)Z$/.exec(text)!;
      const [, yy, mo, dd, hh, mi, ss] = match.map(Number);
      const written = Date.UTC(2000 + yy, mo - 1, dd, hh, mi, ss);
      expect(written).toBeGreaterThanOrEqual(before);
      expect(written).toBeLessThanOrEqual(after);
    });

    it("writes signingTime as UTCTime for 1950–2049 and GeneralizedTime outside, to the second", async () => {
      const cases: [string, number, string][] = [
        ["1949-12-31T23:59:59.999Z", 0x18, "19491231235959Z"],
        ["1950-01-01T00:00:00Z", 0x17, "500101000000Z"],
        ["2026-06-01T12:34:56.789Z", 0x17, "260601123456Z"],
        ["2049-12-31T23:59:59Z", 0x17, "491231235959Z"],
        ["2050-01-01T00:00:00Z", 0x18, "20500101000000Z"],
        ["0800-02-03T04:05:06Z", 0x18, "08000203040506Z"]
      ];
      for (const [iso, tag, text] of cases) {
        const signature = await Pkcs7.signDetached(DATA, {
          ...signer(),
          signingTime: new Date(iso)
        });
        const time = attribute(structure(signature).signedAttrs, "1.2.840.113549.1.9.5");
        expect({ iso, tag: time.tag, text: new TextDecoder().decode(time.bytes) }).toEqual({
          iso,
          tag,
          text
        });
        expectSorted(structure(signature).signedAttrs.children);
      }
    });

    it("signs the bytes as they were when called, not as the caller changes them later", async () => {
      const data = new Uint8Array(DATA);
      const pending = Pkcs7.signDetached(data, signer());
      data.fill(0);
      expect(parseCmsSignedData(await pending).messageDigest).toEqual(sha256(DATA));
    });

    it("refuses arguments of the wrong type, naming the field", async () => {
      const cases: [() => Promise<unknown>, string][] = [
        [() => Pkcs7.signDetached("data" as never, signer()), "data"],
        [() => Pkcs7.signDetached(new ArrayBuffer(4) as never, signer()), "data"],
        [() => Pkcs7.signDetached(DATA, undefined as never), "options"],
        [
          () => Pkcs7.signDetached(DATA, { ...signer(), certificate: [1] as never }),
          "options.certificate"
        ],
        [
          () => Pkcs7.signDetached(DATA, { ...signer(), privateKey: undefined as never }),
          "options.privateKey"
        ],
        [
          () =>
            Pkcs7.signDetached(DATA, {
              ...signer(),
              additionalCertificates: chain.root.certificate as never
            }),
          "options.additionalCertificates"
        ],
        [
          () =>
            Pkcs7.signDetached(DATA, {
              ...signer(),
              additionalCertificates: [chain.root.certificate, "x" as never]
            }),
          "options.additionalCertificates[1]"
        ],
        [
          () => Pkcs7.signDetached(DATA, { ...signer(), signingTime: "2026-01-01" as never }),
          "options.signingTime"
        ],
        [
          () => Pkcs7.signDetached(DATA, { ...signer(), signingTime: new Date(Number.NaN) }),
          "options.signingTime"
        ],
        [
          () =>
            Pkcs7.signDetached(DATA, {
              ...signer(),
              signingTime: new Date("+010000-01-01T00:00:00Z")
            }),
          "options.signingTime"
        ]
      ];
      for (const [run, field] of cases) {
        const error = await refusal(run);
        expect(error.field).toBe(field);
        expect(error.message.startsWith(`Pkcs7.signDetached: ${field} must be `)).toBe(true);
      }
    });

    it("refuses bytes that are not a DER certificate or a PKCS #8 RSA key, before signing", async () => {
      const garbage = new Uint8Array([0x30, 0x03, 0x02, 0x01, 0x01]);
      const certificate = await refusal(() =>
        Pkcs7.signDetached(DATA, { ...signer(), certificate: garbage })
      );
      expect(certificate.field).toBe("options.certificate");
      expect(certificate.message).toMatch(
        /^Pkcs7\.signDetached: options\.certificate is not a DER X\.509 certificate — /
      );

      const additional = await refusal(() =>
        Pkcs7.signDetached(DATA, {
          ...signer(),
          additionalCertificates: [chain.root.certificate, new Uint8Array([0x30])]
        })
      );
      expect(additional.field).toBe("options.additionalCertificates[1]");

      // A certificate in the key's place: a SEQUENCE, but not a PrivateKeyInfo.
      const key = await refusal(() =>
        Pkcs7.signDetached(DATA, { ...signer(), privateKey: chain.leaf.certificate })
      );
      expect(key.field).toBe("options.privateKey");
      expect(key.message).toMatch(/is not a DER PKCS#8 RSA private key — /);
    });

    it("refuses a certificate whose key is not RSA", async () => {
      const ec = await createEcCertificate(chain.intermediate);
      const error = await refusal(() => Pkcs7.signDetached(DATA, { ...signer(), certificate: ec }));
      expect(error.field).toBe("options.certificate");
      expect(error.message).toMatch(/not a certificate for an RSA key/);
    });

    it("refuses a certificate whose RSA key the platform cannot import, as options.certificate", async () => {
      // The leaf with its SubjectPublicKeyInfo swapped for an rsaEncryption one holding no
      // RSAPublicKey: its structure is a certificate for an RSA key, its key is not one.
      const [tbs, algorithm, signatureValue] = asn1Parse(chain.leaf.certificate).children;
      const fields = tbs.children.map(asn1Reencode);
      fields[6] = Der.sequence([
        Der.sequence([Der.oid("1.2.840.113549.1.1.1"), Der.null()]),
        Der.bitString(new Uint8Array([1, 2, 3, 4]))
      ]);
      const certificate = Der.sequence([
        Der.sequence(fields),
        asn1Reencode(algorithm),
        asn1Reencode(signatureValue)
      ]);
      const error = await refusal(() => Pkcs7.signDetached(DATA, { ...signer(), certificate }));
      expect(error.field).toBe("options.certificate");
      expect(error.message).toMatch(
        /^Pkcs7\.signDetached: options\.certificate holds an RSA public key the platform cannot import — /
      );
      expect(error.cause).toBeDefined();
    });

    it("refuses a key that is not the certificate's, rather than return a signature nothing verifies", async () => {
      const error = await refusal(() =>
        Pkcs7.signDetached(DATA, {
          certificate: chain.leaf.certificate,
          privateKey: stranger.privateKey
        })
      );
      expect(error.field).toBe("options.privateKey");
      expect(error.message).toBe(
        "Pkcs7.signDetached: options.privateKey is not the private key of options.certificate"
      );
    });

    it("refuses a PKCS #8 RSA key the platform cannot import, with the platform's error as cause", async () => {
      // A well-formed PrivateKeyInfo for rsaEncryption whose RSAPrivateKey is empty.
      const hollow = new Uint8Array([
        0x30, 0x16, 0x02, 0x01, 0x00, 0x30, 0x0d, 0x06, 0x09, 0x2a, 0x86, 0x48, 0x86, 0xf7, 0x0d,
        0x01, 0x01, 0x01, 0x05, 0x00, 0x04, 0x02, 0x30, 0x00
      ]);
      const error = await refusal(() =>
        Pkcs7.signDetached(DATA, { ...signer(), privateKey: hollow })
      );
      expect(error.field).toBe("options.privateKey");
      expect(error.message).toMatch(/is not an RSA private key the platform can import — /);
      expect(error.cause).toBeDefined();
    });
  });
}
