/**
 * The signer's certificate in a DOCX XMLDSig signature: decoded from `<X509Certificate>`, chosen
 * by the serial number the signature names (XAdES `SigningCertificate`) when it carries a chain,
 * and read for its common name and validity — with the same X.509 reader PDF's signatures use.
 */
import { createChain } from "@test/x509-chain";
import type { TestChain } from "@test/x509-chain";
import { encodeBase64 } from "@utils/base64";
import { certificateValidity } from "@utils/x509";
import { beforeAll, describe, expect, it } from "vitest";

import { parseSignatureXml } from "../security/digital-signatures";

/** Base64 wrapped at 76 columns with CRLF, the second break escaped — as Office writes it. */
function wrapped(der: Uint8Array): string {
  const lines = encodeBase64(der).match(/.{1,76}/g) ?? [];
  return lines.map((line, i) => (i === 1 ? `${line}&#xD;\n` : `${line}\r\n`)).join("");
}

function signatureXml(certificates: readonly Uint8Array[], serial?: string): string {
  const x509 = certificates.map(der => `<X509Certificate>${wrapped(der)}</X509Certificate>`);
  const xades =
    serial === undefined
      ? ""
      : `<Object><xd:QualifyingProperties xmlns:xd="http://uri.etsi.org/01903/v1.3.2#"><xd:SignedProperties><xd:SignedSignatureProperties><xd:SigningCertificate><xd:Cert><xd:IssuerSerial><X509IssuerName>CN=documonster test intermediate</X509IssuerName><X509SerialNumber>${serial}</X509SerialNumber></xd:IssuerSerial></xd:Cert></xd:SigningCertificate></xd:SignedSignatureProperties></xd:SignedProperties></xd:QualifyingProperties></Object>`;
  return `<?xml version="1.0" encoding="UTF-8"?>
<Signature xmlns="http://www.w3.org/2000/09/xmldsig#">
  <SignedInfo/>
  <SignatureValue>AAAA</SignatureValue>
  <KeyInfo><X509Data>${x509.join("")}</X509Data></KeyInfo>
  ${xades}
</Signature>`;
}

describe("parseSignatureXml — the signer's certificate", () => {
  let chain: TestChain;

  beforeAll(async () => {
    chain = await createChain();
  }, 60_000);

  it("decodes the certificate and reports its common name and validity", () => {
    const info = parseSignatureXml(signatureXml([chain.leaf.certificate]), "sig1.xml");
    expect(info.certificate).toEqual(chain.leaf.certificate);
    expect(info.certificateCommonName).toBe("documonster test signer");
    expect(info.certificateValidity).toEqual(certificateValidity(chain.leaf.certificate));
    expect(info.cryptographicStatus).toBe("not-verified");
  });

  it("picks the certificate whose serial number the signature names, wherever it sits", () => {
    const certificates = [chain.intermediate.certificate, chain.leaf.certificate];
    const named = parseSignatureXml(signatureXml(certificates, " 3 "), "sig1.xml");
    expect(named.certificateSerialNumber).toBe(" 3 ");
    expect(named.certificate).toEqual(chain.leaf.certificate);
    expect(named.certificateCommonName).toBe("documonster test signer");

    // No serial named, or one no certificate carries: the first certificate, as before.
    for (const serial of [undefined, "99", "not a number"]) {
      const info = parseSignatureXml(signatureXml(certificates, serial), "sig1.xml");
      expect(info.certificate).toEqual(chain.intermediate.certificate);
    }
  });

  it("skips a body that is not base64 or not a certificate, and reports nothing for it", () => {
    const xml = signatureXml([]).replace(
      "<X509Data>",
      "<X509Data><X509Certificate>not base64!</X509Certificate><X509Certificate>MAMCAQE=</X509Certificate>"
    );
    const info = parseSignatureXml(xml, "sig1.xml");
    expect(info.certificate).toBeUndefined();
    expect(info.certificateCommonName).toBeUndefined();
    expect(info.certificateValidity).toBeUndefined();
    expect(info.signatureValue).toBe("AAAA");

    const skipped = parseSignatureXml(
      xml.replace(
        "</X509Data>",
        `<X509Certificate>${wrapped(chain.root.certificate)}</X509Certificate></X509Data>`
      ),
      "sig1.xml"
    );
    expect(skipped.certificateCommonName).toBe("documonster test root");
  });

  it("leaves a signature without a certificate as it was", () => {
    const info = parseSignatureXml(signatureXml([]), "sig1.xml");
    expect("certificate" in info).toBe(false);
    expect("certificateCommonName" in info).toBe(false);
    expect("certificateValidity" in info).toBe(false);
  });
});
