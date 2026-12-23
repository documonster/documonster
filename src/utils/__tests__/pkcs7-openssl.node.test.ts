/**
 * `Pkcs7.signDetached` checked by an independent verifier: OpenSSL's `cms -verify` builds the
 * chain root → intermediate → leaf from the certificates the signature carries, which is what
 * Apple Wallet does with a pass's WWDR intermediate.
 *
 * Node-only, because it runs a process. Skipped when `openssl` is not installed.
 */
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { createChain, toPem } from "@test/x509-chain";
import type { TestChain } from "@test/x509-chain";
import { Pkcs7 } from "@utils/index";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const hasOpenssl = spawnSync("openssl", ["version"], { encoding: "utf8" }).status === 0;
const DATA = new TextEncoder().encode('{"pass.json":"0123456789abcdef"}');

describe.skipIf(!hasOpenssl)("Pkcs7.signDetached — openssl cms -verify", () => {
  let chain: TestChain;
  let dir: string;

  beforeAll(async () => {
    chain = await createChain();
    dir = mkdtempSync(join(tmpdir(), "documonster-pkcs7-"));
    writeFileSync(join(dir, "root.pem"), toPem(chain.root.certificate));
  }, 60_000);

  afterAll(() => {
    rmSync(dir, { recursive: true, force: true });
  });

  function verify(signature: Uint8Array, content: Uint8Array): { ok: boolean; output: string } {
    writeFileSync(join(dir, "signature.der"), signature);
    writeFileSync(join(dir, "content.bin"), content);
    const run = spawnSync(
      "openssl",
      [
        "cms",
        "-verify",
        "-binary",
        "-inform",
        "DER",
        "-in",
        join(dir, "signature.der"),
        "-content",
        join(dir, "content.bin"),
        "-CAfile",
        join(dir, "root.pem"),
        "-purpose",
        "any",
        "-out",
        join(dir, "verified.bin")
      ],
      { encoding: "utf8" }
    );
    return { ok: run.status === 0, output: `${run.stdout}${run.stderr}` };
  }

  it("verifies a leaf signature through the intermediate it carries", async () => {
    const signature = await Pkcs7.signDetached(DATA, {
      certificate: chain.leaf.certificate,
      privateKey: chain.leaf.privateKey,
      additionalCertificates: [chain.intermediate.certificate]
    });
    const result = verify(signature, DATA);
    expect(result.output).toMatch(/Verification successful/);
    expect(result.ok).toBe(true);
  });

  it("fails on tampered content", async () => {
    const signature = await Pkcs7.signDetached(DATA, {
      certificate: chain.leaf.certificate,
      privateKey: chain.leaf.privateKey,
      additionalCertificates: [chain.intermediate.certificate]
    });
    const tampered = new Uint8Array(DATA);
    tampered[2] ^= 1;
    const result = verify(signature, tampered);
    expect(result.ok).toBe(false);
    expect(result.output).toMatch(/digest failure|Verification failure/i);
  });

  it("fails without the intermediate: the chain cannot be built from the root alone", async () => {
    const signature = await Pkcs7.signDetached(DATA, {
      certificate: chain.leaf.certificate,
      privateKey: chain.leaf.privateKey
    });
    const result = verify(signature, DATA);
    expect(result.ok).toBe(false);
    expect(result.output).toMatch(/unable to get local issuer certificate/i);
  });
});
