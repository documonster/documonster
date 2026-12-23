/**
 * `X509.create` checked by an independent verifier: OpenSSL builds and verifies the chain
 * root → intermediate → leaf under `-x509_strict`, which enforces RFC 5280 (key identifiers,
 * critical basicConstraints on a CA, keyUsage consistent with it), and refuses a leaf whose issuer
 * is missing or whose signature was altered.
 *
 * Node-only, because it runs a process. Skipped when `openssl` is not installed.
 */
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { createChain, createIdentity, toPem } from "@test/x509-chain";
import type { TestChain } from "@test/x509-chain";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const hasOpenssl = spawnSync("openssl", ["version"], { encoding: "utf8" }).status === 0;

describe.skipIf(!hasOpenssl)("X509.create — openssl verify -x509_strict", () => {
  let chain: TestChain;
  let dir: string;

  beforeAll(async () => {
    chain = await createChain();
    dir = mkdtempSync(join(tmpdir(), "documonster-x509-"));
  }, 60_000);

  afterAll(() => {
    rmSync(dir, { recursive: true, force: true });
  });

  function openssl(args: string[]): { ok: boolean; output: string } {
    const run = spawnSync("openssl", args, { encoding: "utf8" });
    return { ok: run.status === 0, output: `${run.stdout}${run.stderr}` };
  }

  function write(name: string, der: Uint8Array): string {
    const path = join(dir, name);
    writeFileSync(path, toPem(der));
    return path;
  }

  it("verifies the chain under RFC 5280's strict rules", () => {
    const result = openssl([
      "verify",
      "-x509_strict",
      "-CAfile",
      write("root.pem", chain.root.certificate),
      "-untrusted",
      write("intermediate.pem", chain.intermediate.certificate),
      write("leaf.pem", chain.leaf.certificate)
    ]);
    expect(result.output).toMatch(/: OK/);
    expect(result.ok).toBe(true);
  });

  it("is read by OpenSSL with the extensions it was given", () => {
    const text = openssl([
      "x509",
      "-noout",
      "-text",
      "-in",
      write("ca.pem", chain.intermediate.certificate)
    ]);
    expect(text.ok).toBe(true);
    expect(text.output).toMatch(/Version: 3/);
    expect(text.output).toMatch(/Basic Constraints: critical\s+CA:TRUE/);
    expect(text.output).toMatch(/Key Usage: critical\s+Certificate Sign, CRL Sign/);
    expect(text.output).toMatch(/Subject Key Identifier/);
    expect(text.output).toMatch(/Authority Key Identifier/);
    expect(text.output).toMatch(/Subject: CN ?= ?documonster test intermediate/);
  });

  it("refuses a leaf whose issuer is missing, or whose signature was altered", async () => {
    const orphan = await createIdentity("documonster test orphan", 5, {
      issuer: chain.intermediate,
      ca: false
    });
    const without = openssl([
      "verify",
      "-x509_strict",
      "-CAfile",
      write("root.pem", chain.root.certificate),
      write("orphan.pem", orphan.certificate)
    ]);
    expect(without.ok).toBe(false);
    expect(without.output).toMatch(/unable to get local issuer certificate/i);

    const altered = new Uint8Array(chain.leaf.certificate);
    altered[altered.length - 1] ^= 1; // the last octet of the signature
    const tampered = openssl([
      "verify",
      "-x509_strict",
      "-CAfile",
      write("root.pem", chain.root.certificate),
      "-untrusted",
      write("intermediate.pem", chain.intermediate.certificate),
      write("altered.pem", altered)
    ]);
    expect(tampered.ok).toBe(false);
    expect(tampered.output).toMatch(/signature failure/i);
  });
});
