# Security Policy

## Reporting a vulnerability

**Please do not report security vulnerabilities through public issues, discussions or pull requests.**

Report them privately through GitHub's
[private vulnerability reporting](https://github.com/documonster/documonster/security/advisories/new)
("Report a vulnerability" on the repository's **Security** tab). The report stays visible only to you and
the maintainers until an advisory is published.

Please include:

- the package (`documonster` or `@documonster/mcp`) and version;
- the entry and call involved (`Workbook.read`, `Archive.openZip`, `Pdf.extract`, an MCP tool, …) and the
  options passed to it;
- a minimal input that triggers the problem — attach the file, or the code that generates it;
- what happens, and what an attacker gains from it.

We aim to acknowledge a report within a week, and to keep you informed while a fix is prepared. Once a fixed
version is on npm we publish a GitHub security advisory, which requests a CVE, and credit you unless you ask
us not to.

## Supported versions

The package is pre-1.0. Security fixes are released in a new version of the latest minor line only; upgrade to
the latest release to receive them. `@documonster/mcp` is always released together with `documonster`, under the
same version.

## Scope

documonster reads documents that commonly come from untrusted sources, so the reading paths are where most of
its security surface is. Examples of what we treat as a vulnerability:

- an input file that makes a read crash the process, hang, or consume memory or time far beyond its own size,
  when the configured read limits should have refused it;
- extraction that writes outside the destination directory (path traversal, symbolic links);
- an XML part that makes the parser read a file or reach the network;
- a signature or integrity check that reports a modified document as intact, or a weakness in document
  encryption or decryption;
- the MCP server reading or writing outside its configured roots (`--root`, `--output-root`), or writing
  when started with `--readonly`;
- anything in the published npm packages that was not built from this repository.

Out of scope:

- denial of service from an input that the configured limits permit, or after a caller has raised or disabled
  them;
- the content of a document doing what the format allows, such as a formula, a hyperlink or a macro: documonster
  does not execute macros, and what an application opening the document later does with that content is the
  application's concern;
- vulnerabilities in development dependencies that do not reach the published packages.
