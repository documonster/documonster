import { findPart, readMhtml } from "@excel/xls/text/html/mhtml";
import { isMhtml } from "@excel/xls/text/prefix";
import { describe, expect, it } from "vitest";

describe("MHTML", () => {
  const message = [
    "MIME-Version: 1.0",
    'Content-Type: multipart/related; boundary="b"',
    "",
    "--b",
    "Content-Location: file:///C:/x/book.htm",
    "Content-Transfer-Encoding: quoted-printable",
    "Content-Type: text/html",
    "",
    '<link id=3D"shLink" href=3D"book_files/s1.htm">caf=C3=A9=',
    "!",
    "--b",
    "Content-Location: file:///C:/x/book_files/s1.htm",
    "Content-Transfer-Encoding: base64",
    "Content-Type: text/html",
    "",
    "PHRhYmxlPg==",
    "--b--",
    ""
  ].join("\r\n");
  const bytes = Uint8Array.from([...message].map(ch => ch.charCodeAt(0)));

  it("is recognised and split into decoded parts", () => {
    expect(isMhtml(message)).toBe(true);
    const parts = readMhtml(bytes)!;
    expect(parts).toHaveLength(2);
    expect(new TextDecoder().decode(parts[0].body)).toBe(
      '<link id="shLink" href="book_files/s1.htm">café!'
    );
    expect(new TextDecoder().decode(findPart(parts, parts[0], "book_files/s1.htm")!.body)).toBe(
      "<table>"
    );
  });
});
