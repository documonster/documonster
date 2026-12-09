import { encodeBiffRecords } from "@excel/xlsb/binary";
import { requireRecordSpec } from "@excel/xlsb/spec/records";
import { readStyles } from "@excel/xlsb/styles";
import { describe, expect, it } from "vitest";

function stylesPart(records: readonly (readonly [string, number[]?])[]): Uint8Array {
  return encodeBiffRecords(
    records.map(([name, payload]) => ({
      id: requireRecordSpec(name).id,
      ...(payload === undefined ? {} : { payload: new Uint8Array(payload) })
    }))
  );
}

describe("COLORPALETTE", () => {
  it("keeps every palette entry at its index when one cannot be read, and reports it", () => {
    const styles = readStyles(
      stylesPart([
        ["BrtBeginStyleSheet"],
        ["BrtBeginColorPalette"],
        ["BrtBeginIndexedColors"],
        ["BrtIndexedColor", [0x11, 0x22, 0x33, 0xff]],
        // Truncated: entry 1 is lost, and must not take entry 2's colour with it.
        ["BrtIndexedColor", [0x44]],
        ["BrtIndexedColor", [0x55, 0x66, 0x77, 0xff]],
        ["BrtEndIndexedColors"],
        ["BrtBeginMRUColors"],
        ["BrtMRUColor", [0x05]],
        ["BrtMRUColor", [0x05, 0xff, 0x00, 0x00, 0x00, 0xb0, 0x50, 0xff]],
        ["BrtEndMRUColors"],
        ["BrtEndColorPalette"],
        ["BrtEndStyleSheet"]
      ]),
      "xl/styles.bin"
    );
    expect(styles.colors).toEqual({
      indexed: ["FF112233", "FFFFFFFF", "FF556677"],
      mru: [{ argb: "FF00B050" }]
    });
    expect(styles.colorsUnread).toEqual([
      "palette entry 1, a record too short to hold a colour: read as the default palette's",
      "recently used colour 0, a record too short to hold a colour"
    ]);
  });
});
