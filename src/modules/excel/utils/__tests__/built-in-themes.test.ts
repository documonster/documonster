import { themeXmlColors } from "@excel/chart/render/workbook-theme";
import { statedBuiltInThemeColors } from "@excel/utils/built-in-theme-colors";
import { builtInThemeXml } from "@excel/utils/built-in-themes";
import { describe, expect, it } from "vitest";

describe("the built-in themes", () => {
  it.each([123820, 124226, 166925, 202300])(
    "%i has the same scheme as a colour resolver reads and as its part, which a writer writes, holds",
    version => {
      const xml = builtInThemeXml(version);
      expect(xml).toBeDefined();
      expect(statedBuiltInThemeColors({ defaultThemeVersion: String(version) })).toEqual(
        themeXmlColors(xml!)
      );
    }
  );

  it("names none for any other version", () => {
    for (const version of ["0", "153222", "164011", "", "x"]) {
      expect(statedBuiltInThemeColors({ defaultThemeVersion: version })).toBeUndefined();
      expect(builtInThemeXml(Number(version))).toBeUndefined();
    }
    expect(statedBuiltInThemeColors(undefined)).toBeUndefined();
  });
});
