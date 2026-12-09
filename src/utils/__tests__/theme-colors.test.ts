import {
  hexToRgb01,
  applyTint,
  applyShade,
  resolveOoxmlThemeColor,
  storedTint,
  tintSpreadsheetColor,
  DEFAULT_OFFICE_THEME,
  CHART_THEME_PALETTE,
  CELL_THEME_PALETTE
} from "@utils/theme-colors";
import { describe, it, expect } from "vitest";

describe("@utils/theme-colors", () => {
  describe("hexToRgb01", () => {
    it("parses 6-digit RRGGBB", () => {
      expect(hexToRgb01("FF0000")).toEqual({ r: 1, g: 0, b: 0 });
      expect(hexToRgb01("#00FF00")).toEqual({ r: 0, g: 1, b: 0 });
    });

    it("parses 8-digit AARRGGBB, surfacing alpha only when < 1", () => {
      // Fully opaque alpha (FF) is omitted.
      expect(hexToRgb01("FF0000FF")).toEqual({ r: 0, g: 0, b: 1 });
      // Half alpha (80 ≈ 0.502) is surfaced.
      const half = hexToRgb01("800000FF");
      expect(half?.r).toBe(0);
      expect(half?.b).toBe(1);
      expect(half?.a).toBeCloseTo(128 / 255, 5);
    });

    it("expands 3-digit CSS shorthand", () => {
      expect(hexToRgb01("abc")).toEqual(hexToRgb01("aabbcc"));
    });

    it("returns null for malformed input", () => {
      expect(hexToRgb01(undefined)).toBeNull();
      expect(hexToRgb01("")).toBeNull();
      expect(hexToRgb01("12")).toBeNull();
      expect(hexToRgb01("ZZZZZZ")).toBeNull();
    });
  });

  describe("applyTint (hex)", () => {
    it("lightens toward white for positive tint", () => {
      expect(applyTint("000000", 1)).toBe("FFFFFF");
      expect(applyTint("808080", 0)).toBe("808080");
    });
  });

  describe("applyShade (hex)", () => {
    it("darkens toward black", () => {
      expect(applyShade("FFFFFF", 0)).toBe("000000");
      expect(applyShade("FFFFFF", 1)).toBe("FFFFFF");
    });
  });

  describe("tintSpreadsheetColor", () => {
    // The tints Excel writes for its theme grid's rows: each is a percentage truncated to a 16-bit fraction of 32767.
    const LIGHTER_80 = 0.7999816888943144;
    const LIGHTER_60 = 0.5999938962981048;
    const LIGHTER_40 = 0.3999755851924192;
    const DARKER_5 = -0.0499893185216834;
    const DARKER_15 = -0.1499984740745262;
    const DARKER_25 = -0.249977111117893;
    const DARKER_35 = -0.3499862666707358;
    const DARKER_50 = -0.499984740745262;

    it("gives the colours Excel shows for the 2023 Office theme (issue #285)", () => {
      expect(tintSpreadsheetColor("4EA72E", LIGHTER_40)).toBe("8ED973");
      expect(tintSpreadsheetColor("A02B93", LIGHTER_60)).toBe("E49EDD");
      expect(tintSpreadsheetColor("E97132", DARKER_25)).toBe("BE5014");
    });

    it("gives Excel's theme colour grid for the 2013 Office theme", () => {
      const grid: [string, string[]][] = [
        ["44546A", ["D6DCE4", "ACB9CA", "8497B0", "333F4F", "222B35"]],
        ["4472C4", ["D9E1F2", "B4C6E7", "8EA9DB", "305496", "203764"]],
        ["ED7D31", ["FCE4D6", "F8CBAD", "F4B084", "C65911", "833C0C"]],
        ["FFC000", ["FFF2CC", "FFE699", "FFD966", "BF8F00", "806000"]],
        ["5B9BD5", ["DDEBF7", "BDD7EE", "9BC2E6", "2F75B5", "1F4E78"]],
        ["70AD47", ["E2EFDA", "C6E0B4", "A9D08E", "548235", "375623"]]
      ];
      for (const [base, shown] of grid) {
        expect(
          [LIGHTER_80, LIGHTER_60, LIGHTER_40, DARKER_25, DARKER_50].map(tint =>
            tintSpreadsheetColor(base, tint)
          )
        ).toEqual(shown);
      }
      expect(
        [DARKER_5, DARKER_15, DARKER_25, DARKER_35, DARKER_50].map(tint =>
          tintSpreadsheetColor("FFFFFF", tint)
        )
      ).toEqual(["F2F2F2", "D9D9D9", "BFBFBF", "A6A6A6", "808080"]);
    });

    it("gives what Excel for Mac shows for every tint it writes, on every slot of the 2023 Office theme", () => {
      // Each row: Lighter then Darker 5 %, 15 %, 25 %, 35 %, 40 %, 50 %, 60 %, 80 % — read back from Excel 16.115.3
      // for Mac (`color of interior object`) for a fill in that slot with that tint.
      const shown: [string, string][] = [
        [
          "FFFFFF",
          "FFFFFF F2F2F2 FFFFFF D9D9D9 FFFFFF BFBFBF FFFFFF A6A6A6 FFFFFF 999999 FFFFFF 808080 FFFFFF 666666 FFFFFF 333333"
        ],
        [
          "000000",
          "0D0D0D 000000 262626 000000 404040 000000 595959 000000 666666 000000 808080 000000 999999 000000 CCCCCC 000000"
        ],
        [
          "E8E8E8",
          "E9E9E9 DCDCDC EBEBEB C5C5C5 EDEDED ADADAD EFEFEF 969696 F0F0F0 8A8A8A F3F3F3 747474 F5F5F5 5C5C5C FAFAFA 2E2E2E"
        ],
        [
          "0E2841",
          "123252 0D253E 1A4775 0C2136 215C98 0B1D2F 2873BD 091A2B 2D7DCE 091726 4D93D9 061320 70A8E0 050F18 B8D3EF 02070D"
        ],
        [
          "156082",
          "176C91 145B7A 1D84AF 12526D 229ACE 104861 36ACDE 0E3F54 44B3E1 0D394D 64BEE6 0B3040 83CCEB 092633 C0E6F5 04131A"
        ],
        [
          "E97132",
          "EA783C E86824 EC8751 D95B17 EE9564 BE5014 F0A379 A54512 F1A983 984010 F3B898 7E350E F7C7AC 662B0B FBE2D5 321505"
        ],
        [
          "196B24",
          "1D7828 176421 239832 15591E 2BB73D 12501A 37D04A 104516 47D359 0F4015 66DB75 0D3512 83E28E 0A290E C1F0C8 051407"
        ],
        [
          "0F9ED5",
          "10A7E0 0E96C9 1DB6EF 0D85B3 38BEF1 0C769E 53C7F2 0A6689 61CBF3 0A5F7E 7AD3F5 074F69 94DCF8 063E53 CAEDFB 031F29"
        ],
        [
          "A02B93",
          "AC2F9F 98298D C435B6 88247E CE4AC1 782170 D562C9 681C61 D86DCD 601A58 DE87D6 51154A E49EDD 40113C F2CEEF 20091E"
        ],
        [
          "4EA72E",
          "55B331 4B9E2C 61C839 438D27 73CE51 3C7D22 86D667 336C1E 8ED973 30641C A2DF8A 275317 B5E6A2 204312 DAF2D0 10210A"
        ],
        [
          "467886",
          "4B818F 43717E 5592A4 3C6571 68A0B0 345A65 7CACBA 2E4D56 86B3BF 294750 9BBFCA 233C43 AECCD5 1C3035 D7E6EA 0E171B"
        ],
        [
          "96607D",
          "9D6683 8E5B76 A7768F 805169 B3869D 71485E BC96AA 623E51 C19DB0 59394A CCAEBE 4B303F D6BECB 3C2632 EBDEE4 1E1318"
        ]
      ];
      // The tints Excel writes for those rows: the percentage, truncated to a fraction of 32767.
      const tints = [5, 15, 25, 35, 40, 50, 60, 80].flatMap(percent => {
        const stored = Math.trunc((percent / 100) * 32767) / 32767;
        return [stored, -stored];
      });
      for (const [base, row] of shown) {
        expect(tints.map(tint => tintSpreadsheetColor(base, tint)).join(" "), base).toBe(row);
      }
    });

    it("gives what Excel shows for a tint only another application writes", () => {
      // Read back from Excel for Mac 16.115.3. Rounding the lightened luminance as one sum was a unit off on these.
      expect(tintSpreadsheetColor("156082", 0.462666)).toBe("5ABBE4");
      expect(tintSpreadsheetColor("000000", 0.123)).toBe("202020");
      // Excel stores `0.008995` as 294 / 32767 and `0.01` as 327 / 32767, and lightens the first further.
      expect(tintSpreadsheetColor("E8E8E8", 0.008995)).toBe("E9E9E9");
      expect(tintSpreadsheetColor("E8E8E8", 0.01)).toBe("E8E8E8");
    });

    it("works the tint Excel stores, truncated to a fraction of 32767", () => {
      expect(storedTint(0.4)).toBe(13106);
      expect(storedTint(0.3999755851924192)).toBe(13106);
      expect(storedTint(-0.777)).toBe(-25459);
      expect(storedTint(2)).toBe(32767);
      expect(storedTint(Number.NaN)).toBe(0);
      expect(tintSpreadsheetColor("4472C4", 0.4)).toBe(
        tintSpreadsheetColor("4472C4", 13106 / 32767)
      );
    });

    it("leaves a colour alone at tint 0, ignores alpha and clamps the tint", () => {
      expect(tintSpreadsheetColor("4472c4", 0)).toBe("4472C4");
      expect(tintSpreadsheetColor("FF4472C4", 0)).toBe("4472C4");
      expect(tintSpreadsheetColor("4472C4", 2)).toBe("FFFFFF");
      expect(tintSpreadsheetColor("4472C4", -2)).toBe("000000");
    });
  });

  describe("default Office theme (2013) palettes", () => {
    it("uses the modern 2013 Office defaults", () => {
      expect(DEFAULT_OFFICE_THEME.dk2).toBe("44546A");
      expect(DEFAULT_OFFICE_THEME.accent1).toBe("4472C4");
      expect(DEFAULT_OFFICE_THEME.accent6).toBe("70AD47");
    });

    it("orders the chart palette as dk1, lt1, dk2, lt2, accent1.. (CT_ColorMapping)", () => {
      expect(CHART_THEME_PALETTE[0]).toBe(DEFAULT_OFFICE_THEME.dk1); // black
      expect(CHART_THEME_PALETTE[1]).toBe(DEFAULT_OFFICE_THEME.lt1); // white
      expect(CHART_THEME_PALETTE[2]).toBe(DEFAULT_OFFICE_THEME.dk2);
      expect(CHART_THEME_PALETTE[3]).toBe(DEFAULT_OFFICE_THEME.lt2);
      expect(CHART_THEME_PALETTE[4]).toBe(DEFAULT_OFFICE_THEME.accent1);
    });

    it("orders the cell palette as lt1, dk1, lt2, dk2, accent1.. (SpreadsheetML)", () => {
      expect(CELL_THEME_PALETTE[0]).toBe(DEFAULT_OFFICE_THEME.lt1); // white
      expect(CELL_THEME_PALETTE[1]).toBe(DEFAULT_OFFICE_THEME.dk1); // black
      expect(CELL_THEME_PALETTE[2]).toBe(DEFAULT_OFFICE_THEME.lt2);
      expect(CELL_THEME_PALETTE[3]).toBe(DEFAULT_OFFICE_THEME.dk2);
      expect(CELL_THEME_PALETTE[4]).toBe(DEFAULT_OFFICE_THEME.accent1);
    });

    it("swaps only the first two slot-pairs between chart and cell order", () => {
      // Chart 0/1 = dk1/lt1; cell 0/1 = lt1/dk1 (background/text vs dark/light).
      expect(CELL_THEME_PALETTE[0]).toBe(CHART_THEME_PALETTE[1]);
      expect(CELL_THEME_PALETTE[1]).toBe(CHART_THEME_PALETTE[0]);
      expect(CELL_THEME_PALETTE[2]).toBe(CHART_THEME_PALETTE[3]);
      expect(CELL_THEME_PALETTE[3]).toBe(CHART_THEME_PALETTE[2]);
      // Accents 4..9 share the same order.
      for (let i = 4; i < CHART_THEME_PALETTE.length; i++) {
        expect(CELL_THEME_PALETTE[i]).toBe(CHART_THEME_PALETTE[i]);
      }
    });
  });

  describe("resolveOoxmlThemeColor", () => {
    it("resolves a scheme key with tint", () => {
      const scheme = { accent1: "4472C4" };
      expect(resolveOoxmlThemeColor("accent1", scheme)).toBe("4472C4");
      expect(resolveOoxmlThemeColor("accent1", scheme, 0)).toBe("4472C4");
    });
  });
});
