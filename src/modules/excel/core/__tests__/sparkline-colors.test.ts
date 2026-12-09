import { paletteThemeWorkbook } from "@excel/__tests__/helpers/palette-theme-workbook";
import type { SparklineGroup } from "@excel/core/sparkline";
import {
  computeSparklineGeometry,
  parseSparklineGroups,
  renderSparklineGroups
} from "@excel/core/sparkline";
import { Workbook } from "@excel/index";
import { workbookColorResolver } from "@excel/utils/workbook-colors";
import { describe, expect, it } from "vitest";

function colorsOf(
  group: SparklineGroup,
  resolveColor?: Parameters<typeof workbookColorResolver>[0]
) {
  const primitives = computeSparklineGeometry(group, [1, 3, 2], {
    width: 60,
    height: 20,
    padding: 2,
    ...(resolveColor === undefined ? {} : { resolveColor: workbookColorResolver(resolveColor) })
  });
  return [...new Set(primitives.map(primitive => primitive.color))];
}

const group = (colors: Partial<SparklineGroup>): SparklineGroup =>
  ({
    type: "line",
    sparklines: [{ cellRef: "A1", dataRef: "B1:D1" }],
    ...colors
  }) as SparklineGroup;

describe("sparkline colours", () => {
  // A sparkline colour is a `CT_Color`, as a cell's is: theme 1 is `dk1`, and its tint applies. The renderer took
  // the chart order (theme 1 white), dropped the tint, and used the 2013 theme whatever the workbook said.
  it("resolve as a cell colour does, against the workbook's own theme and palette, tint included", async () => {
    const wb = await Workbook.read(paletteThemeWorkbook());
    // Excel's default series colour: accent1, darker 50 % — `0B3040` in the 2023 theme the workbook carries.
    expect(colorsOf(group({ colorSeries: { theme: 4, tint: -0.499984740745262 } }), wb)).toEqual([
      "#0B3040"
    ]);
    expect(colorsOf(group({ colorSeries: { theme: 1 } }), wb)).toEqual(["#000000"]);
    // Palette entry 44 is the workbook's own `00B050`.
    expect(colorsOf(group({ colorSeries: { indexed: 44 } }), wb)).toEqual(["#00B050"]);
    // Without its workbook: the default Office theme and palette.
    expect(colorsOf(group({ colorSeries: { theme: 4 } }))).toEqual(["#4472C4"]);
    expect(colorsOf(group({ colorSeries: { indexed: 44 } }))).toEqual(["#99CCFF"]);
  });

  it("draw an unstated colour as the writers write it", () => {
    expect(colorsOf(group({}))).toEqual(["#376092"]);
    expect(colorsOf(group({ markers: true }))).toEqual(["#376092", "#D00000"]);
  });

  it("keep a palette index through a write and a read", () => {
    const xml = renderSparklineGroups([group({ colorSeries: { indexed: 44 } })], "S");
    expect(xml).toContain('<x14:colorSeries indexed="44"/>');
    expect(parseSparklineGroups(xml)[0]!.colorSeries).toEqual({ indexed: 44 });
  });
});
