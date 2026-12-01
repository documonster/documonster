/**
 * Colours, as BIFF8 stores them: an index into a 56-entry palette.
 *
 * A BIFF8 font, border or fill names its colour by `icv`, an index into the workbook's `Palette` record (8–63) or one
 * of the system colours (64 foreground, 65 background, 0x7FFF "automatic" for a font). There is no RGB in an `XF`.
 * So every distinct colour the model uses is given a palette slot:
 *
 * 1. a colour the default palette already holds is that entry;
 * 2. any other colour takes a slot none of the first kind uses, overriding that default entry in the `Palette`
 *    record written for the workbook — the colour is then exact;
 * 3. once all 56 slots are spoken for, a colour takes the nearest entry, and the writer reports how many did.
 *
 * Theme colours are resolved against the workbook's theme (the default Office theme when it carries none) with
 * their tint applied, because BIFF8 has no themes; the cell then shows the colour it showed in the source.
 */
import { themeXmlColors } from "@excel/chart/render/workbook-theme";
import type { Color } from "@excel/types";
import { FIRST_PALETTE_INDEX as FIRST_INDEX } from "@excel/xls/biff/palette";
import {
  applyTintRgb01,
  CELL_THEME_PALETTE,
  hexToRgb01,
  LEGACY_INDEXED_PALETTE as DEFAULT_PALETTE,
  rgb01ToHex
} from "@utils/theme-colors";

/** The palette being assigned. */
export class Palette {
  private readonly entries: string[] = [...DEFAULT_PALETTE];
  /** Slots holding a colour some cell asked for, so they may not be overridden. */
  private readonly claimed = new Set<number>();
  private readonly indexByColor = new Map<string, number>();
  private readonly theme: readonly string[];
  /** Colours that could not be given a slot of their own. */
  approximated = 0;

  constructor(themeXml?: string) {
    const parsed = themeXml === undefined ? undefined : themeXmlColors(themeXml);
    // A cell's `theme` index runs lt1, dk1, lt2, dk2, then the accents and the two link colours.
    const order = [
      "lt1",
      "dk1",
      "lt2",
      "dk2",
      "accent1",
      "accent2",
      "accent3",
      "accent4",
      "accent5",
      "accent6",
      "hlink",
      "folHlink"
    ] as const;
    this.theme =
      parsed === undefined
        ? CELL_THEME_PALETTE
        : order.map((slot, index) =>
            (parsed[slot] ?? CELL_THEME_PALETTE[index]!).replace(/^#/, "").toUpperCase()
          );
  }

  /** The RGB (`RRGGBB`) a model colour means, or `undefined` for none or "automatic". */
  resolve(color: Partial<Color> | undefined): string | undefined {
    if (color === undefined) {
      return undefined;
    }
    if (typeof color.argb === "string" && /^[0-9a-f]{6,8}$/i.test(color.argb)) {
      return color.argb.slice(-6).toUpperCase();
    }
    if (typeof color.theme === "number") {
      const base = this.theme[color.theme];
      if (base === undefined) {
        return undefined;
      }
      return typeof color.tint === "number" && color.tint !== 0
        ? rgb01ToHex(applyTintRgb01(hexToRgb01(base)!, color.tint))
            .replace(/^#/, "")
            .toUpperCase()
        : base;
    }
    if (typeof color.indexed === "number") {
      const index = color.indexed;
      if (index < FIRST_INDEX) {
        return DEFAULT_PALETTE[index];
      }
      return DEFAULT_PALETTE[index - FIRST_INDEX];
    }
    return undefined;
  }

  /**
   * Declare a colour before any index is asked for, so exact default entries are claimed first and the slots left
   * over are known. Call for every colour, then {@link index}.
   */
  declare(rgb: string): void {
    const exact = this.entries.indexOf(rgb);
    if (exact !== -1) {
      this.claimed.add(exact);
      this.indexByColor.set(rgb, exact + FIRST_INDEX);
    }
  }

  /** The `icv` for `rgb`, assigning or approximating a slot as described in the module comment. */
  index(rgb: string): number {
    const known = this.indexByColor.get(rgb);
    if (known !== undefined) {
      return known;
    }
    // A slot nobody claimed, from the end: the last entries are the least used defaults.
    for (let slot = this.entries.length - 1; slot >= 0; slot--) {
      if (!this.claimed.has(slot)) {
        this.claimed.add(slot);
        this.entries[slot] = rgb;
        this.indexByColor.set(rgb, slot + FIRST_INDEX);
        return slot + FIRST_INDEX;
      }
    }
    this.approximated++;
    const nearest = nearestEntry(this.entries, rgb);
    this.indexByColor.set(rgb, nearest + FIRST_INDEX);
    return nearest + FIRST_INDEX;
  }

  /** Whether `rgb`'s palette entry is that colour rather than the nearest one, once {@link index} has placed it. */
  isExact(rgb: string): boolean {
    const known = this.indexByColor.get(rgb);
    return known !== undefined && this.entries[known - FIRST_INDEX] === rgb;
  }

  /** Whether the palette differs from the default, so a `Palette` record must be written. */
  get isCustom(): boolean {
    return this.entries.some((entry, index) => entry !== DEFAULT_PALETTE[index]);
  }

  /** The 56 entries, `RRGGBB`. */
  get colors(): readonly string[] {
    return this.entries;
  }
}

function nearestEntry(entries: readonly string[], rgb: string): number {
  const [r, g, b] = channels(rgb);
  let best = 0;
  let bestDistance = Number.POSITIVE_INFINITY;
  entries.forEach((entry, index) => {
    const [er, eg, eb] = channels(entry);
    // Weighted for the eye's sensitivity, which is enough to keep a pale fill pale.
    const distance = 2 * (r - er) ** 2 + 4 * (g - eg) ** 2 + 3 * (b - eb) ** 2;
    if (distance < bestDistance) {
      bestDistance = distance;
      best = index;
    }
  });
  return best;
}

function channels(rgb: string): [number, number, number] {
  const value = Number.parseInt(rgb, 16);
  return [(value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff];
}
