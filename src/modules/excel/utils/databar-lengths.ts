/**
 * A data bar's two lengths — how much of the cell the shortest and the longest bar fill, in percent — as every
 * container states them. An absent `minLength` / `maxLength` in the model means Excel's defaults.
 */

/** Excel's data bar defaults: a bar between 10% and 90% of the cell. */
export const DATABAR_MIN_LENGTH = 10;
export const DATABAR_MAX_LENGTH = 90;

/** The lengths a model states, with its defaults filled in. */
export function databarLengths(bar: { minLength?: number; maxLength?: number }): {
  min: number;
  max: number;
} {
  return { min: bar.minLength ?? DATABAR_MIN_LENGTH, max: bar.maxLength ?? DATABAR_MAX_LENGTH };
}

/** The model's `minLength` / `maxLength` for two lengths read from a file: a default is left out. */
export function databarLengthFields(
  min: number,
  max: number
): { minLength?: number; maxLength?: number } {
  return {
    ...(min === DATABAR_MIN_LENGTH ? {} : { minLength: min }),
    ...(max === DATABAR_MAX_LENGTH ? {} : { maxLength: max })
  };
}

/**
 * Whether a bar has the lengths of the bar Excel 2010 and later create, 0% to 100%. Excel writes those in the `x14`
 * part only, leaving the classic `<dataBar>` at its defaults — and reads the `x14` lengths only when they are these:
 * any other value there is ignored in favour of the classic element's (measured against Excel 16 for Mac).
 */
export function isFullLengthDatabar(min: number, max: number): boolean {
  return min === 0 && max === 100;
}
