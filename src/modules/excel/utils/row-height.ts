/**
 * The tallest row Excel keeps, in points.
 *
 * "Excel specifications and limits" says 409, and this library refused anything taller — but Excel accepts 409.5,
 * typed, set through its object model or read from a file, and keeps anything taller in a file as 409.5 (measured,
 * Excel for Mac 16). So 409.5 is the height a caller asking for "as tall as Excel allows" means.
 */
export const MAX_ROW_HEIGHT = 409.5;
