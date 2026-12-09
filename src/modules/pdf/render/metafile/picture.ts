/**
 * A metafile picture as a page draws it: the marks an EMF or a WMF makes, in the order it makes them, in the
 * coordinates of its reference device (Y down), with the box they belong to. What `emf.ts` and `wmf.ts` read, and
 * `metafile-pdf.ts` draws.
 *
 * Deliberately not a `DrawList`. A metafile needs three things the display list leaves out on purpose — bitmaps, clip
 * paths of any shape, and a fill rule per mark with its stroke's joins, caps and miter — and every one of them is a
 * content-stream operator, so the picture is drawn onto a page directly rather than lowered into the shared IR and
 * back.
 */

import type { DrawPathCommand } from "@draw/types";

/** An RGB colour, each channel 0–1. */
export interface MetafileColor {
  readonly r: number;
  readonly g: number;
  readonly b: number;
}

/** One clip path; a mark is clipped to every path in its list, which intersect. */
export interface MetafileClip {
  readonly commands: readonly DrawPathCommand[];
  readonly rule: "nonzero" | "evenodd";
}

export interface MetafileStroke {
  readonly color: MetafileColor;
  /** In device units. */
  readonly width: number;
  readonly dash?: readonly number[];
  readonly cap: "butt" | "round" | "square";
  readonly join: "miter" | "round" | "bevel";
  readonly miterLimit: number;
  /** Alpha, 0–1, for an EMF+ pen; GDI has none. */
  readonly alpha?: number;
}

/** A colour along a gradient, at `offset` from 0 to 1. */
export interface MetafileGradientStop {
  readonly offset: number;
  readonly color: MetafileColor;
  readonly alpha: number;
}

/**
 * A gradient fill (EMF+): linear along the line from `from` to `to`, or along a path from its boundary (offset 0) to
 * its centre point (offset 1). Device units.
 */
export type MetafileGradient =
  | {
      readonly kind: "linear";
      readonly from: { readonly x: number; readonly y: number };
      readonly to: { readonly x: number; readonly y: number };
      readonly stops: readonly MetafileGradientStop[];
      /**
       * Beyond its ends: the end colours carried on (`clamp`), the gradient repeated (`tile`), or repeated mirrored
       * every other time (`mirror`), as GDI+'s wrap mode says.
       */
      readonly wrap: "clamp" | "tile" | "mirror";
    }
  | {
      readonly kind: "path";
      readonly center: { readonly x: number; readonly y: number };
      readonly stops: readonly MetafileGradientStop[];
    };

export interface MetafileFill {
  readonly color: MetafileColor;
  readonly rule: "nonzero" | "evenodd";
  /** Alpha, 0–1, for an EMF+ brush; GDI has none. */
  readonly alpha?: number;
}

/** A path filled, stroked or both. */
export interface MetafilePathMark {
  readonly kind: "path";
  readonly commands: readonly DrawPathCommand[];
  readonly fill?: MetafileFill;
  /**
   * A bitmap tiled over the shape: the pixels, and where one tile's unit square goes, as a transform into device
   * units — the tiles repeat along its two axes.
   */
  readonly pattern?: {
    readonly width: number;
    readonly height: number;
    readonly rgba: Uint8Array;
    readonly transform: MetafileImageMark["transform"];
  };
  /** A gradient over the shape, drawn after `fill` (which a gradient path usually leaves out). */
  readonly gradient?: MetafileGradient;
  /**
   * A hatch drawn over the fill (or alone): lines of `color` every eight device pixels, as GDI draws a hatched brush,
   * in one or both directions.
   */
  readonly hatch?: {
    readonly color: MetafileColor;
    readonly lines: readonly ("horizontal" | "vertical" | "down" | "up")[];
  };
  readonly stroke?: MetafileStroke;
  readonly clip: readonly MetafileClip[];
}

/** A run of text, each character at its own position when the record gives them. */
export interface MetafileTextMark {
  readonly kind: "text";
  readonly text: string;
  /** The baseline origin of the run, in device units. */
  readonly x: number;
  readonly y: number;
  /** Each character's offset along the baseline from the origin, when the record spaces them itself. */
  readonly advances?: readonly number[];
  /** Each character's offset above the baseline, beside `advances`, when the record moves them up or down too. */
  readonly rises?: readonly number[];
  /** The em size, in device units. */
  readonly size: number;
  readonly family: string;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strikeout: boolean;
  readonly color: MetafileColor;
  readonly alpha?: number;
  /** Counter-clockwise, in degrees, as the device shows it. */
  readonly angle: number;
  /** Where the origin sits along the run. */
  readonly anchor: "start" | "middle" | "end";
  readonly clip: readonly MetafileClip[];
}

/**
 * A bitmap: its pixels, and where its unit square goes — `(0,0)` its top-left corner, `(1,1)` its bottom-right —
 * as an affine transform into device units.
 */
export interface MetafileImageMark {
  readonly kind: "image";
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8Array;
  readonly transform: {
    readonly a: number;
    readonly b: number;
    readonly c: number;
    readonly d: number;
    readonly e: number;
    readonly f: number;
  };
  readonly clip: readonly MetafileClip[];
}

export type MetafileMark = MetafilePathMark | MetafileTextMark | MetafileImageMark;

/** A metafile read for drawing. */
export interface MetafilePicture {
  /** The box the picture occupies, in device units: what is stretched over the space it is placed in. */
  readonly bounds: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
  };
  readonly marks: readonly MetafileMark[];
  /** What the picture holds that is not drawn, each named once. */
  readonly skipped: readonly string[];
}
