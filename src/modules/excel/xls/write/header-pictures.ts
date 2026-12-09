/**
 * A sheet's header and footer pictures in an `.xls` ([MS-XLS] 2.4.138 `HFPicture`): a second OfficeArt drawing beside
 * the sheet's own, with a drawing group of its own in the workbook globals and a BLIP store apart from the placed
 * pictures'. Each picture is a shape named for its section and pages (`wzName`: `LH`, `CHEVEN`, `RFFIRST`), its size
 * in an `OfficeArtClientAnchorHF` — whole points, as Excel stores it.
 *
 * The records are Excel 16's, as it saves the header pictures of an XLSX as BIFF8, which the reader reads back.
 */

import type { WorksheetModel } from "@excel/core/worksheet";
import { headerImagePages, headerImageShapeName } from "@excel/utils/header-image-section";
import { BiffId } from "@excel/xls/biff/record-ids";
import type { BiffStreamBuilder } from "@excel/xls/biff/writer";
import { escher } from "@excel/xls/write/drawing";
import type { XlsPictures } from "@excel/xls/write/pictures";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** Excel's size for a header picture that gives none, as the XLSX writer draws it. */
const DEFAULT_WIDTH = 467.25;
const DEFAULT_HEIGHT = 311.25;

/** A header picture as the sheet's model holds it. */
interface HeaderImage {
  readonly type: "headerImage";
  readonly imageId: string;
  readonly position?: "LH" | "CH" | "RH" | "LF" | "CF" | "RF";
  readonly applyTo?: "all" | "odd" | "even" | "first";
  readonly headerWidth?: number;
  readonly headerHeight?: number;
  readonly vmlShape?: unknown;
}

/** One shape of a header/footer drawing. */
export interface HeaderPictureShape {
  readonly name: string;
  readonly pib: number;
  readonly title: string;
  readonly width: number;
  readonly height: number;
}

function headerImages(worksheet: WorksheetModel): HeaderImage[] {
  return ((worksheet.media ?? []) as readonly { type?: string }[]).filter(
    (medium): medium is HeaderImage => medium.type === "headerImage"
  );
}

/** The images a sheet's header and footer show, once for each shape that will show one. */
export function headerPictureImages(worksheet: WorksheetModel): string[] {
  return [...sheetShapes(worksheet).values()].map(entry => entry.image.imageId);
}

/**
 * Each shape the header and footer have, by its name: a picture is on the pages its `applyTo` gives, and a section
 * holds one picture on each — the last one declared, as the XLSX writer keeps it.
 */
function sheetShapes(worksheet: WorksheetModel): Map<string, { image: HeaderImage }> {
  const shapes = new Map<string, { image: HeaderImage }>();
  for (const image of headerImages(worksheet)) {
    for (const pages of headerImagePages(image.applyTo, worksheet.headerFooter)) {
      const name = headerImageShapeName(image.position ?? "CH", pages);
      shapes.delete(name);
      shapes.set(name, { image });
    }
  }
  return shapes;
}

/** The sheet's header/footer picture shapes. An image that cannot be written is reported through `lose`. */
export function prepareHeaderPictureShapes(
  worksheet: WorksheetModel,
  pictures: XlsPictures,
  lose: (item: string) => void
): HeaderPictureShape[] {
  const shapes: HeaderPictureShape[] = [];
  for (const [name, { image }] of sheetShapes(worksheet)) {
    const picture = pictures(image.imageId);
    if (!("pib" in picture)) {
      lose(
        `header or footer picture ${name}: ${"reason" in picture ? picture.reason : "a linked image, which a header cannot show"}`
      );
      continue;
    }
    shapes.push({
      name,
      pib: picture.pib,
      title: vmlTitle(image.vmlShape) ?? "watermark",
      width: image.headerWidth ?? DEFAULT_WIDTH,
      height: image.headerHeight ?? DEFAULT_HEIGHT
    });
  }
  return shapes;
}

/** The `o:title` of a shape's `v:imagedata`, as the XLSX writer keeps it — `watermark` when it gives none. */
function vmlTitle(shape: unknown): string | undefined {
  const children = (shape as { children?: readonly unknown[] } | undefined)?.children ?? [];
  for (const child of children) {
    const node = child as { tag?: string; attrs?: Record<string, string> };
    if (node.tag === "v:imagedata" && typeof node.attrs?.["o:title"] === "string") {
      return node.attrs["o:title"];
    }
  }
  return undefined;
}

/**
 * The sheet's header/footer drawing: an `OfficeArtDgContainer` with the group shape and a picture frame
 * (`msosptPictureFrame`) for each picture, given the ids its drawing group reserved.
 */
export function headerFooterDrawing(
  shapes: readonly HeaderPictureShape[],
  ids: { readonly dgId: number; readonly spids: readonly number[] }
): Uint8Array {
  const group = escher(
    0xf004,
    0x0f,
    0,
    concatUint8Arrays([
      escher(0xf009, 1, 0, new Uint8Array(16)),
      escher(0xf00a, 2, 0, fsp(ids.spids[0]!, 0x0005)) // fGroup | fPatriarch
    ])
  );
  const pictures = shapes.map((shape, index) =>
    escher(
      0xf004,
      0x0f,
      0,
      concatUint8Arrays([
        escher(0xf00a, 2, 75, fsp(ids.spids[index + 1]!, 0x0a00)), // fHaveAnchor | fHaveSpt
        properties(shape),
        escher(
          0xf010,
          0,
          0,
          new BinaryWriter()
            .writeInt32(Math.round(shape.width))
            .writeInt32(Math.round(shape.height))
            .toUint8Array()
        )
      ])
    )
  );
  const fdg = escher(
    0xf008,
    0,
    ids.dgId,
    new BinaryWriter()
      .writeUint32(shapes.length + 1)
      .writeUint32(ids.spids[ids.spids.length - 1]!)
      .toUint8Array()
  );
  return escher(
    0xf002,
    0x0f,
    0,
    concatUint8Arrays([fdg, escher(0xf003, 0x0f, 0, concatUint8Arrays([group, ...pictures]))])
  );
}

function fsp(spid: number, flags: number): Uint8Array {
  return new BinaryWriter().writeUint32(spid).writeUint32(flags).toUint8Array();
}

/** The picture's `OfficeArtFOPT`, Excel's five properties: the protection booleans, `pib`, `pibName` (its title), the shape booleans, `wzName`. */
function properties(shape: HeaderPictureShape): Uint8Array {
  const title = utf16(shape.title);
  const name = utf16(shape.name);
  return escher(
    0xf00b,
    3,
    5,
    concatUint8Arrays([
      new BinaryWriter()
        .writeUint16(0x007f)
        .writeUint32(0x01000100) // fLockRotation, and its fUsef bit
        .writeUint16(0x4104)
        .writeUint32(shape.pib)
        .writeUint16(0xc105)
        .writeUint32(title.length)
        .writeUint16(0x033f)
        .writeUint32(0x00100010) // fPreferRelativeResize, and its fUsef bit
        .writeUint16(0xc380)
        .writeUint32(name.length)
        .toUint8Array(),
      title,
      name
    ])
  );
}

function utf16(text: string): Uint8Array {
  const out = new BinaryWriter();
  for (let index = 0; index < text.length; index++) {
    out.writeUint16(text.charCodeAt(index));
  }
  return out.writeUint16(0).toUint8Array();
}

/** `HFPicture`'s flags: the record holds a sheet's drawing, the drawing group, or continues the one before it. */
const IS_DRAWING = 0x01;
const IS_DRAWING_GROUP = 0x02;
const CONTINUES = 0x04;
/** A record's longest body, less the `FrtHeader` and the flags. */
const CHUNK = 8224 - 14;

/**
 * `drawing` as `HFPicture` records: cut, as Excel cuts it, into records of at most 8,224 bytes, each with its own
 * `FrtHeader` and the later ones flagged as continuing the first.
 */
export function appendHeaderFooterPicture(
  stream: BiffStreamBuilder,
  drawing: Uint8Array,
  kind: "drawing" | "group"
): void {
  for (let at = 0; at < drawing.length; at += CHUNK) {
    const flags = (kind === "drawing" ? IS_DRAWING : IS_DRAWING_GROUP) | (at === 0 ? 0 : CONTINUES);
    stream.append(
      BiffId.HFPicture,
      concatUint8Arrays([
        new BinaryWriter()
          .writeUint16(BiffId.HFPicture)
          .writeZeros(10)
          .writeUint16(flags)
          .toUint8Array(),
        drawing.subarray(at, at + CHUNK)
      ])
    );
  }
}
