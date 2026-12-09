/**
 * The drawing layer of an `.xls`: Office Art (Escher) records in `MsoDrawingGroup` / `MsoDrawing`, each shape
 * followed by the `Obj` record that gives it a BIFF identity ([MS-XLS] 2.4.180, 2.4.181, 2.4.188; [MS-ODRAW]).
 *
 * A sheet's drawing is one `OfficeArtDgContainer` whose bytes are *split* across `MsoDrawing` records: every shape's
 * `OfficeArtSpContainer` ends where its `Obj` record must follow, and a shape that holds text (a note) ends its
 * container with an `OfficeArtClientTextbox` in a record of its own, followed by the `TxO`. The container lengths
 * count only the Escher bytes, never the BIFF records between them — which is why the lengths are computed over the
 * shapes before any record is cut.
 *
 * Shape ids are allocated per workbook: each drawing takes whole clusters of 1,024 ids
 * (`OfficeArtIDCL`), and the group's `OfficeArtFDGGBlock` lists every cluster with the drawing that owns it.
 */
import { BiffId } from "@excel/xls/biff/record-ids";
import type { BiffStreamBuilder } from "@excel/xls/biff/writer";
import { BinaryWriter, concatUint8Arrays } from "@utils/binary";

/** One Escher record: `rh` (version, instance, type, length) then the body. */
export function escher(
  type: number,
  version: number,
  instance: number,
  body: Uint8Array
): Uint8Array {
  return concatUint8Arrays([escherHeader(type, version, instance, body.length), body]);
}

function escherHeader(type: number, version: number, instance: number, length: number): Uint8Array {
  return new BinaryWriter()
    .writeUint16((version & 0x0f) | ((instance & 0x0fff) << 4))
    .writeUint16(type)
    .writeUint32(length)
    .toUint8Array();
}

/** `OfficeArtFOPT`: simple properties (no complex data), sorted by id as Excel writes them. */
export function escherProperties(properties: readonly (readonly [number, number])[]): Uint8Array {
  const sorted = [...properties].sort((left, right) => left[0] - right[0]);
  const body = new BinaryWriter();
  for (const [id, value] of sorted) {
    body.writeUint16(id).writeUint32(value >>> 0);
  }
  return escher(0xf00b, 3, sorted.length, body.toUint8Array());
}

/**
 * `OfficeArtClientAnchorSheet`: the two cells a shape spans and the offsets inside them — `dx` in 1/1024 of the
 * column's width, `dy` in 1/256 of the row's height.
 */
interface ShapeAnchor {
  /** `fMove` (0x1) and `fSize` (0x2): set, the shape does *not* move or size with its cells. */
  readonly flags?: number;
  readonly col1: number;
  readonly dx1: number;
  readonly row1: number;
  readonly dy1: number;
  readonly col2: number;
  readonly dx2: number;
  readonly row2: number;
  readonly dy2: number;
}

/** One shape of a sheet's drawing. */
export interface DrawingShape {
  /** `OfficeArtFSP.shape type` — the `msospt` (202 text box for a note, 201 for a filter drop-down, 75 picture). */
  readonly shapeType: number;
  /** The `OfficeArtFOPT` record, already encoded. */
  readonly properties: Uint8Array;
  readonly anchor: ShapeAnchor;
  /** The `Obj` record's payload; its `FtCmo.id` is patched in when the shape is placed. */
  readonly obj: (objectId: number) => Uint8Array;
  /** For a shape that holds text: the `TxO` payload and the `Continue` payloads that carry the text and its runs. */
  readonly text?: { readonly txo: Uint8Array; readonly continues: readonly Uint8Array[] };
}

/** The ids one drawing was given. */
interface DrawingIds {
  readonly dgId: number;
  /** The first id of each of the drawing's clusters. */
  readonly clusters: readonly number[];
  readonly count: number;
}

/** The workbook-wide allocator: drawing ids, shape-id clusters, and the `MsoDrawingGroup` they add up to. */
export class DrawingGroup {
  /**
   * @param properties The group's default shape properties: Excel's for the sheets' drawings by default; its
   * headers' and footers' group carries `fillBlip` and `lineFillBlip` instead.
   */
  constructor(
    private readonly properties: readonly (readonly [number, number])[] = SHEET_GROUP_PROPERTIES
  ) {}

  private readonly drawings: DrawingIds[] = [];
  private nextCluster = 1;
  /** `OfficeArtBStoreContainer` entries (`OfficeArtFBSE`), for pictures. */
  private readonly blips: Uint8Array[] = [];

  /** Reserve ids for a drawing of `shapes` shapes; returns its drawing id and the shape ids in order (group first). */
  allocate(shapes: number): { readonly dgId: number; readonly spids: readonly number[] } {
    const dgId = this.drawings.length + 1;
    const total = shapes + 1;
    const clusters: number[] = [];
    const spids: number[] = [];
    for (let index = 0; index < total; index++) {
      if (index % 1024 === 0) {
        clusters.push(this.nextCluster * 1024);
        this.nextCluster++;
      }
      spids.push(clusters[clusters.length - 1]! + (index % 1024));
    }
    this.drawings.push({ dgId, clusters, count: total });
    return { dgId, spids };
  }

  /** Add a picture to the blip store; returns its 1-based index (`pib`). */
  addBlip(fbse: Uint8Array): number {
    this.blips.push(fbse);
    return this.blips.length;
  }

  get isEmpty(): boolean {
    return this.drawings.length === 0;
  }

  /** The `MsoDrawingGroup` record(s): `OfficeArtDggContainer`, its `Continue`s when it is long. */
  write(stream: BiffStreamBuilder): void {
    const container = this.container();
    if (container !== undefined) {
      stream.appendContinued(BiffId.MsoDrawingGroup, container);
    }
  }

  /** The `OfficeArtDggContainer`, or nothing when no drawing was allocated. */
  container(): Uint8Array | undefined {
    if (this.drawings.length === 0) {
      return undefined;
    }
    const clusters: { dgId: number; used: number }[] = [];
    let spidMax = 0;
    let saved = 0;
    for (const drawing of this.drawings) {
      drawing.clusters.forEach((first, index) => {
        const used = Math.min(1024, drawing.count - index * 1024);
        clusters.push({ dgId: drawing.dgId, used });
        spidMax = Math.max(spidMax, first + used);
      });
      saved += drawing.count;
    }
    const fdgg = new BinaryWriter()
      .writeUint32(spidMax)
      .writeUint32(clusters.length + 1)
      .writeUint32(saved)
      .writeUint32(this.drawings.length);
    for (const cluster of clusters) {
      fdgg.writeUint32(cluster.dgId).writeUint32(cluster.used);
    }
    const children: Uint8Array[] = [escher(0xf006, 0, 0, fdgg.toUint8Array())];
    if (this.blips.length > 0) {
      children.push(escher(0xf001, 0x0f, this.blips.length, concatUint8Arrays(this.blips)));
    }
    children.push(
      escherProperties(this.properties),
      // `OfficeArtSplitMenuColorContainer`: the colours Excel's drawing menus remember.
      escher(
        0xf11e,
        0,
        4,
        new BinaryWriter()
          .writeUint32(0x0800000d)
          .writeUint32(0x0800000c)
          .writeUint32(0x08000017)
          .writeUint32(0x100000f7)
          .toUint8Array()
      )
    );
    return escher(0xf000, 0x0f, 0, concatUint8Arrays(children));
  }
}

const SHEET_GROUP_PROPERTIES: readonly (readonly [number, number])[] = [
  [0x00bf, 0x00080008], // fFitShapeToText
  [0x0181, 0x08000041], // fillColor: system colour
  [0x01c0, 0x08000040] // lineColor: system colour
];

/** The default properties of the headers' and footers' drawing group, as Excel writes them: no fill or line BLIP. */
export const HEADER_FOOTER_GROUP_PROPERTIES: readonly (readonly [number, number])[] = [
  [0x4186, 0], // fillBlip
  [0x41c5, 0] // lineFillBlip
];

/**
 * A sheet's drawing records — `MsoDrawing`, `Obj`, and for a text shape `MsoDrawing` + `TxO` + `Continue`s — for
 * `shapes`, given the ids {@link DrawingGroup.allocate} reserved.
 */
export function writeSheetDrawing(
  stream: BiffStreamBuilder,
  shapes: readonly DrawingShape[],
  ids: { readonly dgId: number; readonly spids: readonly number[] }
): void {
  if (shapes.length === 0) {
    return;
  }
  const textbox = escher(0xf00d, 0, 0, new Uint8Array(0));
  const bodies = shapes.map((shape, index) => {
    const body = concatUint8Arrays([
      escher(
        0xf00a,
        2,
        shape.shapeType,
        new BinaryWriter()
          .writeUint32(ids.spids[index + 1]!)
          .writeUint32(0x0a00) // fHaveAnchor | fHaveSpt
          .toUint8Array()
      ),
      shape.properties,
      escher(0xf010, 0, 0, anchorBytes(shape.anchor)),
      escher(0xf011, 0, 0, new Uint8Array(0))
    ]);
    const length = body.length + (shape.text === undefined ? 0 : textbox.length);
    return concatUint8Arrays([escherHeader(0xf004, 0x0f, 0, length), body]);
  });
  const group = escher(
    0xf004,
    0x0f,
    0,
    concatUint8Arrays([
      escher(0xf009, 1, 0, new Uint8Array(16)),
      escher(
        0xf00a,
        2,
        0,
        new BinaryWriter()
          .writeUint32(ids.spids[0]!)
          .writeUint32(0x0005) // fGroup | fPatriarch
          .toUint8Array()
      )
    ])
  );
  const shapesLength =
    group.length +
    bodies.reduce((total, body) => total + body.length, 0) +
    shapes.filter(shape => shape.text !== undefined).length * textbox.length;
  const fdg = escher(
    0xf008,
    0,
    ids.dgId,
    new BinaryWriter()
      .writeUint32(shapes.length + 1)
      .writeUint32(ids.spids[ids.spids.length - 1]!)
      .toUint8Array()
  );
  const spgr = escherHeader(0xf003, 0x0f, 0, shapesLength);
  const dg = escherHeader(0xf002, 0x0f, 0, fdg.length + spgr.length + shapesLength);

  shapes.forEach((shape, index) => {
    const head = index === 0 ? concatUint8Arrays([dg, fdg, spgr, group]) : new Uint8Array(0);
    stream.append(BiffId.MsoDrawing, concatUint8Arrays([head, bodies[index]!]));
    stream.append(BiffId.Obj, shape.obj(index + 1));
    if (shape.text !== undefined) {
      stream.append(BiffId.MsoDrawing, textbox);
      stream.append(BiffId.TxO, shape.text.txo);
      for (const part of shape.text.continues) {
        stream.append(BiffId.Continue, part);
      }
    }
  });
}

function anchorBytes(anchor: ShapeAnchor): Uint8Array {
  return new BinaryWriter()
    .writeUint16(anchor.flags ?? 0)
    .writeUint16(anchor.col1)
    .writeUint16(anchor.dx1)
    .writeUint16(anchor.row1)
    .writeUint16(anchor.dy1)
    .writeUint16(anchor.col2)
    .writeUint16(anchor.dx2)
    .writeUint16(anchor.row2)
    .writeUint16(anchor.dy2)
    .toUint8Array();
}

/** `FtCmo` ([MS-XLS] 2.5.143): the object type, its id and flags. */
export function ftCmo(objectType: number, objectId: number, flags: number): Uint8Array {
  return new BinaryWriter()
    .writeUint16(0x0015)
    .writeUint16(0x0012)
    .writeUint16(objectType)
    .writeUint16(objectId)
    .writeUint16(flags)
    .writeZeros(12)
    .toUint8Array();
}
