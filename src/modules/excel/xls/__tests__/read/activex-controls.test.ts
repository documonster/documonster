import { readCfb, writeCfb } from "@archive/cfb/cfb";
import { Cell, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

const u16 = (value: number): number[] => [value & 0xff, value >> 8];

/** `bytes`, an `.xls`, with `records` put before its first worksheet's `EOF`. */
function withSheetRecords(bytes: Uint8Array, records: number[][]): Uint8Array {
  const entries = readCfb(bytes);
  const book = entries.find(entry => entry.name === "Workbook")!;
  const stream = book.data;
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  // The globals' `BoundSheet8` gives the sheet's offset; its `EOF` is the first after it.
  let sheetStart = -1;
  for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true)) {
    if (view.getUint16(at, true) === 0x0085) {
      sheetStart = view.getUint32(at + 4, true);
      break;
    }
  }
  let eof = sheetStart;
  while (view.getUint16(eof, true) !== 0x000a) {
    eof += 4 + view.getUint16(eof + 2, true);
  }
  const inserted = records.flat();
  const data = Uint8Array.from([...stream.subarray(0, eof), ...inserted, ...stream.subarray(eof)]);
  return writeCfb(entries.map(entry => (entry === book ? { ...entry, data } : entry)));
}

const record = (id: number, payload: number[]): number[] => [
  ...u16(id),
  ...u16(payload.length),
  ...payload
];

/** A picture `Obj`, as Excel writes an ActiveX control (`fCtl` in `FtPioGrbit`) or a picture. */
const pictureObject = (id: number, pioGrbit: number): number[] =>
  record(0x005d, [
    // FtCmo: a picture, its id, flags, twelve unused bytes.
    ...u16(0x15),
    ...u16(0x12),
    ...u16(0x08),
    ...u16(id),
    ...u16(0x2011),
    ...new Array(12).fill(0),
    // FtCf: a metafile. FtPioGrbit. FtEnd.
    ...u16(0x07),
    ...u16(2),
    ...u16(0x0002),
    ...u16(0x08),
    ...u16(2),
    ...u16(pioGrbit),
    ...u16(0x00),
    ...u16(0)
  ]);

describe("ActiveX controls", () => {
  it("are reported as controls, not as pictures whose drawing could not be read", async () => {
    const wb = Workbook.create();
    Cell.setValue(Workbook.addWorksheet(wb, "S"), "A1", 1);
    const bytes = withSheetRecords(await Workbook.toBuffer(wb, { format: "xls" }), [
      // `fAutoPict | fCtl | fPrstm`, which Excel writes for a `Forms.CheckBox.1`.
      pictureObject(1, 0x0031),
      pictureObject(2, 0x0031)
    ]);
    const { lost } = await Workbook.readWithDiagnostics(bytes);
    expect(lost).toEqual(["S: 2 ActiveX control(s), which the model does not hold"]);
  });
});
