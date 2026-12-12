/**
 * The `x14` extension in XLSB, read against Excel's own XLSX save of the same workbook.
 *
 * Excel keeps a conditional format the classic records cannot hold — a formula or a threshold naming another sheet, a
 * custom icon set — and the Excel 2010 settings of a data bar among a sheet's future records, and a validation naming
 * another sheet in `BrtDVal14`. None of it was read. Each fixture here is one workbook Excel saved twice (formulon's
 * corpus, pinned in `xlsb/corpus/manifest.ts` as an XLSB and its XLSX twin), so the two reads agreeing is the statement
 * "the XLSB reader gives what Excel's XLSX says" — checked against Excel, not against this codec's own writer.
 *
 * Skipped when the corpus is absent (`pnpm corpus:xlsb`), as every corpus test is. `.node` because it reads files.
 */
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";

import { extractAll } from "@archive/unzip/extract";
import { Cell, ConditionalFormatting, DataValidation, Workbook } from "@excel";
import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { iterateBiffRecords, XlsbReader } from "@excel/xlsb/binary";
import { XLSB_CORPUS, XLSB_CORPUS_TWINS } from "@excel/xlsb/corpus/manifest";
import { XLSB_CORPUS_CACHE } from "@excel/xlsb/corpus/paths";
import { readFrtHeader } from "@excel/xlsb/frt-header";
import { MS_XLSB_RECORD_NAMES } from "@excel/xlsb/spec/record-names";
import { describe, expect, it } from "vitest";

const corpus = (name: string): Uint8Array | undefined => {
  const path = join(XLSB_CORPUS_CACHE, name);
  return existsSync(path) ? new Uint8Array(readFileSync(path)) : undefined;
};

/** A value with its object keys sorted and its `undefined` fields gone: what two readers agree about. */
function canonical(value: unknown): unknown {
  const plain: unknown = JSON.parse(JSON.stringify(value));
  const sort = (node: unknown): unknown =>
    Array.isArray(node)
      ? node.map(sort)
      : node !== null && typeof node === "object"
        ? Object.fromEntries(
            Object.keys(node)
              .sort()
              .map(key => [key, sort((node as Record<string, unknown>)[key])])
          )
        : node;
  return sort(plain);
}

/** Each sheet's conditional formats and validations. */
function formats(workbook: Workbook.Handle): unknown {
  return canonical(
    Workbook.listWorksheets(workbook).map(sheet => ({
      conditionalFormatting: ConditionalFormatting.list(sheet),
      validations: DataValidation.list(sheet)
    }))
  );
}

/**
 * Where the XLSX twin says less than the XLSB does. Excel's `x14` XLSX names a `#REF!` through another workbook's
 * link by the sheet alone (`Gone!#REF!`) where its XLSB keeps the link (`[2]Gone!#REF!`); the XLSB reading is the one
 * that still says which workbook it was.
 */
const EXPECTED_DIFFERENCES: Readonly<Record<string, { xlsx: string; xlsb: string }>> = {
  "fml-x14_expression_unknown_sheet.xlsb": { xlsx: "Gone!#REF!", xlsb: "[2]Gone!#REF!" },
  "fml-x14_list_dv_unknown_sheet.xlsb": { xlsx: "Gone!#REF!", xlsb: "[2]Gone!#REF!" }
};

const available = XLSB_CORPUS_TWINS.filter(
  twin => corpus(twin.name) !== undefined && corpus(twin.twinOf) !== undefined
);

describe.runIf(available.length > 0)("x14 conditional formatting against Excel's XLSX", () => {
  it.each(available.map(twin => [twin.twinOf, twin.name] as const))(
    "%s reads as its XLSX twin does",
    async (xlsbName, xlsxName) => {
      const xlsb = formats(await Workbook.read(corpus(xlsbName)!));
      const xlsx = formats(await Workbook.read(corpus(xlsxName)!));
      const expected = EXPECTED_DIFFERENCES[xlsbName];
      expect(
        expected === undefined
          ? xlsb
          : JSON.parse(JSON.stringify(xlsb).replaceAll(expected.xlsb, expected.xlsx))
      ).toEqual(xlsx);
      // Not vacuous: every pair has something in the extension.
      expect(JSON.stringify(xlsb)).toContain(xlsbName.includes("dv") ? "list" : "rules");
    }
  );

  it("reads every rule with nothing about them reported lost", async () => {
    for (const twin of available) {
      const { lost } = await Workbook.readWithDiagnostics(corpus(twin.twinOf)!);
      expect(
        lost.filter(entry => /conditional|validation/i.test(entry)),
        twin.twinOf
      ).toEqual([]);
    }
  });

  it("keeps them through an XLSX save", async () => {
    for (const twin of available) {
      const read = await Workbook.read(corpus(twin.twinOf)!);
      const again = await Workbook.read(
        await Workbook.toBuffer(read, { format: "xlsx", unsupported: "ignore" })
      );
      // Everything read survives, and nothing is added: a bar is written with an `x14` half only when it has one.
      expect(formats(again), twin.twinOf).toEqual(formats(read));
    }
  });
});

describe.runIf(corpus("fml-x14_V7.xlsb") !== undefined)("a data bar of its own", () => {
  it("keeps every setting and colour Excel stated", async () => {
    const sheet = Workbook.listWorksheets(await Workbook.read(corpus("fml-x14_V7.xlsb")!))[0]!;
    expect(canonical(ConditionalFormatting.list(sheet))).toEqual(
      canonical([
        {
          ref: "A1:A10",
          rules: [
            {
              type: "dataBar",
              priority: 1,
              x14Id: "{5A1E0C11-0000-4000-8000-000000000007}",
              cfvo: [{ type: "formula", value: "Sheet2!$A$1" }, { type: "max" }],
              // Its own lengths: a bar with no classic half has no other place for them.
              minLength: 5,
              maxLength: 95,
              border: true,
              gradient: false,
              negativeBarColorSameAsPositive: false,
              negativeBarBorderColorSameAsPositive: false,
              axisPosition: "auto",
              direction: "rightToLeft",
              color: { argb: "FF638EC6" },
              borderColor: { argb: "FF112233" },
              negativeFillColor: { argb: "FF445566" },
              negativeBorderColor: { argb: "FF778899" },
              axisColor: { argb: "FFAABBCC" }
            }
          ]
        }
      ])
    );
  });

  it("reads an icon set's threshold on another sheet, reversed and without values", async () => {
    const sheet = Workbook.listWorksheets(await Workbook.read(corpus("fml-x14_V11.xlsb")!))[0]!;
    expect(ConditionalFormatting.list(sheet)[0]!.rules[0]).toMatchObject({
      type: "iconSet",
      iconSet: "4Arrows",
      reverse: true,
      showValue: false,
      cfvo: [
        { type: "percentile", value: 0 },
        { type: "formula", value: "Sheet2!$A$1" },
        { type: "percentile", value: 50 },
        { type: "percentile", value: 75 }
      ]
    });
  });
});

/** The sheet's conditional-formatting records — the classic blocks and the `x14` extension — by name and payload. */
function formattingRecords(part: Uint8Array): { name: string; payload: Uint8Array }[] {
  const out: { name: string; payload: Uint8Array }[] = [];
  let inside = false;
  for (const record of iterateBiffRecords(part, "sheet")) {
    const name = MS_XLSB_RECORD_NAMES.get(record.id) ?? String(record.id);
    if (name === "BrtBeginConditionalFormatting" || name === "BrtBeginConditionalFormattings") {
      inside = true;
    }
    if (inside) {
      out.push({ name, payload: record.payload });
    }
    if (name === "BrtEndConditionalFormatting" || name === "BrtEndConditionalFormattings") {
      inside = false;
    }
  }
  return out;
}

/** The 3D reference tokens, whose `ixti` names an entry of the workbook's own `BrtExternSheet` table. */
const PTG_3D = new Set([0x3a, 0x3b, 0x5a, 0x5b, 0x7a, 0x7b]);
/** `PtgRefErr3d` and `PtgAreaErr3d`, by how many bytes after the token may differ: the `ixti` and the unused rest. */
const PTG_ERR_3D = new Map([
  [0x3c, 8],
  [0x5c, 8],
  [0x7c, 8],
  [0x3d, 14],
  [0x5d, 14],
  [0x7d, 14]
]);

/**
 * Whether two payloads are the same record, allowing for what is not the rule's to decide: the `ixti` after a 3D
 * reference — an index into the workbook's `BrtExternSheet` table, which this writer numbers by sheet and Excel by
 * first use — and the unused bytes of a `#REF!` through one, which Excel fills with what the reference was; an `icv` of an RGB colour in a differential format (Excel 0xFF, this writer 0, both "no palette index"),
 * a `BrtFRTBegin`'s version stamp, an icon set's unused bits, which Excel leaves holding whatever it had, and
 * `BrtBeginCFRule14`'s `cbFmla1` and `cbFmla2`, which this writer gives as the formula's `cce`, as the specification
 * says, and Excel sometimes as two more.
 */
function sameRecord(name: string, excel: Uint8Array, ours: Uint8Array): boolean {
  if (name === "BrtFRTBegin") {
    return true;
  }
  if (excel.length !== ours.length) {
    return false;
  }
  let lengths: readonly number[] = [];
  if (name === "BrtBeginCFRule14") {
    const reader = new XlsbReader(excel, 0, "rule");
    readFrtHeader(reader, "rule");
    // iType, iTemplate, dxfId, iPri, iParam, two reserved (28 bytes) and the flag word (2): then cbFmla1 and 2.
    const at = reader.position + 30;
    lengths = [at, at + 1, at + 2, at + 3, at + 4, at + 5, at + 6, at + 7];
  }
  for (let index = 0; index < excel.length; index++) {
    if (excel[index] === ours[index] || lengths.includes(index)) {
      continue;
    }
    const after3d =
      PTG_3D.has(excel[index - 1]!) ||
      PTG_3D.has(excel[index - 2]!) ||
      Array.from({ length: 14 }, (_, back) => back + 1).some(
        back => (PTG_ERR_3D.get(excel[index - back]!) ?? 0) >= back
      );
    const iconBits =
      (name === "BrtBeginIconSet" && index === 4) || (name === "BrtBeginIconSet14" && index === 8);
    const icv =
      name === "BrtDXF" &&
      excel[index] === 0xff &&
      ours[index] === 0 &&
      (excel[index - 1]! & 0x01) === 1;
    if (after3d || icv || (iconBits && (excel[index]! & 0x07) === (ours[index]! & 0x07))) {
      continue;
    }
    return false;
  }
  return true;
}

const formulon = XLSB_CORPUS.filter(
  entry => entry.origin === "formulon" && corpus(entry.name) !== undefined
);

describe.runIf(formulon.length > 0)("x14 conditional formatting written to XLSB", () => {
  it.each(formulon.map(entry => entry.name))(
    "%s is rebuilt as Excel wrote it, and reads back the same",
    async name => {
      const source = corpus(name)!;
      const read = await Workbook.read(source);
      // An edit, so the package is rebuilt rather than passed through.
      Cell.setValue(Workbook.listWorksheets(read)[0]!, "ZZ998", "rebuilt");
      // Nothing about the formats is reported lost; what is (a pivot table's phonetic strings) is unrelated.
      await Workbook.toBuffer(read, { format: "xlsb" }).catch((error: unknown) => {
        if (!(error instanceof ExcelUnsupportedFeatureError)) {
          throw error;
        }
        expect(error.items.filter(item => /conditional|validation/i.test(item))).toEqual([]);
      });
      const written = await Workbook.toBuffer(read, { format: "xlsb", unsupported: "ignore" });
      await expectValidXlsb(written);
      expect(formats(await Workbook.read(written))).toEqual(formats(await Workbook.read(source)));

      const before = await extractAll(source);
      const after = await extractAll(written);
      for (const [path, file] of before) {
        if (!/^xl\/worksheets\/sheet\d+\.bin$/.test(path)) {
          continue;
        }
        const excel = formattingRecords(file.data);
        const ours = formattingRecords(after.get(path)!.data);
        expect(
          ours.map(entry => entry.name),
          path
        ).toEqual(excel.map(entry => entry.name));
        excel.forEach((entry, index) => {
          expect(
            sameRecord(entry.name, entry.payload, ours[index]!.payload),
            `${path} ${entry.name} #${index}`
          ).toBe(true);
        });
      }
    }
  );
});
