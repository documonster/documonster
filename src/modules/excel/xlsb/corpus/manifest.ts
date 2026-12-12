/**
 * The reference corpus, pinned so anyone can reproduce it.
 *
 * **Why this list exists at all.** Every layout claim in this module is an assertion about what Excel
 * writes, and until now the files those assertions were read off lived in a temporary directory on one
 * machine, reachable only through `DOCUMONSTER_XLSB_CORPUS_DIR`. That is not a corpus, it is a private
 * note: nobody else could confirm a single offset, and nobody could tell whether a later run used the
 * same bytes. Pinning the revision and the digest turns "read off Excel's output" from a claim into a
 * procedure.
 *
 * **Why they are downloaded rather than committed.** They are other projects' test fixtures. Their
 * licensing is not ours to assume and 283 KiB of third-party binaries does not belong in the published
 * package, so `pnpm corpus:xlsb` fetches them into the gitignored `tmp/` cache and verifies each digest.
 * The gate that uses them skips when the cache is absent, so a contributor who has not fetched it is
 * never blocked — but a contributor who has gets the same bytes this module was written against.
 *
 * **Why three upstreams.** Calamine's fixtures are Excel's own output across locales and date systems,
 * which is what establishes record layouts. Apache POI's carry features Calamine's do not — hyperlinks,
 * comments, a workbook of assorted odds and ends — which is what shows whether a layout read from one
 * file generalises. Two independent collections disagreeing about a field is a fact worth having. Formulon's
 * (Apache-2.0) are Excel 365's saves of the `x14` extension — conditional formatting and validations among the
 * sheet's future records — which neither of the others has a single record of; each comes with Excel's XLSX save
 * of the same workbook, its twin, so a reading of one can be held to the other.
 *
 * A digest mismatch is a hard failure, not a warning. Upstream is free to change a fixture; this module
 * is not free to keep asserting the old bytes while reading the new ones.
 */

/**
 * How much authority a fixture has over a layout claim.
 *
 * `excel` files are Excel's own output and are what establishes a record's shape. `reduced` files were
 * hand-trimmed for a bug report — they read correctly and legitimately omit records every real workbook
 * has, so they must not be held to the conformance checks. `nonconformant` files were written by Excel
 * and contradict the specification: `poi-Simple.xlsb` says "Microsoft Excel 2007 Beta 2" in its own
 * document properties, writes `iTabID` as 0 where the spec says the value MUST be between 1 and 0xFFFF,
 * and puts four integers before the strings in a `BrtBundleSh` that has room for two.
 *
 * The distinction is load-bearing rather than descriptive. Without it a beta's mistake becomes evidence
 * about the format, and the temptation is to widen a codec to accept it — which is how a reader comes to
 * accept two layouts and write a third. These files are kept precisely because reading them *without*
 * treating them as authoritative is the behaviour worth testing.
 */
export type CorpusAuthority = "excel" | "reduced" | "nonconformant" | "encrypted";

/** One pinned fixture. */
export interface CorpusEntry {
  /** Local filename in the cache, prefixed by its origin so the two collections cannot collide. */
  readonly name: string;
  readonly origin: "calamine" | "poi" | "formulon";
  readonly authority: CorpusAuthority;
  /** Raw URL, pinned to a commit rather than a branch. */
  readonly url: string;
  readonly sha256: string;
  readonly bytes: number;
}

/**
 * Two of these are encrypted.
 *
 * `cal-pass_protected.xlsb` (password `1234`) and `poi-protected_passtika.xlsb` (`tika`) are OLE-wrapped
 * Agile-encrypted workbooks — not ZIP packages at all — written by tools other than this library. They
 * are pinned to test that the reader decrypts what others encrypt, and refuses each cleanly without its
 * password; a corpus that contained only files that work would not be a corpus of what people have.
 */
export const XLSB_CORPUS: readonly CorpusEntry[] = [
  {
    name: "cal-any_sheets.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/any_sheets.xlsb",
    sha256: "ad645571475f1e30875610fc51ad7726d8b7af296850135bc593e15ead0e28c6",
    bytes: 14837
  },
  {
    name: "cal-date.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/date.xlsb",
    sha256: "68d36adf4d4de3890209e786eeb89a98778d25158628f83e96587e652fbb4eca",
    bytes: 7711
  },
  {
    name: "cal-date_1904.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/date_1904.xlsb",
    sha256: "afc2478a94822c624c44291c8455c172d6d45cc7828849f0168950b9230cb7d8",
    bytes: 7709
  },
  {
    name: "cal-issue127.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue127.xlsb",
    sha256: "7a1eebd5b6d8f560a91babd3831f1133d964b1b094b848dd00c933d905ca0e09",
    bytes: 13868
  },
  {
    name: "cal-issue_182.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue_182.xlsb",
    sha256: "c34351496e7e2874504e272a696f3919da54c33939e78cafc877f1976a25a562",
    bytes: 12657
  },
  {
    name: "cal-issue_186.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue_186.xlsb",
    sha256: "c0b99eb23c7031a6af7d295c64f291fa807551c59adb433a54562cc95a3d443d",
    bytes: 8465
  },
  {
    name: "cal-issue_419.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue_419.xlsb",
    sha256: "ac265de7165e4c1af712d44f23f43b04bc0ffcb705de478813e3d13819993f4a",
    bytes: 5748
  },
  {
    name: "cal-issue_666_lost_sheets.xlsb",
    origin: "calamine",
    authority: "reduced",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue_666_lost_sheets.xlsb",
    sha256: "7cdde22f11a823309ac2cbd663580c70d834b54f527239b8790dea4477a3b32f",
    bytes: 1748
  },
  {
    name: "cal-issue_666_panic.xlsb",
    origin: "calamine",
    authority: "reduced",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issue_666_panic.xlsb",
    sha256: "466bbc38d665e16b7d5446b908e3b414faaafd1666c0f13512ba9ef5da20684b",
    bytes: 1760
  },
  {
    name: "cal-issues.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/issues.xlsb",
    sha256: "06c648de5529e022ef399a2b6ebc227040e9fdf71a0780e19e614f556bdb53d7",
    bytes: 19226
  },
  {
    name: "cal-pass_protected.xlsb",
    origin: "calamine",
    authority: "encrypted",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/pass_protected.xlsb",
    sha256: "f790bbce8ccad2a6f3d58f85b830d625a46924d49e356ac51d862bc18d3a938d",
    bytes: 16384
  },
  {
    name: "cal-picture.xlsb",
    origin: "calamine",
    authority: "excel",
    url: "https://raw.githubusercontent.com/tafia/calamine/5c02e86e99ec5c1fb1dcc15e64c2bbaf19bff60d/tests/picture.xlsb",
    sha256: "978d13b99eab37eb644df007d04237c59528dac50c002b060f3558b39e50772b",
    bytes: 55437
  },
  {
    name: "poi-51519.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/51519.xlsb",
    sha256: "53ebff181db309ae9b602780591836515678db7590aeb59942f9c3348fe61192",
    bytes: 10897
  },
  {
    name: "poi-62815.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/62815.xlsb",
    sha256: "2c1da74896f383b8cb33cb128bfeef20783572b81ca48410229bb098ac5c3565",
    bytes: 10665
  },
  {
    name: "poi-Simple.xlsb",
    origin: "poi",
    authority: "nonconformant",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/Simple.xlsb",
    sha256: "41b0c82bfa682f968d69e05e23137232d6c89ea4f24439786f0b779be319929b",
    bytes: 9161
  },
  {
    name: "poi-WithTextBox.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/WithTextBox.xlsb",
    sha256: "019fcd1672d45d557fcc4e2de334c8685a49c07c132075a3618c83db832f08b4",
    bytes: 10076
  },
  {
    name: "poi-bug66682.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/bug66682.xlsb",
    sha256: "490f0430a6bd44bdf697c7a41a898bce632ce2b775797c3b8c1517764c0900b3",
    bytes: 9580
  },
  {
    name: "poi-comments.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/comments.xlsb",
    sha256: "d22daaebbc2a18d29cc3d6f1bb257cad1d880a32311a7def0b288f795b6340d6",
    bytes: 10796
  },
  {
    name: "poi-date.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/date.xlsb",
    sha256: "fbb969989aabed2e057b2ddfc4cfd10ef1f6ebe9b7697c3755283515158d5b09",
    bytes: 7566
  },
  {
    name: "poi-hyperlink.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/hyperlink.xlsb",
    sha256: "6675f4bde45d1291e1d56783b7abe2857f56837ca674c7877dfc125fb49a4724",
    bytes: 7882
  },
  {
    name: "poi-protected_passtika.xlsb",
    origin: "poi",
    authority: "encrypted",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/protected_passtika.xlsb",
    sha256: "316aafa78433238ea38ecd39be718f3b64a81f54f95fa942a1038104ead99c5e",
    bytes: 14336
  },
  {
    name: "poi-sample.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/sample.xlsb",
    sha256: "8cf995ace93f9d0e3bf34b6bdb1355ff46db2d418f6f3fb7943fdc4ca1db4d1b",
    bytes: 10843
  },
  {
    name: "poi-testVarious.xlsb",
    origin: "poi",
    authority: "excel",
    url: "https://raw.githubusercontent.com/apache/poi/f1a042ff46f0c70665785ebf5901cb1923b315f1/test-data/spreadsheet/testVarious.xlsb",
    sha256: "8c600e97d719b0266dcfb49c1872feb8d10c6ed12bc768ff16ace7dae555ebfc",
    bytes: 22715
  },
  {
    name: "fml-colorscale.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/colorscale.xlsb",
    sha256: "07ec9d448cb92595ce3de81a422b6452e319f92fde2dbb737b19c62da8d46df8",
    bytes: 8480
  },
  {
    name: "fml-custom_iconset.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/custom_iconset.xlsb",
    sha256: "7c0e6eb65717557feaf24cc8e079b83753502063853c6e4a9aecd6b0bddb2263",
    bytes: 8063
  },
  {
    name: "fml-databar.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/databar.xlsb",
    sha256: "8d196adfd503988a4c6db9270075a531035e6e2e7d00f17c84980f18fbc9bbd8",
    bytes: 8476
  },
  {
    name: "fml-formula_other_sheet.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/formula_other_sheet.xlsb",
    sha256: "8f43bad739bdcdf4091c50b8ccc7cb11556babf141ed24b6121160299d549562",
    bytes: 8538
  },
  {
    name: "fml-iconset_novalue.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/iconset_novalue.xlsb",
    sha256: "098316c73c55bdb9156e98f1940a53cee51febfa5b87fb5fb0aed20637f202c5",
    bytes: 8477
  },
  {
    name: "fml-iconset_reverse.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/iconset_reverse.xlsb",
    sha256: "7a7192569ee719ba5c3092502e307b6d1ece9e78a0c1471ce5a5d52356194cd9",
    bytes: 8475
  },
  {
    name: "fml-cf_shared_id_B1.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_shared_id/B1_sit.xlsb",
    sha256: "cace19f0c2cd46d8e7d45d50356bc98f7e32c0ea55cd7c7070ac34d136eec221",
    bytes: 8493
  },
  {
    name: "fml-cf_shared_id_D1.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_shared_id/D1_sit.xlsb",
    sha256: "b5e34afb714cdeb64d5cbfe03dcd619625d9453c93d9e3efd3070ea2be49af76",
    bytes: 8564
  },
  {
    name: "fml-x14_single_databar.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/win/x14_structural/single_databar_0_base.xlsb",
    sha256: "eb116f165efe55aa908a2b3dedaaecdafc20039826e5cd4798c99fdfefdb644c",
    bytes: 8368
  },
  {
    name: "fml-x14_union_databar.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/win/x14_structural/union_databar_0_base.xlsb",
    sha256: "b5c6cfd004f19c40701eeb11b8d43a3fe9fd91f2bd69a016e4756f5e9422d65b",
    bytes: 8372
  },
  {
    name: "fml-x14_G1_pivot_scope.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/G1_pivot_scope_sit.xlsb",
    sha256: "e81f6e1cf369d9f9cdf87ba68f582bae59f0110f53c24161b8e333f17995b6cb",
    bytes: 11418
  },
  {
    name: "fml-x14_W6.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W6_sit.xlsb",
    sha256: "8311abf15bf65799e5ac078dcd9624c3c81ff23770e716abadf1e64e6f56b947",
    bytes: 8490
  },
  {
    name: "fml-x14_W11.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W11_sit.xlsb",
    sha256: "fddbfb0842c3b771c79bcb616a6a4688a978da1a7c9315db107edc6e0a11d9a6",
    bytes: 8497
  },
  {
    name: "fml-x14_W12.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W12_sit.xlsb",
    sha256: "0ebefcf387058cbc5f1a07b08431150aef2a869a33c6a9ed339fa57238d0e773",
    bytes: 8491
  },
  {
    name: "fml-x14_W13.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W13_sit.xlsb",
    sha256: "5df9d473c23ee9973dcb15ca0e572835eb55d5b5c24d1f1f1f4cfba2e585ad73",
    bytes: 8497
  },
  {
    name: "fml-x14_W14.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W14_sit.xlsb",
    sha256: "005b08c417de58568435be5044362af6a1bf6cc405d845e31521329580049aec",
    bytes: 8487
  },
  {
    name: "fml-x14_W15.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W15_sit.xlsb",
    sha256: "ec3e663a7590f1e8e90053157180730d4f7181e14d2e392fee38763d79f73dd7",
    bytes: 8528
  },
  {
    name: "fml-x14_databar_formula_threshold.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/databar_formula_threshold_F1_sit.xlsb",
    sha256: "92a107250ed48af91932a30c7183f7037afd42933f9488bf74f3d049837b1df9",
    bytes: 8595
  },
  {
    name: "fml-x14_expression_unknown_sheet.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_dv_external_link/expression_cf_unknown_sheet_excel_saved.xlsb",
    sha256: "38b5ed8e3e55c91cf82939c650b747ef6ddb3f4edcad4bd7ea59b79ddcb7dc65",
    bytes: 9087
  },
  {
    name: "fml-x14_list_dv_unknown_sheet.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_dv_external_link/list_dv_unknown_sheet_excel_saved.xlsb",
    sha256: "e70f08bb3e134adba1f92686f7768eb0e4b2c22dd693943e27dcfb84f93e6d1c",
    bytes: 9047
  },
  {
    name: "fml-x14_V7.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/V7_sit.xlsb",
    sha256: "3563b306952b1440d1c05b4c8797dd056c34538dc95ca4456a0c33914f614b71",
    bytes: 8517
  },
  {
    name: "fml-x14_V11.xlsb",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/V11_sit.xlsb",
    sha256: "4d90eaec625a9fc95f642e3add3b66ac98a8b5a1d2f900629879ce25876d0d6c",
    bytes: 8486
  }
];

/** Excel's XLSX save of a corpus XLSB: the same workbook in the other container, to hold a reading of it to. */
export interface CorpusTwin extends CorpusEntry {
  /** The corpus XLSB, by its cache name. */
  readonly twinOf: string;
}

/**
 * The XLSX twins, fetched beside the XLSB corpus. Read by `xlsb/__tests__/x14-corpus.node.test.ts`, which reads each
 * pair and requires the two to give one conditional-formatting and validation model.
 */
export const XLSB_CORPUS_TWINS: readonly CorpusTwin[] = [
  {
    name: "fml-colorscale.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/colorscale.xlsx",
    sha256: "f90acce5c6cb08c85ee5f06db7a309e0b9f8a3f32525659baa54438d9516e109",
    bytes: 8788,
    twinOf: "fml-colorscale.xlsb"
  },
  {
    name: "fml-custom_iconset.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/custom_iconset.xlsx",
    sha256: "8aa6a5f6922ffb792af3dcb52739e70e8dee019df5adcd4f4a8d9ecfacd9872a",
    bytes: 8648,
    twinOf: "fml-custom_iconset.xlsb"
  },
  {
    name: "fml-databar.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/databar.xlsx",
    sha256: "9a50d21b483b481beedb79dcf4218109f563038650135ebf8bce0df0e5c05c25",
    bytes: 8778,
    twinOf: "fml-databar.xlsb"
  },
  {
    name: "fml-formula_other_sheet.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/formula_other_sheet.xlsx",
    sha256: "1a7ec704bae2ac40bb8ac6ce896aa25e6152ec5e9e5ed69510d6d6de6b0143c7",
    bytes: 8984,
    twinOf: "fml-formula_other_sheet.xlsb"
  },
  {
    name: "fml-iconset_novalue.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/iconset_novalue.xlsx",
    sha256: "6aa30276252caaf23754b4984aa5479256606e6b1e5945ab8d301917b4589551",
    bytes: 8796,
    twinOf: "fml-iconset_novalue.xlsb"
  },
  {
    name: "fml-iconset_reverse.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/xlsb_parity/cfcompanion/iconset_reverse.xlsx",
    sha256: "501f1da994e2ef6e848103ad6b62b1e0b1ce2bcff9422bd9cc74de19ae7a2ac5",
    bytes: 8794,
    twinOf: "fml-iconset_reverse.xlsb"
  },
  {
    name: "fml-cf_shared_id_B1.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_shared_id/B1_sit.xlsx",
    sha256: "99889f26fc8763655361ffb10f39c6c1e4c1a54b1040ea431bb3d1807b041e43",
    bytes: 8945,
    twinOf: "fml-cf_shared_id_B1.xlsb"
  },
  {
    name: "fml-cf_shared_id_D1.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_shared_id/D1_sit.xlsx",
    sha256: "a7029471bab8fd865992d057072f4c09c11dfd74bbd60d55e776653cb5e20cb1",
    bytes: 9067,
    twinOf: "fml-cf_shared_id_D1.xlsb"
  },
  {
    name: "fml-x14_single_databar.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/win/x14_structural/single_databar_0_base.xlsx",
    sha256: "33d2809f1fcd11c98ea143ad7a37cf75be7d9f1d7a15a9f323705b117280cea1",
    bytes: 9301,
    twinOf: "fml-x14_single_databar.xlsb"
  },
  {
    name: "fml-x14_union_databar.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/win/x14_structural/union_databar_0_base.xlsx",
    sha256: "b05ba3c6a6dd3f2a07963788655381ba6b4d20a28f0d084700260352bb6f143d",
    bytes: 9308,
    twinOf: "fml-x14_union_databar.xlsb"
  },
  {
    name: "fml-x14_G1_pivot_scope.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/G1_pivot_scope_sit.xlsx",
    sha256: "edba36a3631df0294211d4fa467c90cb0888acd884ad2aca83cf26fbe9c63924",
    bytes: 13783,
    twinOf: "fml-x14_G1_pivot_scope.xlsb"
  },
  {
    name: "fml-x14_W6.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W6_sit.xlsx",
    sha256: "6ac04797880f5a2fbe783757d85503d1a3a6ed48f7748ecbac81c5370dadba0d",
    bytes: 8909,
    twinOf: "fml-x14_W6.xlsb"
  },
  {
    name: "fml-x14_W11.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W11_sit.xlsx",
    sha256: "0189d38a6c0126d2533ea83b712e00a71957981f2c641ad1eb6dda80b2cfc02f",
    bytes: 8912,
    twinOf: "fml-x14_W11.xlsb"
  },
  {
    name: "fml-x14_W12.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W12_sit.xlsx",
    sha256: "ab836424366de18b04428600432391a97b88befd875e794035e005a774590c0f",
    bytes: 8883,
    twinOf: "fml-x14_W12.xlsb"
  },
  {
    name: "fml-x14_W13.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W13_sit.xlsx",
    sha256: "f3f0ba503c42046e6be89d05a51b6af44b8dd5d55ddd42a10a7c619d34978574",
    bytes: 8912,
    twinOf: "fml-x14_W13.xlsb"
  },
  {
    name: "fml-x14_W14.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W14_sit.xlsx",
    sha256: "48bdbbaef8ee60650a5595af0daf7b787067522f2eba7cca14af5fcdfb97e4ae",
    bytes: 8884,
    twinOf: "fml-x14_W14.xlsb"
  },
  {
    name: "fml-x14_W15.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/W15_sit.xlsx",
    sha256: "b4226e17b8e0515da33a89340a860f559d3272b1a8c34fd4103f5aca10d69da9",
    bytes: 9015,
    twinOf: "fml-x14_W15.xlsb"
  },
  {
    name: "fml-x14_databar_formula_threshold.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/x14_visual_cross/databar_formula_threshold_F1_sit.xlsx",
    sha256: "f7658112089843d4b31560b781ece68e0a53b8f6b48f0422dfa19df12409a8e3",
    bytes: 9033,
    twinOf: "fml-x14_databar_formula_threshold.xlsb"
  },
  {
    name: "fml-x14_expression_unknown_sheet.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_dv_external_link/expression_cf_unknown_sheet_excel_saved.xlsx",
    sha256: "20c0ca155ad40a4f70ac128524b9abcd44f03faaae3a1b9ef09b8526592a2741",
    bytes: 10405,
    twinOf: "fml-x14_expression_unknown_sheet.xlsb"
  },
  {
    name: "fml-x14_list_dv_unknown_sheet.xlsx",
    origin: "formulon",
    authority: "excel",
    url: "https://raw.githubusercontent.com/libraz/formulon/e49de9e5fcd9308af6d1f4849fc33f14a6c1db4e/tests/fixtures/excel/cf_dv_external_link/list_dv_unknown_sheet_excel_saved.xlsx",
    sha256: "14b88511bf69f426b9ef0c3d56f4ee809d0c4eaf9a0393d202901695388d871b",
    bytes: 10344,
    twinOf: "fml-x14_list_dv_unknown_sheet.xlsb"
  }
];
