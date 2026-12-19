# Contributors

Thank you to everyone who has opened a pull request against documonster. A pull request that was closed rather than
merged still shaped the library: it reported a real problem, proposed a direction, or was folded into a wider fix.

- [Shenghan Gao](https://github.com/wy193777) — [#8](https://github.com/documonster/documonster/pull/8): typed the streaming workbook reader and writer from
  exceljs's declarations, with fewer `any`s.
- [Asher Gomez](https://github.com/iuioiua) — [#12](https://github.com/documonster/documonster/pull/12),
  [#17](https://github.com/documonster/documonster/pull/17): removed redundant date-time utilities and fixed the
  README's code snippets.
- [Jasen Pan](https://github.com/Jasenpan1987) — [#48](https://github.com/documonster/documonster/pull/48): read a style id of 0 as a style rather than
  as none when reconciling a workbook.
- [SanjayBabu SP](https://github.com/SanjayBabuSP) — [#74](https://github.com/documonster/documonster/pull/74),
  [#113](https://github.com/documonster/documonster/pull/113), [#131](https://github.com/documonster/documonster/pull/131),
  [#141](https://github.com/documonster/documonster/pull/141): fixed border styles, proposed converting a workbook to PDF
  with its style corrections, and evaluated formula cells before a PDF export.
- [Petr Chalov](https://github.com/PetrChalov) — [#115](https://github.com/documonster/documonster/pull/115): proposed an abstract worksheet for the
  worksheet model.
- [Tsvetan Topalov](https://github.com/tsvetowntopalov) — [#188](https://github.com/documonster/documonster/pull/188): found invalid XML on write,
  `importSheet` aliasing and picture and group corruption, and fixed them.
- [James Crowley](https://github.com/jamescrowley) — [#196](https://github.com/documonster/documonster/pull/196): ignored XML filter nodes in an
  autofilter's filter column.
- [Rene Car](https://github.com/arc4nis8) — [#206](https://github.com/documonster/documonster/pull/206),
  [#207](https://github.com/documonster/documonster/pull/207): embedded one font face per style so bold and italic survive
  in a PDF, and kept glyphs' left side bearings when subsetting a font.
- [Rafael Santana](https://github.com/rafaelsantana6) — [#215](https://github.com/documonster/documonster/pull/215),
  [#216](https://github.com/documonster/documonster/pull/216): proposed first-class XLSB workbook support, and finding a
  CSV's next newline in one scan rather than two.
- [Hang Li](https://github.com/hang-li-glean) — [#245](https://github.com/documonster/documonster/pull/245): kept the
  numeric value of a cell whose number format is a literal.
- [kane-mason](https://github.com/kane-mason) — [#255](https://github.com/documonster/documonster/pull/255): kept a
  styled cell that points at a shared formula when blank cells are collapsed.
- [andrew snelling](https://github.com/snelling-a) — [#302](https://github.com/documonster/documonster/pull/302): found that a streamed sheet lost its
  name and state when the workbook's relationship target is absolute or `./`-prefixed, and fixed it.
