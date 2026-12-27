# @office-kit/xlsx

## 0.28.1

### Patch Changes

- [#327](https://github.com/office-kit/xlsx/pull/327) [`5ead664`](https://github.com/office-kit/xlsx/commit/5ead6641359aedebcbb9b8264b58de9b49607d5e) Thanks [@ed-ssemakula](https://github.com/ed-ssemakula)! - fix: files written with `fflate` 0.8.4 open in LibreOffice, and archives of more than 65 535 entries save again. `^0.8.3` already resolved to 0.8.4 on a fresh install. That version leaves the data-descriptor flag out of the ZIP directory, which LibreOffice reports as a file that could not be loaded; the writer now sets it. It also writes ZIP64 records itself, which made ours throw `OpenXmlNotImplementedError`; ours are gone, so `fflate` 0.8.4 is now the minimum.

- [#326](https://github.com/office-kit/xlsx/pull/326) [`3d217df`](https://github.com/office-kit/xlsx/commit/3d217df5507516372e8b6a38efc50263f9eb6e87) Thanks [@ed-ssemakula](https://github.com/ed-ssemakula)! - fix: line feeds and tabs in a cell's text are written literally instead of as `_x000A_` / `_x0009_` ([#323](https://github.com/office-kit/xlsx/issues/323)). Excel decodes both forms, but openpyxl, pandas and other readers showed the code in the cell. Carriage returns are still written as `_x000D_`, because XML parsers turn a literal one into a line feed.

- [#328](https://github.com/office-kit/xlsx/pull/328) [`ff34d89`](https://github.com/office-kit/xlsx/commit/ff34d89b92a4a5060fe40fb3defde2083a7b1a05) Thanks [@ed-ssemakula](https://github.com/ed-ssemakula)! - perf(io): an image placed in several cells or sheets is stored in the file once. `saveWorkbook` and `workbookToBytes` used to write a copy of the bytes for every picture, so a list with a photo or logo on each row grew by the size of the image per row. Pictures share a part when they hold the same `Uint8Array`, which is what passing the same bytes to `loadImage` gives, and what `loadWorkbook` gives for pictures that share a part in the file.

- [#330](https://github.com/office-kit/xlsx/pull/330) [`bf4fe87`](https://github.com/office-kit/xlsx/commit/bf4fe8704c77a9269055c46c4e399a9f36ab1a83) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: an archive with exactly 65 535 entries opens. That count is also the marker for ZIP64, so the reader looked for ZIP64 records, which such an archive does not have, and threw `OpenXmlIoError`.

## 0.28.0

### Minor Changes

- [#321](https://github.com/office-kit/xlsx/pull/321) [`11b75e3`](https://github.com/office-kit/xlsx/commit/11b75e3d1d7b26eac32adf834d7a30ece9df8d8f) Thanks [@baseballyama](https://github.com/baseballyama)! - feat(streaming): a write-only worksheet can freeze panes ([#320](https://github.com/office-kit/xlsx/issues/320)). `ws.setFreezePanes(topLeft)` takes the same `"A2"` ref or `{ rows, cols }` counts as the modelled `setFreezePanes` and rejects the same inputs. Like `setColumnWidth`, call it before the first `appendRow`; a later call throws `OpenXmlIoError`. A sheet that never calls it is written as before.

## 0.27.0

### Minor Changes

- [#318](https://github.com/office-kit/xlsx/pull/318) [`49e1821`](https://github.com/office-kit/xlsx/commit/49e182187df4919bd15d654c776f69460cb5e487) Thanks [@baseballyama](https://github.com/baseballyama)! - feat(worksheet): `insertRows(wb, ws, at, count?)` and `deleteRows(wb, ws, at, count?)` insert and delete whole rows the way Excel does ([#313](https://github.com/office-kit/xlsx/issues/313)). Everything that carries a row position follows: cells, row heights, merges, hyperlinks, notes, threaded comments, data validations, conditional formats, tables, the AutoFilter, sort state, protected ranges, selections, page breaks, sparklines, pictures and charts, pivot tables and defined names (print areas included). Every formula in the workbook that points at the sheet is rewritten: references move with their cells, a range that straddles the edit grows or shrinks, and a reference to deleted cells becomes `#REF!`. Inserted rows take the height, cell styles, conditional formats and validations of the row above. The result was compared against real Excel on the same edits. Cached formula results are kept, the workbook is flagged to recalculate on open, and its calc chain is dropped so Excel does not ask to repair the file. An edit that would leave a wrong file (cutting through an array formula or a pivot table, deleting a table's header row or a pivot's whole source, or moving a sheet that holds OLE objects / form controls) throws `OpenXmlSchemaError` and leaves the workbook unchanged.

## 0.26.1

### Patch Changes

- [#315](https://github.com/office-kit/xlsx/pull/315) [`27c42da`](https://github.com/office-kit/xlsx/commit/27c42da157aac469d58caf06ae63141744fe0d6a) Thanks [@aqeelat](https://github.com/aqeelat)! - perf(worksheet): coalesce adjacent columns with identical properties into a single `<col>` range when serializing `<cols>`, on both the modelled and the write-only writer. A uniform band (for example 2,451 columns at `width="0.3"`) now emits one `<col min max>` element instead of thousands, shrinking the worksheet part and speeding up reloads. Entries are merged only at serialization time — the `columnDimensions` map, the public API, and files with differing properties or gaps are unchanged, and output stays functionally equivalent in Excel.

## 0.26.0

### Minor Changes

- [#311](https://github.com/office-kit/xlsx/pull/311) [`e249894`](https://github.com/office-kit/xlsx/commit/e24989468ab6f5add072fa1f1cda3fdcfc6f057d) Thanks [@baseballyama](https://github.com/baseballyama)! - feat(chart): write and read combo charts. `PlotArea.additionalCharts` holds further chart groups drawn in the same plot area (columns plus a line, or a series on a secondary value axis), and `additionalCatAx` / `additionalValAx` define the axes they use. Loading a combo chart made in Excel now keeps every chart group instead of only the first one. `chartToBytes` throws `OpenXmlSchemaError` when an additional chart group names an axis the plot area doesn't define.

  feat(chart): `Legend.legendEntry` hides (`{ idx, delete: true }`) or restyles (`{ idx, txPr }`) the legend row of a single series, and survives load and save.

  fix(chart): a series named with an empty literal (`<c:tx><c:v/></c:tx>`) lost its name on load, so re-saving put the helper series that name hides back into the legend.

  fix(chart): a chart number format containing double quotes (for example `0.0"%"` or `0,"万"`) was written into the `formatCode` attribute unescaped, so Excel reported the file as damaged.

  fix(io): saving and loading rejected byte arrays created in another JavaScript realm — for example `TextEncoder` output or file bytes under a jsdom test environment — with "ReadableStream entries are not yet supported" or "fromBuffer expects a Buffer or Uint8Array".

## 0.25.0

### Minor Changes

- [#196](https://github.com/office-kit/xlsx/pull/196) [`d0bfad9`](https://github.com/office-kit/xlsx/commit/d0bfad99f85272cfe274e96c14c1839daf9ff2ad) Thanks [@kibertoad](https://github.com/kibertoad)! - Breaking (types only): remove `WriteOnlyOptions.estimatedMaxRow`. It was documented as "Reserved, currently ignored", so passing it never did anything. TypeScript callers that pass it get an excess-property error; delete the property from the `createWriteOnlyWorkbook` options object. Runtime behaviour is unchanged.

- [#308](https://github.com/office-kit/xlsx/pull/308) [`f3363d6`](https://github.com/office-kit/xlsx/commit/f3363d67b2ee9200fb6ee63601d7f8da00247468) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `loadWorkbook` threw `OpenXmlSchemaError: expected one of [major, minor], got "none"` on a stylesheet font with `<scheme val="none"/>`, which Excel writes for fonts that opt out of the theme ([#306](https://github.com/office-kit/xlsx/issues/306)). `FontScheme` now includes `'none'`, and the value is kept on save in cell, differential and rich-text fonts alike. A rich-text run with a scheme outside `none` / `major` / `minor` now throws `OpenXmlSchemaError` on load, as the same value in `styles.xml` already did.

  Breaking (types only): code that switches exhaustively over `FontScheme`, or builds a `Record<FontScheme, …>`, needs a `'none'` entry.

- [#309](https://github.com/office-kit/xlsx/pull/309) [`104c199`](https://github.com/office-kit/xlsx/commit/104c199b08b15f74e83d375e8d05f5fd402419da) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: notes (legacy comments) lost their formatting and their box on save ([#307](https://github.com/office-kit/xlsx/issues/307)). A loaded note now keeps its rich-text runs in the new `LegacyComment.richText`, and its box's `anchor` (position and size) and `visible` (shown, not only on hover) from the VML drawing; all three are written back. `text` stays the note's content: runs are written only while they join to exactly `text`, and `editCommentText` drops them. `makeLegacyComment`, `setComment` and `setComments` accept the new fields. `makeLegacyComment` throws when `richText` does not join to `text`, and saving throws when an `anchor` value is not a non-negative integer. Comment text now decodes and encodes `_xHHHH_` escapes as cell strings already do, so a note's line breaks are written as `_x000A_` (Excel and LibreOffice read them back as line breaks).

## 0.24.2

### Patch Changes

- [#303](https://github.com/office-kit/xlsx/pull/303) [`77a8f6e`](https://github.com/office-kit/xlsx/commit/77a8f6eec4940b5c2a635da9590b6a915ece5d97) Thanks [@baseballyama](https://github.com/baseballyama)! - perf: `loadWorkbookStream`'s `iterRows` / `iterValues` no longer slow down on wide sheets full of styled empty cells (`<c r="X1" s="n"/>`), the shape many business exports have. The row walk now drives the XML parser directly instead of handing each SAX event through an async iterator, which makes it several times faster on such sheets; cell references are also parsed without a regex, which speeds up `loadWorkbook` too ([#302](https://github.com/office-kit/xlsx/issues/302))

## 0.24.1

### Patch Changes

- [#300](https://github.com/office-kit/xlsx/pull/300) [`a85c818`](https://github.com/office-kit/xlsx/commit/a85c818e4c16d7434bf820be0c98c796928b08ca) Thanks [@baseballyama](https://github.com/baseballyama)! - chore: republish 0.24.0 unchanged. The 0.24.0 GitHub release and its tag were withdrawn after the repository history was rewritten to remove third-party material. The npm package 0.24.0 is still valid and identical in code to 0.24.1.

## 0.24.0

### Minor Changes

- [#257](https://github.com/office-kit/xlsx/pull/257) [`5ff0e9a`](https://github.com/office-kit/xlsx/commit/5ff0e9afb2b9069e3d05661cab5b503fb1521cf1) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: AutoFilter custom conditions, Top 10 and dynamic (e.g. above average) filters were dropped on load/save; colour and icon filters are now kept verbatim. The sort Excel stores inside `<autoFilter>` and in table parts is kept too (`AutoFilter.sortState`, `TableDefinition.sortState`). Breaking: `FilterColumn` gains `custom`, `top10`, `dynamic` and `raw` variants, so code reading `values` must first check `kind === 'filters'`.

- [#251](https://github.com/office-kit/xlsx/pull/251) [`05f3818`](https://github.com/office-kit/xlsx/commit/05f3818cd10526be81562e7416b49e0063c5e6dc) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: charts kept their series names and scatter / bubble charts kept both value axes through load and save. Series names (`<c:tx>`) were dropped on load, so legends showed "Series1". The X value axis of a scatter chart was lost and replaced by a default one sharing the Y axis's id. It is now read into the new `PlotArea.xValAx`. Typed series names are written as `<c:v>` instead of an empty-formula reference.

- [#233](https://github.com/office-kit/xlsx/pull/233) [`f4d50eb`](https://github.com/office-kit/xlsx/commit/f4d50eb4d7e8619cc8c66e705173b2478ca07c42) Thanks [@baseballyama](https://github.com/baseballyama)! - feat: model drawing shapes, text boxes and connectors, and worksheet sparklines

  - `DrawingItem.content` gains a `shape` kind for `<xdr:sp>` (including text boxes, `textBox: true`) and `<xdr:cxnSp>` (`connector: true`): preset or custom geometry, fill, outline, the theme `style` reference and the text body all round-trip, and `makeShapeDrawingItem` builds one. Shapes the model can't carry faithfully — with a macro, a hyperlink, shape locks or `<xdr:clientData>` flags — are still kept verbatim as `unsupported`. Code that switches on `content.kind` should handle the new `shape` variant; such shapes were previously reported as `unsupported`.
  - `Worksheet.sparklineGroups` reads and writes Excel 2010 sparklines (`<x14:sparklineGroups>`): line / column / win-loss (`stacked`) type, the high / low / negative / first / last / markers flags, colours, axis settings and the data-range ↔ location pairs. `makeSparklineGroup` applies Excel's default colours. The field is optional (`addWorksheet` sets it to `[]`), so older `Worksheet` literals still compile. Other worksheet `<extLst>` entries are preserved, and the `<extLst>` is now written as the last worksheet child, where the schema requires it.
  - Breaking for exhaustive matches: a `switch` on `DrawingItem.content.kind` that ends in a `never` check stops compiling until it adds `case 'shape':`. Nothing else in the public types was removed or narrowed.
  - `@office-kit/xlsx/drawing` now also exports `makePresetGeometry`, `PRESET_SHAPE_NAMES`, `makeLine` and the geometry / line types.

- [#288](https://github.com/office-kit/xlsx/pull/288) [`287e347`](https://github.com/office-kit/xlsx/commit/287e347c51c812d224d831a7e4ddc0e0c972ac9e) Thanks [@baseballyama](https://github.com/baseballyama)! - feat: `getCellDisplayText` renders Japanese era dates and Japanese-locale names the way Excel does: `[$-411]ggge"年"m"月"d"日"` shows `令和5年3月15日`, and `[$-411]` sections print `aaa` / `ddd` as `水`, `mmm` as `3月` and `AM/PM` as `午前` / `午後`. `isDateFormat` now treats `g` and `aaa` codes as dates.

- [#252](https://github.com/office-kit/xlsx/pull/252) [`4dd2e8e`](https://github.com/office-kit/xlsx/commit/4dd2e8e6bac1a2bc4d0f6efa3bdf4cf943ce0b6e) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: a `.xlsm` with no macros, or a template, is saved in its own format again. Before, any workbook without a `vbaProject` was saved with the plain `.xlsx` workbook content type, and Excel refused to open the result under its `.xlsm` name ("file format or file extension is not valid"). The new `Workbook.fileFormat` (`'xlsx' | 'xlsm' | 'xltx' | 'xltm'`) is set by `loadWorkbook` and decides the content type on save; a `vbaProject` still makes the file macro-enabled.

- [#260](https://github.com/office-kit/xlsx/pull/260) [`c4fc25e`](https://github.com/office-kit/xlsx/commit/c4fc25e7e21df4569dcc5a8aca92fc19c3a909e5) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: a rotated pie chart (Angle of first slice) lost its rotation on load/save. `PieChart.firstSliceAng` now round-trips, as it already did for doughnuts.

- [#233](https://github.com/office-kit/xlsx/pull/233) [`f4d50eb`](https://github.com/office-kit/xlsx/commit/f4d50eb4d7e8619cc8c66e705173b2478ca07c42) Thanks [@baseballyama](https://github.com/baseballyama)! - feat: create and edit PivotTables from a worksheet range

  - `addPivotTable(wb, ws, { source, anchor, rows, columns, filters, values, layout, subtotals, rowGrandTotals, columnGrandTotals })` creates a PivotTable and writes its report cells. Row and column items of a date column are written with that column's date format, so they read as dates rather than serial numbers. Values aggregate with sum / count / average / max / min, report filters take one selected item, and the compact, outline and tabular layouts are supported. `refreshPivotTable` recomputes the report after the definition or source data changes, `removePivotTable` deletes it, and `getPivotTableAt`, `getPivotSourceFields`, `getPivotFieldItems`, `getPivotTableOutputRef` and `nextPivotTableName` help build UIs on top.
  - `saveWorkbook` writes the pivot cache definition, cache records and pivotTable parts and wires them into `workbook.xml`, the rels and `[Content_Types].xml`. The cache is marked `refreshOnLoad`, so Excel rebuilds the report from the source when the file opens.
  - `loadWorkbook` now reads a pivot back into `Worksheet.pivotTables` when the model can hold all of it — every pivot this library writes, and plain Excel pivots. Pivots that use anything the model lacks (hidden items, grouping, calculated fields, custom styles or number formats, …) are still carried through byte for byte, and `listPassthroughPivotTables` describes them by field name. A loaded pivot that is lifted into the model is regenerated on save rather than copied, so its `wb.pivotCaches` entry and its passthrough parts no longer appear after load.
  - `renameSheet` now re-points PivotTable sources that name the renamed sheet.

- [#233](https://github.com/office-kit/xlsx/pull/233) [`f4d50eb`](https://github.com/office-kit/xlsx/commit/f4d50eb4d7e8619cc8c66e705173b2478ca07c42) Thanks [@baseballyama](https://github.com/baseballyama)! - feat: `SheetView.showOutlineSymbols` reads and writes the sheet view's outline-symbol visibility (Excel's Ctrl+8 toggle)

- [#259](https://github.com/office-kit/xlsx/pull/259) [`7a3ecd8`](https://github.com/office-kit/xlsx/commit/7a3ecd84b1be773b59801fcf9a23693284808f85) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: a split or frozen sheet lost all but its first `<selection>`, so after a round-trip Excel reopened on the frozen corner instead of the selected cell. Breaking: `SheetView.selection` is now `SheetView.selections` (one per pane); `activeSelection(view)` returns the active pane's.

- [#233](https://github.com/office-kit/xlsx/pull/233) [`f4d50eb`](https://github.com/office-kit/xlsx/commit/f4d50eb4d7e8619cc8c66e705173b2478ca07c42) Thanks [@baseballyama](https://github.com/baseballyama)! - feat: read and write Excel threaded comments

  - `Worksheet.threadedComments` models Excel 365 threaded comments (`xl/threadedComments/`): cell, author, creation time, text, replies via `parentId`, the resolved (`done`) state and @mentions. `makeThreadedComment` from `@office-kit/xlsx/worksheet` builds one with a fresh id.
  - `Workbook.persons` models the comment authors (`xl/persons/person.xml`); `makePerson` from `@office-kit/xlsx/workbook` builds one.
  - `Workbook.persons` and `Worksheet.threadedComments` are optional, so `Workbook` / `Worksheet` object literals written for earlier versions still compile. `createWorkbook` and `addWorksheet` set them to `[]`; when they are absent the workbook has no threaded comments.
  - On save, each thread also gets the legacy "[Threaded comment]" note and VML shape Excel writes, so older readers still show it and Excel opens the file without repair. On load, those placeholders are recognised and no longer show up in `Worksheet.legacyComments`.
  - `Workbook.authors` is deprecated: it was never read or written, and threaded-comment authors are now in `Workbook.persons`. It is still there, so existing code keeps compiling.
  - Threaded-comment and person parts are now read into `Worksheet.threadedComments` and `Workbook.persons` instead of `Workbook.passthrough`. They are still written back on save; code that looked them up in `passthrough` no longer finds them there.
  - `duplicateSheet` gives the copied threads and their @mentions new ids, since Excel rejects ids repeated across sheets.

### Patch Changes

- [#293](https://github.com/office-kit/xlsx/pull/293) [`9b65d19`](https://github.com/office-kit/xlsx/commit/9b65d19f4edb284d602ca55a144e7db90ce1ef73) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: built-in number formats 44 (Accounting) and 47 now carry the codes Excel renders. `getCellDisplayText` showed Accounting cells as a bare number (`1234.5` instead of `$1,234.50`), and id 47 as `0101.4` instead of `01:01.4`.

- [#236](https://github.com/office-kit/xlsx/pull/236) [`5cd3933`](https://github.com/office-kit/xlsx/commit/5cd39335449dbbfbe7f9c4d049e75e6c6c0583d4) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: Excel no longer asks to repair workbooks with histogram, Pareto, box & whisker, waterfall, funnel, treemap or sunburst charts

  - Each `cx:` chart is now saved with its chart style and color parts. Excel refused a chartex chart without them and removed it on repair.
  - Histogram and Pareto bin settings are written the way the schema defines them. `binCount` / `binSize` become child elements, and automatic binning writes nothing. They used to be written as attributes, which Excel rejected.
  - The box & whisker quartile method is written as `<cx:statistics quartileMethod="…"/>`. It used to be `<cx:quartileMethod val="…"/>`, which Excel rejected.
  - Re-saving a workbook that Excel wrote with one of these charts no longer drops the `xmlns:cx1` declaration that `<mc:Choice Requires="cx1">` refers to. The same applies to any prefix named in `Requires`, `mc:Ignorable`, `mc:MustUnderstand` or `mc:ProcessContent` inside content kept verbatim.

- [#233](https://github.com/office-kit/xlsx/pull/233) [`f4d50eb`](https://github.com/office-kit/xlsx/commit/f4d50eb4d7e8619cc8c66e705173b2478ca07c42) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: drop the `fast-xml-parser` runtime dependency, shrinking `@office-kit/xlsx/io`

  - `parseXml` now uses a small built-in lexer instead of `fast-xml-parser`, which removes about 74 kB minified (about 20 kB brotli) from bundles that load workbooks. Parse results are unchanged: the new lexer is checked against `fast-xml-parser` on every XML part of the test fixtures.
  - A payload whose only top-level content is text followed by a stray closing tag (for example `x</q>`) used to throw a raw `RangeError` (stack overflow). It now throws `OpenXmlSchemaError` like any other unreadable payload.

- [#258](https://github.com/office-kit/xlsx/pull/258) [`38253c9`](https://github.com/office-kit/xlsx/commit/38253c9f57df3a25b33b5fa5754a1a376d62db30) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `addDefinedName` and `addTable` / `addExcelTable` accepted names Excel rejects (`T1`, `R2C3`, names with spaces), producing a file Excel offered to repair. They now throw `OpenXmlSchemaError`.

- [#261](https://github.com/office-kit/xlsx/pull/261) [`1c23b8b`](https://github.com/office-kit/xlsx/commit/1c23b8b385b126c220a65e1f5b221f5aff105dfd) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: workbooks with form controls (and other Office 2010+ extensions) came back with `mc:Choice Requires="a14"` pointing at a prefix that had been renamed to `ns0`, so Excel offered to repair the file. Excel's extension namespaces now keep their usual prefixes (`a14`, `x14ac`, `xr`, `c16`, …).

- [#279](https://github.com/office-kit/xlsx/pull/279) [`9695de5`](https://github.com/office-kit/xlsx/commit/9695de540e3eea776d75385e85a0e2d06c97157a) Thanks [@baseballyama](https://github.com/baseballyama)! - perf: `mergeCells` and `unmergeCells` compare ranges as numbers instead of building an A1 string for every existing merge, so adding many merges to a sheet is several times faster (10,000 merges: 2.5 s → 0.6 s).

- [#266](https://github.com/office-kit/xlsx/pull/266) [`8ea6cd6`](https://github.com/office-kit/xlsx/commit/8ea6cd681f7ee1a1ddf17160e99ec32d95a0791b) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `getCellDisplayText` ignored comparison sections (`[<1000]0;[<1000000]0.0,"K";0.0,,"M"` showed `12345` instead of `12.3K`), and showed serials 0 and 60 as 12/31/1899 and 2/28/1900 instead of Excel's 1/0/1900 and 2/29/1900.

- [#288](https://github.com/office-kit/xlsx/pull/288) [`287e347`](https://github.com/office-kit/xlsx/commit/287e347c51c812d224d831a7e4ddc0e0c972ac9e) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `getCellDisplayText` keeps the decimal point when a format shows no fraction digits, as Excel does (`0.` shows `2.`, `#.##` shows `5.` for 5)

- [#253](https://github.com/office-kit/xlsx/pull/253) [`c864e9c`](https://github.com/office-kit/xlsx/commit/c864e9cc95b5414c1f5913bbb9272cfb3110bcdf) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: table column names with a line break and table column formulas survived load and save. Excel writes a line break in a header as `_x000a_`, and the name was kept with that sequence, so it no longer matched the header cell. Calculated-column (`<calculatedColumnFormula>`) and custom total-row (`<totalsRowFormula>`) formulas were dropped on load and never written.

- [#285](https://github.com/office-kit/xlsx/pull/285) [`591b883`](https://github.com/office-kit/xlsx/commit/591b8833c8b31f8070491b343165d965e7034d43) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `saveWorkbook` / `workbookToBytes` now throw `OpenXmlSchemaError` when a conditional-formatting rule's `dxfId` points past the stylesheet's differential formats. Such a file was written before, and Excel silently refused to open it. Add the format with `addDxf(wb.styles, ...)` first.

## 0.23.4

### Patch Changes

- [#197](https://github.com/office-kit/xlsx/pull/197) [`7f3a817`](https://github.com/office-kit/xlsx/commit/7f3a8174afd7e6ceca34934ab02ff9249a1f1f2d) Thanks [@kibertoad](https://github.com/kibertoad)! - Documentation corrections where a docblock described behaviour the code does not have. No runtime change.

  - `getMergedCells`, `listHyperlinks`, `listDataValidations`, `listTables`, `listComments`, `listCustomProperties` and the stylesheet pool accessors (`listFonts`, `listFills`, `listBorders`, `listCellXfs`, `listCellStyleXfs`) were documented as returning a "snapshot". They return a read-only view of the live array, so later mutations are visible through it, and a `removeAll*` replaces the array outright and leaves an earlier return value stale. Copy the result before mutating the sheet while reading it.
  - `shiftRange` said its result was "clamped to the OOXML grid". It throws, as `shiftRangeStr` already documented.
  - `listDefinedNames` offered `{ scope: undefined }` for workbook-scope names. That spelling does not compile under `exactOptionalPropertyTypes` and would list every name if it did; `{ scope: 'workbook' }` is the one that narrows.

- [#194](https://github.com/office-kit/xlsx/pull/194) [`eb28b55`](https://github.com/office-kit/xlsx/commit/eb28b55590d2cd201e1abd5106b5a759affa244e) Thanks [@kibertoad](https://github.com/kibertoad)! - `cellValueAsNumber` now reads a rich-text cell, which its documentation has always described ("rich-text concats then parses"). The branch was missing, so a number typed into a cell carrying per-run formatting returned `undefined` while `cellValueAsString` on the same cell returned `"42"`.

- [#228](https://github.com/office-kit/xlsx/pull/228) [`4107257`](https://github.com/office-kit/xlsx/commit/41072573737cd1d80e4c776a4ad71cdc556e8c18) Thanks [@baseballyama](https://github.com/baseballyama)! - Save worksheet fonts in an order accepted by Excel and Open XML SDK validation, including fonts imported from native Mac Excel workbooks.

- [#221](https://github.com/office-kit/xlsx/pull/221) [`ff2134b`](https://github.com/office-kit/xlsx/commit/ff2134bf9c920c444db26184e974a5d3498f9d7c) Thanks [@baseballyama](https://github.com/baseballyama)! - Keep local defined names and the active sheet attached to their original tabs when sheets are moved, swapped, inserted, or removed. Duplicate local names with their sheet and allocate unique table names for copied tables.

- [#214](https://github.com/office-kit/xlsx/pull/214) [`a31feee`](https://github.com/office-kit/xlsx/commit/a31feee078b00835b033cb0dcc584721585c2417) Thanks [@baseballyama](https://github.com/baseballyama)! - Preserve the VBA relationship and printer-settings content type when saving macro-enabled workbooks. Register the VBA binary by part name so it cannot change the type of unrelated `.bin` parts.

## 0.23.3

### Patch Changes

- [#210](https://github.com/office-kit/xlsx/pull/210) [`a124169`](https://github.com/office-kit/xlsx/commit/a1241693de3d3e765a693470dce51e6861744e7e) Thanks [@baseballyama](https://github.com/baseballyama)! - Fix stylesheet fonts incorrectly enabling bold, italic, strike-through and other toggles when their XML value is false. Preserve explicit false font values, including differential fonts, and XF flags such as `applyFont="0"` when saving workbooks.

## 0.23.2

### Patch Changes

- [#207](https://github.com/office-kit/xlsx/pull/207) [`55be009`](https://github.com/office-kit/xlsx/commit/55be00944b3e927b6984a9a6c16dffcc5ac04924) Thanks [@baseballyama](https://github.com/baseballyama)! - Fix loading workbooks whose stylesheet fonts contain `<u val="none"/>`. Preserve explicit no-underline values in cell and differential fonts when saving, and render them without an underline in `fontToCss`.

## 0.23.1

### Patch Changes

- [#195](https://github.com/office-kit/xlsx/pull/195) [`28a3cc9`](https://github.com/office-kit/xlsx/commit/28a3cc97da1cbdcbe60cbe871526d6af7f60e266) Thanks [@kibertoad](https://github.com/kibertoad)! - `mergeCells` and `clearRange` no longer cost time proportional to the area of the range: the work is bounded by the populated cells on the sheet. Both walked every coordinate of the rectangle, so merging a band Excel lets a caller name was unusable at scale: `mergeCells(ws, 'A:J')` took 57 ms on a sheet holding 20 cells, and a whole-sheet `mergeCells(ws, 'A1:XFD1048576')` walked seventeen billion coordinates and effectively never returned. Both now finish in well under a millisecond on the same sheet.

  Each axis is enumerated whichever way is smaller, so a small range on a sheet with hundreds of thousands of rows stays cheap too.

- [#192](https://github.com/office-kit/xlsx/pull/192) [`b097a8d`](https://github.com/office-kit/xlsx/commit/b097a8dffb6727439249f88b47d5d95be73e3e05) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: `loadWorkbook` failed on a shared formula filled into column XFD, and gave a shared formula filled down to the last row a reference past row 1048576. Both now wrap to the opposite edge of the grid, which is what Excel shows for the same file: a formula referencing `B1048576`, filled one row down, reads `B1`. A token past the grid such as `A2000000` is a name to Excel and is no longer shifted.

- [#203](https://github.com/office-kit/xlsx/pull/203) [`8581fad`](https://github.com/office-kit/xlsx/commit/8581fad3096955ae22eef4fed7ab89c49fa40ae9) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: `loadWorkbook` dropped the sheet from a sheet-qualified defined name in the dependent cells of a shared formula. A formula `Data!total+B1` filled down read `total+B2` in the next cell, which then referred to a different name or to none, and a save wrote that text back out. It now reads `Data!total+B2`.

## 0.23.0

### Minor Changes

- [#188](https://github.com/office-kit/xlsx/pull/188) [`2e80670`](https://github.com/office-kit/xlsx/commit/2e80670a986c79df762b3fd9c0e55c788c754aff) Thanks [@kibertoad](https://github.com/kibertoad)! - `setPrintArea` now writes a sheet-qualified value. It previously stored the `ref` verbatim, so `setPrintArea(wb, 0, 'A1:E20')` produced `_xlnm.Print_Area` = `A1:E20`, which Excel resolves against whatever sheet is active rather than the one the name is scoped to. The sheet title is taken from `sheetIndex` and always quoted, the way Excel writes built-in names, so `'A1:E20'` becomes `'Report'!A1:E20` and each leg of a multi-area range is qualified on its own. An already-qualified `ref` is stored as given.

  `setPrintArea` also throws `OpenXmlSchemaError` instead of writing a print area Excel rejects:

  - `sheetIndex` names no sheet on the workbook, or names a chartsheet;
  - `ref` is empty or has an empty leg (`A1:B2,,D1:E2`);
  - a qualified leg names a different sheet (`Other!A1:E20` on sheet `Report`).

  Callers reading `_xlnm.Print_Area` values back out of `listPrintAreas` or `getDefinedName` will see the qualified form. `getDefinedNameTarget` can now resolve those values, which it could not before.

### Patch Changes

- [#201](https://github.com/office-kit/xlsx/pull/201) [`5dfd6cf`](https://github.com/office-kit/xlsx/commit/5dfd6cf01216647e9829e4ef04482f9cbef210c9) Thanks [@kibertoad](https://github.com/kibertoad)! - `getDefinedNameTarget` no longer throws `missing "!" delimiter` on a sheet-scoped name whose value has no sheet prefix, such as `_xlnm.Print_Area` = `$A$1:$E$20`. Other tools, and earlier versions of `setPrintArea`, write print areas that way. An unqualified leg now resolves to the sheet the name is scoped to. A workbook-scoped name with an unqualified value still throws, since it names no sheet.

- [#200](https://github.com/office-kit/xlsx/pull/200) [`cff81df`](https://github.com/office-kit/xlsx/commit/cff81dfaec96503d1ea9dcaacbd1430729bb0111) Thanks [@kibertoad](https://github.com/kibertoad)! - `bindValue(cell, '=')` stores the text `=` instead of throwing, and `inferCellType('=')` returns `'s'`. Excel keeps a lone `=` typed into a cell as text; every other string that starts with `=` still takes the formula path, and the ones Excel refuses (`'= '`, `'==A1'`) still throw.

  Correction to the 0.22.0 notes, which said reading was unaffected: a `<formula>`, `<formula1>`, `<formula2>` or `<definedName>` stored as `==$A$1>0` loaded as `=$A$1>0` before 0.22.0 and loads as `$A$1>0` since, and an `<f>` with three or more leading `=` no longer keeps one. The rejection added in 0.22.0 names the constructor that rejected the text, so `setFormula` and `bindValue` report `makeFormula`.

## 0.22.0

### Minor Changes

- [#191](https://github.com/office-kit/xlsx/pull/191) [`8f61e51`](https://github.com/office-kit/xlsx/commit/8f61e51a0c0f15d1ee0d6d65c5d8fc41407781dc) Thanks [@kibertoad](https://github.com/kibertoad)! - Writing a cell past Excel's 32,767-unit ceiling now throws `OpenXmlSchemaError` naming the cell and both lengths, instead of producing a workbook Excel reports as needing repair. Applies to plain strings, rich text (counted across the cell's runs, not per run) and a cached formula string result, on both the modelled and the write-only path.

  The ceiling counts UTF-16 code units, the unit `String.length` counts and Excel's own `LEN` reports: 16,384 emoji are 16,384 characters but 32,768 code units, and Excel refuses that cell.

  Adds `MAX_CELL_TEXT_LENGTH` to `@office-kit/xlsx/utils` so a caller with text of unknown length can shorten it before the write rather than handle a thrown error. A slice has to keep a surrogate pair together, since a lone surrogate is rejected further down as unrepresentable in XML.

  Reading is unchanged, so a file from a producer that does not check still loads; saving it back out fails until the cell named in the error is shortened.

- [#185](https://github.com/office-kit/xlsx/pull/185) [`e45e46a`](https://github.com/office-kit/xlsx/commit/e45e46ae06f96f3ed30edbd9965ff1ef8256124b) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: `copyRange` corrupted an overlapping same-sheet copy, and both range movers left stale cells behind.

  `copyRange`'s write loop read `ws.rows` as it went, so a copy shifted by less than its own height or width re-read cells it had already written: `copyRange(ws, 'A1:A3', 'A2:A4')` over `[1, 2, 3]` produced `[1, 1, 1, 1]` instead of `[1, 1, 2, 3]`. Source cells are now read in full before the first write.

  Behaviour changes that go with it:

  - `copyRange` / `moveRange` replace the landing rectangle whole, the way pasting over a selection in Excel does. A coordinate whose source cell is empty now lands empty instead of keeping whatever the destination held. Previously `copyRange(ws, 'A1:A3', 'C1:C3')` with an empty `A2` left `C2` untouched, so a copied block could arrive with a foreign value wedged into its gap.
  - A destination cell no longer keeps its own `hyperlinkId` / `commentId` when a copy or move lands on it. Copying an unlinked cell over a linked one used to leave the new value wearing the old link. Cross-sheet copies still drop the source's ids, since those index the source sheet's own `hyperlinks` / `legacyComments` arrays.
  - The return value counts populated source cells only. For a sparse source overlapping its target it can now be lower than before: the old count included destination cells the loop had created itself and then re-read.

  `opts.targetWs` has to be a sheet in the same workbook. `styleId` indexes that workbook's `cellXfs` and is copied verbatim, so cells copied into a second workbook arrive wearing whichever style occupies the same slot there. This was always true; it is now stated on both functions.

- [#189](https://github.com/office-kit/xlsx/pull/189) [`d8df7a8`](https://github.com/office-kit/xlsx/commit/d8df7a876a9d73b02c27bc885b392856bed32acc) Thanks [@kibertoad](https://github.com/kibertoad)! - Formula text that still begins with `=` after the leading one is removed is now rejected instead of reaching the file. `normalizeFormulaText` strips exactly one `=`, so a hand-built `{ kind: 'formula', formula: '==A1' }` was written as `<f>=A1</f>`, which Excel reports as damaged, and `makeFormula('==A1')` stored `=A1` on the value and then wrote `<f>A1</f>`, a different formula from the one the caller passed.

  `makeFormula`, `setFormula`, `bindValue`, the array / shared / data-table constructors, `makeDefinedName`, `makeCfRule` and `makeDataValidation` now throw `OpenXmlSchemaError` for such text, as do the `<f>`, `<formula>`, `<formula1>`, `<formula2>` and `<definedName>` serialisers for a value built as a literal. The message names the call or the cell it came from. `'==A1'` is invalid in Excel's formula bar too, so there is no reading to recover: stripping the second `=` would silently store `A1`.

  Reading is unaffected. A file whose formula text carries the doubled prefix still loads, with the prefix removed, as before.

- [#193](https://github.com/office-kit/xlsx/pull/193) [`de7376e`](https://github.com/office-kit/xlsx/commit/de7376ee421a3d54fa8b68053d0bb413d9a6c784) Thanks [@kibertoad](https://github.com/kibertoad)! - `loadWorkbookStream` now reports rich text the way `loadWorkbook` does. It flattened a shared or inline string built from `<r>` runs into the joined plain text, so per-run formatting (bold, colour, size) was reachable through one entry point and not the other, even though `ReadOnlyCell.value` is typed `CellValue` and so already admitted the rich-text variant. A cell that `loadWorkbook` reports as `{ kind: 'rich-text', runs }` now reads the same way when streamed.

  A CDATA section inside a streamed cell's `<v>` or `<t>` also read as empty, so `<t><![CDATA[a<b]]></t>` streamed as `''` where `loadWorkbook` reported `'a<b'`. The streaming reader now reads it as text.

  Callers that relied on a streamed rich-text cell arriving as a `string` should pass it through `cellValueAsString` from `@office-kit/xlsx/cell`.

  The remaining difference between the two readers, which is deliberate, is documented on `loadWorkbookStream`: the streaming reader reports a cell as empty for a `t="s"` index with no shared string behind it and for a `t="b"` value outside `xsd:boolean`, where `loadWorkbook` rejects the file.

### Patch Changes

- [#186](https://github.com/office-kit/xlsx/pull/186) [`73e2bf7`](https://github.com/office-kit/xlsx/commit/73e2bf78b45ea18805579c72424ba90a07734681) Thanks [@kibertoad](https://github.com/kibertoad)! - Fix an edit to one column dropping the widths of its neighbours. A loaded `<col min="1" max="16384" width="12"/>` is a single entry covering every column, and `setColumnWidth` / `hideColumn` / `groupColumns` deleted the whole run before writing the one column they were asked about. Loading a workbook, changing one column's width and saving lost the width of every other column the run covered. Such a run is now split around the columns being edited, and the rest of it keeps its fields.

  The bulk helpers (`hideColumns`, `unhideColumns`, `setColumnWidths`, `autofitColumns`, `groupColumns`, `ungroupColumns`, `collapseColumnGroup`, `expandColumnGroup`) pair the whole band against the existing runs in one pass instead of scanning the entry map once per column, so their cost grows with the band rather than with its square. `hideColumns(ws, 1, 8000)` drops from about 270 ms to about 1 ms, and 4000 widths through `setColumnWidths` from about 64 ms to about 1.5 ms.

  `unhideColumn` now rejects a column outside the sheet with an `OpenXmlSchemaError`, the way `hideColumn` already did, instead of returning silently.

- [#190](https://github.com/office-kit/xlsx/pull/190) [`5e6228c`](https://github.com/office-kit/xlsx/commit/5e6228c6ee0f7cfcfbce765e0dc22c1ecd950005) Thanks [@kibertoad](https://github.com/kibertoad)! - A non-finite column width or row height no longer reaches the worksheet part. Excel opens a part carrying `width="NaN"` without complaint and turns the column into `width="0" hidden="1"`, so `setColumnWidth(ws, 1, NaN)` produced a workbook whose column had silently disappeared; `ht="NaN"` fell back to the default row height the same way.

  - `setColumnWidth` and `setRowHeight` throw `OpenXmlSchemaError` for a size that is not a non-negative finite number.
  - Saving throws rather than writing `width="NaN"` / `ht="NaN"` when a non-finite size was put into `ws.columnDimensions` / `ws.rowDimensions` directly. A negative size is left alone, so a file that carries one still round-trips.
  - The streaming `setColumnWidth` on a write-only worksheet validated nothing. It now rejects the same sizes, plus a column index outside `[1, 16384]`, and reports them as `OpenXmlSchemaError` like the modelled setter.
  - `setColumnWidths` and `setRowHeights` skip a negative entry the way they already skipped a non-finite one, so a bad entry cannot abort the call part-way through.
  - `autofitColumn` and `autofitColumns` check `padding` / `min` / `max` before resizing anything, so a `NaN` there is reported against the option the caller passed.

  Excel's own ceilings (255 characters, 409 points) are still not enforced: Excel keeps a value past them as written rather than refusing it, so rejecting one would refuse a file that opens fine.

- [#184](https://github.com/office-kit/xlsx/pull/184) [`d6ac079`](https://github.com/office-kit/xlsx/commit/d6ac079281385f151339bbf2e9ca77e1fd4bfce2) Thanks [@kibertoad](https://github.com/kibertoad)! - Fix cell text that already looks like the `_xHHHH_` escape convention losing characters on save. The writer protects such a sequence by escaping the underscore that opens it, and it missed openers in two shapes: one whose closing underscore is shared with the next sequence (`_x0041_x0042_` came back as `_x0041B`), and one whose closer is a character the writer escapes in turn, such as a line break (`"SKU_x0041\nrest"` came back as `SKUAx000A_rest`). Text of this shape now round-trips through shared strings, rich-text runs and inline strings. A workbook written by an earlier version is unaffected: it still reads back the way Excel reads it.

  `loadWorkbook` now decodes each `<t>` of a shared string on its own, the way `loadWorkbookStream` already did. The two returned different text for an entry carrying more than one `<t>`, a shape the schema does not allow but both readers accept.

- [#187](https://github.com/office-kit/xlsx/pull/187) [`b398f01`](https://github.com/office-kit/xlsx/commit/b398f01a787e0fb08788a8ed46a4ed3a48ff6d35) Thanks [@kibertoad](https://github.com/kibertoad)! - Fix `setPrintTitles` producing an unreadable reference when the sheet name contains an apostrophe. It wrapped the name in quotes without doubling the apostrophes inside it, so a sheet called `Bob's Sheet` yielded `'Bob's Sheet'!$1:$1`, which Excel treats as a broken defined name and which `getDefinedNameTarget` rejected with a missing-delimiter error. Titles with apostrophes are accepted by `validateSheetTitle`, so this was reachable from supported input.

## 0.21.1

### Patch Changes

- [#182](https://github.com/office-kit/xlsx/pull/182) [`1717d9f`](https://github.com/office-kit/xlsx/commit/1717d9fd0f246c714b8d841d2cd8b8227994dd69) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: `setCellAtAddress` / `getCellAtAddress` say which argument is wrong

  Reaching for a `setCellAtAddress(wb, ws, 'A1', value)` signature that does not
  exist used to fail with `parseSheetRange: missing "!" delimiter in
"[object Object]"`, naming a helper the caller never called and a delimiter
  that was not the problem. Passing the Worksheet the other way round, as
  `getCellAtAddress(ws, 'Data!A1')`, escaped as a raw `TypeError: wb.sheets is
not iterable` rather than an `OpenXmlError`. Both functions now check both
  arguments and report which one is wrong, what they expected, what they
  received, and, when the value is an object, point at `getCellByCoord` /
  `setCellByCoord` for the case where the worksheet is already in hand.
  `parseSheetRange` names the type it was handed rather than stringifying it.

- [#164](https://github.com/office-kit/xlsx/pull/164) [`9ea6e25`](https://github.com/office-kit/xlsx/commit/9ea6e2589dc7bf1cdc5acb2f2daea7b17c44469a) Thanks [@kibertoad](https://github.com/kibertoad)! - Improve failed-load diagnostics with bounded hints for text/CSV, UTF-8 and UTF-16 byte-order marks, PDF and ZIP prefixes. Empty or short inputs report their length against the 22-byte ZIP trailer minimum. ZIP errors distinguish whether an end-of-central-directory signature was found without treating that signature as proof of a complete archive.

  Document the load error hierarchy, source I/O retry considerations and resource limits. Limit errors do not establish workbook validity, and callers should branch on error classes rather than message text.

## 0.21.0

### Minor Changes

- [#176](https://github.com/office-kit/xlsx/pull/176) [`0e222ee`](https://github.com/office-kit/xlsx/commit/0e222ee11516f5aecfa4f4ea2e89d41de9f93ded) Thanks [@kibertoad](https://github.com/kibertoad)! - Stop telling the owner of a legacy `.xls` to decrypt it. Any OLE compound file was
  reported as `Encrypted xlsx is not supported. Decrypt with msoffcrypto-tool first.`,
  and a BIFF `.xls` is an OLE compound file too, so passing one to `loadWorkbook`
  sent people looking for a password that was never set.

  `loadWorkbook`, `loadWorkbookStream` and `openZip` now look at the streams in the
  container's root storage: an `EncryptedPackage` stream keeps the decrypt advice,
  and a `Workbook` or `Book` stream gets an error saying the file is a legacy `.xls`
  and has to be converted to `.xlsx` first. A container that fits neither (another
  Office format, or a truncated file) gets a message naming both possibilities. A
  `.xls` from Excel 4.0 or earlier, which has no compound file around it, gets the
  convert advice too; it used to fail as an invalid zip.

  All of these throw the new `OpenXmlUnsupportedFormatError`, exported from
  `@office-kit/xlsx/utils`. Its `format` field is `'encrypted-xlsx'`, `'legacy-xls'`
  or `'compound-file'`, so an upload handler can ask for a password in one case and
  for a re-save in the other:

  ```ts
  try {
    await loadWorkbook(source);
  } catch (error) {
    if (
      error instanceof OpenXmlUnsupportedFormatError &&
      error.format === "legacy-xls"
    ) {
      // ask for an .xlsx, or hand the file to a BIFF reader
    }
    throw error;
  }
  ```

  The class extends `OpenXmlNotImplementedError`, so existing `catch` paths still
  see it. Branch on `format`, because the message wording can change. Code that
  already matches the message against `Encrypted xlsx` still matches for an
  encrypted file and no longer matches for the other two.

- [#163](https://github.com/office-kit/xlsx/pull/163) [`1032347`](https://github.com/office-kit/xlsx/commit/1032347772f499bbcd8b15e8779ba63838050af3) Thanks [@kibertoad](https://github.com/kibertoad)! - Load the cell shapes a current Excel writes. A `<c t="e">` carrying one of the
  nine error tokens Excel added since 2018 (`#SPILL!`, `#CALC!`, `#FIELD!`,
  `#BLOCKED!`, `#CONNECT!`, `#BUSY!`, `#UNKNOWN!`, `#PYTHON!`, `#EXTERNAL!`) threw
  `unknown error code`, and a `<c t="d">` holding an ISO 8601 date threw
  `unknown cell type t="d"`. One such cell anywhere in a workbook aborted the
  whole load, so a file with thousands of good rows failed over a single spilled
  formula.

  `ERROR_CODES` now lists all seventeen tokens, and a `t="e"` token outside that
  set is kept verbatim rather than dropped: `t="e"` is the file declaring the cell
  an error, Excel keeps adding tokens, and a load then save re-emits the token
  unchanged, on a formula cell's cached result as well as a plain one. A token is
  anything shaped like one (`#`, a letter, then upper-case ASCII, digits, `_` or
  `/`, optionally closed by `!` or `?`); a `t="e"` holding anything else is
  reported against the cell it sits in, on read and on save alike. A `t="e"` whose
  `<v>` is missing or blank is an empty cell, the way it is under `t="n"` and
  `t="b"`.

  ISO `t="d"` cells in Transitional producer output now read as a `Date`, or
  as `{ kind: 'duration', ms }` for time-only and day/time duration forms.
  Unqualified calendar dates use UTC; explicit date offsets are applied and
  validated within ±14:00. Time-only offsets are validated but retain the stated
  wall-clock time. Fractional seconds in dates and times are truncated to
  milliseconds. `24:00:00` represents one day. Invalid dates, incomplete durations
  and durations beyond the safe integer millisecond range fail during loading.
  Saving emits numeric serials under the workbook epoch. ISO formula caches also
  become numeric serials, preserving their value with either the 1900 or 1904 epoch.

  Strict packages keep the normalization contract introduced in 0.20.0: supported
  calendar dates become numeric serials, while time-only/duration cells and
  sub-millisecond dates remain unsupported. This does not widen that Strict scope.

  **This changes `ExcelErrorCode`** from a union of eight literals to
  `` `#${string}` ``. Code that passes the type around, or into `makeErrorValue`,
  is unaffected; an exhaustive `switch` over the eight literals in your own code
  no longer type-checks as exhaustive.

  **The nine new tokens also change what `bindValue` writes.** `bindValue` stores
  any string listed in `ERROR_CODES` as an error value, so
  `bindValue(cell, '#PYTHON!')` now saves `t="e"` where it used to save the
  literal text as a string. `makeErrorValue` accepts the nine as well. The
  explicit setters (`setCellValue`, `setCell`) are unaffected.

  `loadWorkbookStream` answers all of these the way `loadWorkbook` does for a
  cell holding a value. It previously read an unlisted error token as an empty
  cell and ran a `t` outside `ST_CellType` through `Number.parseFloat`, so the
  same file could load as empty cells in one reader and throw in the other. A
  formula cell still reads as its cached value there, since the streaming reader
  models no formulas.

## 0.20.0

### Minor Changes

- [#177](https://github.com/office-kit/xlsx/pull/177) [`265874f`](https://github.com/office-kit/xlsx/commit/265874ffadbef26ef368189c1709753bdbd38341) Thanks [@baseballyama](https://github.com/baseballyama)! - Read common ISO 29500 Strict XLSX files through `loadWorkbook` and `loadWorkbookStream`, including mixed-namespace packages, styles, shared strings, formulas, themes and supported charts. ISO date cells and cached dates become Excel serial numbers. Saving produces Transitional XLSX. Strict content that cannot be converted safely raises an explicit error; see the README for supported date ranges and conversion limits.

  Fix buffered ZIP compression of sparse binary parts, such as printer settings, so saving and reloading preserves their bytes.

## 0.19.0

### Minor Changes

- [#169](https://github.com/office-kit/xlsx/pull/169) [`42fff5c`](https://github.com/office-kit/xlsx/commit/42fff5ca709e4d12bb4ed9e5bcc04ca3c6059c46) Thanks [@kibertoad](https://github.com/kibertoad)! - Add `contentLimits` to `loadWorkbook` and `loadWorkbookStream`: a cap on the
  cells and rows a read will model. `decompressionLimits` bounds the bytes an
  archive inflates to, which is not the quantity that decides what a read costs.
  A 2 MB upload can inflate to a few hundred MB of `<sheetData>` while staying
  inside every byte default, and the model used to be built for every cell of it
  before the caller could look at anything.

  ```ts
  const wb = await loadWorkbook(source, {
    contentLimits: { maxCells: 1_000_000, maxRows: 100_000 },
  });
  ```

  Enforced inside the cell loop, so a workbook past the cap is refused in the
  time it takes to read the cells up to it. Exceeding either cap throws the new
  `OpenXmlContentLimitError`, exported from `@office-kit/xlsx/utils`, which names
  the cap and the cell or row that reached it. `ContentLimits` is exported from
  `@office-kit/xlsx/worksheet`.

  Unlimited by default, so nothing changes for a caller that does not ask. The
  counts cover one pass over the content: every worksheet of the workbook for
  `loadWorkbook`, and one row-iteration for `loadWorkbookStream`, which holds a
  row at a time and can be iterated again. A streaming pass counts the rows it
  walks rather than the ones it yields, so `iterRows({ minRow })` is bounded too:
  reaching `minRow` means indexing or reading everything before it.

  `SECURITY.md` carries the recommended ingestion profile.

## 0.18.0

### Minor Changes

- [#167](https://github.com/office-kit/xlsx/pull/167) [`4d23dcf`](https://github.com/office-kit/xlsx/commit/4d23dcf9664a0ace0ff0e2f2ee0b36e0d93bc67d) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: read a cell as the text Excel shows, and a date-formatted cell as a `Date`

  `getCellDisplayText(wb, cell)` from `@office-kit/xlsx/styles` puts a cell's
  value through the number format its style points at, so `0.5` under `0.0%`
  reads `50.0%`, `1234567.891` under `#,##0.00` reads `1,234,567.89`, and
  `1.1 + 2.2` under `General` reads `3.3` instead of `3.3000000000000003`. It
  covers the built-in format catalogue plus the common custom codes: digit
  placeholders, thousands grouping, percent, currency, scientific and
  engineering notation, fractions, the positive / negative / zero / text sections
  of a multi-section code, and date, time and elapsed-time codes. A code outside
  that set falls back to `cellValueAsString` rather than printing a guess; the
  docstring lists the boundary.

  `getCellDate(wb, cell)` reads a date-formatted cell as a `Date`. Excel stores a
  date as a plain day count, so the number format is the only evidence that
  `45365` means 2024-03-14; this resolves the format, checks that it names a
  calendar date rather than a time of day (`h:mm`) or an elapsed span
  (`[h]:mm:ss`), and converts under the workbook epoch.

  New guide at `docs/migrate-from-sheetjs.md`, and a recipe for reading a
  workbook somebody else produced.

- [#165](https://github.com/office-kit/xlsx/pull/165) [`e1130e5`](https://github.com/office-kit/xlsx/commit/e1130e5d9e633a56d5a6fc610f897cd5d23e9d0d) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: a workbook saved as "Strict Open XML Spreadsheet" is now named as unsupported instead of failing with a missing-relationship error

  Excel's Save As dialog offers that entry and it writes a file with the `.xlsx`
  extension, so a strict package reaches the readers looking like any other
  workbook. Every part inside it uses the ISO 29500 strict namespace family
  (`purl.oclc.org`) rather than the transitional one
  (`schemas.openxmlformats.org`), which the reader is built on, and the load
  failed with `OpenXmlSchemaError: loadWorkbook: root rels missing officeDocument relationship`.
  `loadWorkbook` and `loadWorkbookStream` now throw
  `OpenXmlNotImplementedError` naming the format and saying to re-save the file
  as "Excel Workbook (.xlsx)". Converter output that mixes the two families is
  caught per part, including the shape that used to load as a workbook with no
  sheets and no error.

  **Behavior change, flagged pre-1.0:** a strict package raises
  `OpenXmlNotImplementedError` where it previously raised `OpenXmlSchemaError`,
  and those two are siblings rather than one extending the other. Code that
  branches on `instanceof OpenXmlSchemaError` to turn a bad upload into a
  4xx stops catching strict files; catch `OpenXmlError`, or add an
  `OpenXmlNotImplementedError` arm.

  `loadWorkbook` also now requires `xl/workbook.xml` to declare the
  SpreadsheetML namespace on its root element, not just the local name
  `workbook`. A package that declared some other namespace previously loaded as
  a workbook with no sheets; it now throws `OpenXmlSchemaError`.

  Reading strict packages is still unimplemented. Writing is unchanged and stays
  transitional.

- [#162](https://github.com/office-kit/xlsx/pull/162) [`c7bb941`](https://github.com/office-kit/xlsx/commit/c7bb9416636dfc46b5a04380804f09bf6cb7a7ae) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: `getValueExtent`, so a sheet formatted past its data can be iterated without rows of `null`

  A cell that exists only to carry a style still counts towards the used range,
  which is the right answer for Excel and the `<dimension>` element but means a
  sheet with formatting on 200 rows and values in 4 iterates 200 rows, 196 of
  them entirely `null`. `getValueExtent` returns the bounding box of the cells
  holding a value (neither `null` nor `''`), and its shape is accepted directly
  by `iterRows` / `iterValues`:

  ```ts
  const box = getValueExtent(ws);
  if (box)
    for (const row of iterValues(ws, box)) {
      /* 4 rows */
    }
  ```

  **Breaking:** `getDataExtent` is renamed to `getCellExtent`, since "data
  extent" read like the new value extent while it counts every materialised
  cell. Behaviour is unchanged; update the import and the call.

  Also newly exported: `getSheetByIndex` from `@office-kit/xlsx/workbook`, which
  bounds-checks the index and returns `undefined` for a chartsheet tab, and
  `getCellExtentRef` from `@office-kit/xlsx/worksheet`, the plain `"A1:C5"` form
  `makeAutoFilter` and `makeTableDefinition` take for their `ref`.

### Patch Changes

- [#168](https://github.com/office-kit/xlsx/pull/168) [`15ed6c1`](https://github.com/office-kit/xlsx/commit/15ed6c1d19fc007e237b13db8c32f21108d883c6) Thanks [@kibertoad](https://github.com/kibertoad)! - `loadWorkbook` uses a namespace-aware SAX reader for worksheet cells,
  reducing the allocation cost of loading large sheets.

  `<sheetData>` used to be read from a node tree, so every `<c>` and every `<v>`
  became an object that existed only long enough to produce one cell. It is now
  walked with a synchronous SAX pass; the rest of the worksheet keeps the node
  tree it had.

  Malformed XML inside `<sheetData>` is refused as a result, which brings
  `loadWorkbook` into line with `loadWorkbookStream`. An unclosed `<row>`, a stray
  `</c>`, a `<sheetData>` that is never closed, an undefined entity reference such
  as `&nbsp;`, and the literal `]]>` in cell text used to be accepted, loading
  whatever cells the tolerant parse happened to recover. They now throw an
  `OpenXmlSchemaError`, as they already did under `loadWorkbookStream`. The rest
  of the part is still read leniently, so the same undefined entity reference
  outside `<sheetData>` keeps loading as the literal text it did before.

  An element inside a cell's `<v>` or `<f>` is refused too, naming the cell it sat
  in. It used to be dropped, leaving the element's text as the cell's value, which
  is the wrong-value outcome `loadWorkbook` prefers a failed load to.

  Well-formed parts, including those written with a namespace prefix and those
  carrying comments or CDATA sections inside `<sheetData>`, are unaffected.

## 0.17.0

### Minor Changes

- [#153](https://github.com/office-kit/xlsx/pull/153) [`784a14b`](https://github.com/office-kit/xlsx/commit/784a14ba0d39d3b04204e5c4a0de8551511d6954) Thanks [@kibertoad](https://github.com/kibertoad)! - Fix emoji and other astral-plane characters being written as `_xD83D__xDE00_`.
  Cell strings, rich-text runs, formula text and cached formula results all
  escaped the two halves of a surrogate pair separately, so Excel, LibreOffice
  and Google Sheets displayed the escape sequence instead of the character.
  Reading such a file back through this library hid the problem, because the
  unescape step rebuilt the character.

  U+FFFE and U+FFFF are now escaped too. XML 1.0 leaves both out of its `Char`
  production, so a cell carrying either one produced a part that strict parsers
  and Excel reject.

  Unpaired surrogates, which have no UTF-8 encoding, are still escaped. A file
  already written with the split form reads back correctly wherever the reader
  inverts the `_xHHHH_` convention, which covers cell text and rich-text runs.
  Formula text and a cached string result are handed back as written, so an emoji
  split there stays split.

  This changes the output of `escapeCellString` (exported from
  `@office-kit/xlsx/utils`) for the inputs above. Code that diffs writer output
  against a stored file containing `_xD83D_` will see it change.

- [#157](https://github.com/office-kit/xlsx/pull/157) [`6878a13`](https://github.com/office-kit/xlsx/commit/6878a13c614ebd0a9621c90d25c0c0ba37dd82bf) Thanks [@kibertoad](https://github.com/kibertoad)! - Read `<c t="b"><v>true</v></c>` as TRUE. Both loaders compared the value against
  `"1"`, so a workbook written with the long xsd:boolean spelling (legal, and what
  some non-Excel producers emit) had every TRUE cell come back as FALSE with
  nothing raised to say so. All four lexical forms now read correctly in cell
  values and in cached formula results, in `loadWorkbook` and
  `loadWorkbookStream` alike, and the padding a pretty-printer leaves around a
  value no longer changes how it reads. Boolean attributes across the worksheet,
  chart and style parts go through the same parser, so they accept the same
  spellings.

  Three input shapes are read differently than before:

  - `<v>true</v>` / `<v>false</v>` give TRUE / FALSE instead of both FALSE.
  - `<c t="b"/>` reads as an empty cell rather than FALSE, and saves as an untyped
    `<c/>`: with no value there is no boolean for `t="b"` to describe, and an
    empty cell is what Excel writes.
  - A value outside the lexical space (`<v>yes</v>`) makes `loadWorkbook` throw
    `OpenXmlSchemaError` naming the cell, instead of returning FALSE.
    `loadWorkbookStream` retains its existing leniency for invalid boolean values
    and reads it as an empty cell.

- [#154](https://github.com/office-kit/xlsx/pull/154) [`a49df8e`](https://github.com/office-kit/xlsx/commit/a49df8eb6d02b9465df436b4b32e537728b9497c) Thanks [@kibertoad](https://github.com/kibertoad)! - **Behaviour change:** formula text and cached formula results are written
  differently than in earlier versions.

  Cell formula text (`<f>`) and a `t="str"` cached result used to go through
  the cell-string escaper, which turns a literal `_x0041_` into
  `_x005F_x0041_`. Nothing decodes those nodes on read, so `CONCAT("_x0041_")`
  was already wrong in the first saved file and grew another `_x005F_` on every
  load-and-save cycle after that. They now take plain XML escaping and survive
  any number of cycles unchanged.

  These paths, plus `<formula>` / `<formula1>` / `<formula2>` on conditional
  formats and data validations, also receive consistent XML escaping:

  - A carriage return is written as `&#13;`, so it comes back as a CR instead of
    being normalised to a line feed.
  - A codepoint XML 1.0 cannot represent (a C0 control character other than tab /
    LF / CR, an unpaired surrogate, or U+FFFE / U+FFFF) now throws `OpenXmlSchemaError` naming the
    cell, rather than being encoded as an `_xHHHH_` sequence nothing reverses.
  - A cached error result keeps `t="e"` instead of being downgraded to `t="str"`,
    so `ISERROR` / `IFERROR` and error-keyed conditional formats still match it
    before Excel recalculates. To create one, pass `cachedValueType: 'error'`
    alongside a cached error token to the formula constructor. Plain cached
    strings, including `"#N/A"`, stay strings; loaded errors retain their type.
  - A cached result stored in the shared-strings table (`t="s"`, which non-Excel
    producers write) resolves to its text. It used to load as the raw sst index
    and save back as that number.

  Formulas in files written by earlier versions keep whatever `_x005F_` prefixes
  they accumulated, since a stored `_x005F_x0041_` is indistinguishable from one
  Excel wrote on purpose. They no longer grow.

- [#159](https://github.com/office-kit/xlsx/pull/159) [`ee4dea4`](https://github.com/office-kit/xlsx/commit/ee4dea4be9a7d38d10b409167d2757c2cf807472) Thanks [@kibertoad](https://github.com/kibertoad)! - Reject a corrupt numeric cell at load instead of at save. `<c t="n"><v>oops</v></c>`
  parsed to `NaN`, and an exponent past the double range to `Infinity`. Both were
  stored on the cell, so the load succeeded and the failure surfaced much later as
  `cannot serialise non-finite number` from the writer, naming a cell the caller
  never wrote.

  `loadWorkbook` and `loadWorkbookStream` both throw an `OpenXmlSchemaError` that
  names the sheet, the cell and the offending text. **This changes behavior**: a
  file that used to load, carrying `NaN` or `Infinity` on a cell, is now refused.
  That file was already unsaveable. Ordinary numbers, an empty or whitespace-only
  `<v>`, and a `<c/>` with no value are unaffected.

  `saveWorkbook` also refuses a non-finite cached formula value, which it used to
  write out as `<v>NaN</v>`, a part Excel cannot open.

### Patch Changes

- [#155](https://github.com/office-kit/xlsx/pull/155) [`0a9569e`](https://github.com/office-kit/xlsx/commit/0a9569ef2c385d4755f6eea7898b01da4c377464) Thanks [@kibertoad](https://github.com/kibertoad)! - Fix a hang when loading a corrupt archive. A zip entry that declared DEFLATE
  but carried no compressed bytes sent `loadWorkbookStream` into a busy loop that
  could not be cancelled, and a crafted file was enough to trigger it. Both read
  paths now reject that entry with an `OpenXmlIoError`; the buffered `read` path
  previously returned an empty part.

  `loadWorkbook` and `loadWorkbookStream` also reject an entry whose declared
  compressed size runs past the end of the archive, instead of reading whatever
  bytes were left. That case previously loaded, with binary parts such as
  `vbaProject.bin` or images silently truncated and written back out on save.

  Both rejections fail the whole load, so an archive carrying one corrupt part
  that earlier releases read past now throws.

- [#158](https://github.com/office-kit/xlsx/pull/158) [`edbe1a3`](https://github.com/office-kit/xlsx/commit/edbe1a3ccae2c15230174f4ed41932ed5b019a60) Thanks [@kibertoad](https://github.com/kibertoad)! - Accept worksheets whose `<row>` elements omit the optional `r` attribute, which
  ECMA-376 allows. `loadWorkbook` rejected such a file with "missing required @r",
  and `loadWorkbookStream` numbered every affected row 0, filtered it out for
  sitting below the first row, and reported an empty sheet with no error at all.

  Both readers now place such a row where its first located cell says, or, with no
  cell to go by, on the row after the highest one read so far. A streaming band
  query (`minRow` / `maxRow`) covers those rows: a sheet that omits `r` cannot be
  seeked into by row number, so band queries stream it instead of jumping to a
  byte offset.

  `<row r="…">` values that are not a row number in `[1, 1048576]` now throw an
  `OpenXmlSchemaError` from both readers; `loadWorkbookStream` used to drop such a
  row silently, and `loadWorkbook` used to accept a value past the last row.

  A located cell can appear after unlocated cells in the same row. Both readers
  assign all of them to the derived row before applying a row band. Unlocated
  column numbering also stays independent of column filters. Row attributes
  continue to accept the optional plus sign allowed by `xsd:unsignedInt`.

- [#156](https://github.com/office-kit/xlsx/pull/156) [`1717840`](https://github.com/office-kit/xlsx/commit/1717840f246e5e49bfc69c8939c72b9a66634a21) Thanks [@kibertoad](https://github.com/kibertoad)! - Resolve `sharedStrings` and `styles` through workbook relationships in both
  loaders, and the theme through workbook relationships in `loadWorkbook`.
  `loadWorkbookStream` looked only at
  `xl/sharedStrings.xml` and `xl/styles.xml`, so a workbook that keeps either
  part elsewhere (legal, and what some producers emit) streamed back `null` for
  every shared-string cell and resolved every style against an empty pool, with
  no error to signal it. `loadWorkbook` did consult the rels, but only after the
  conventional path, so an unrelated `xl/sharedStrings.xml` left in the package
  shadowed the part the rels name.

  A relationship that resolves to nothing is now a malformed package rather than
  an absent part: both loaders throw an `OpenXmlSchemaError` when a declared
  shared-string or style relationship targets a missing part or carries
  `TargetMode="External"`. `loadWorkbook` also applies this check to the theme.
  Percent-encoded targets
  (`Target="shared%20strings.xml"` for the entry `xl/shared strings.xml`) resolve
  to the entry they name instead of reading as missing. Exact ZIP entry names
  take precedence; decoding is a fallback for workbook-level optional parts,
  so existing percent-encoded entry names continue to load.

  `loadWorkbookStream` also rejects the malformed packages `loadWorkbook`
  rejects, rather than quietly returning less than the file declares:

  - a sheet whose `r:id` has no matching relationship, which used to be dropped
    from `sheetNames`
  - a duplicate sheet name, where the last part won and the first became
    unreachable
  - a workbook that declares sheets with no `xl/_rels/workbook.xml.rels`, which
    used to open with an empty sheet list

  It reads the workbook rels whatever the sheet count now, as `loadWorkbook`
  does, so a package with no sheets and an unparseable rels part fails to open
  instead of opening empty.

## 0.16.0

### Minor Changes

- [#151](https://github.com/office-kit/xlsx/pull/151) [`3eb0ae8`](https://github.com/office-kit/xlsx/commit/3eb0ae8ae280f23398522b62ec5feaaf972bf8e4) Thanks [@baseballyama](https://github.com/baseballyama)! - Bound write-only shared-string retention for exports with many distinct plain
  or rich-text values. The writer now retains at most 100,000 shared strings
  within an 8 MiB string/XML payload budget, writes new values inline after the
  budget is exhausted, and streams the final shared-string table in chunks.

  Compatibility note: public APIs and cell values are unchanged, but write-only
  ZIP bytes and shared-string IDs may change, and consumers inspecting raw XML
  must support both shared and inline strings. Normal model-based saves are
  unaffected. Streaming reads now decode OOXML text escapes in inline strings,
  including rich-text runs.

## 0.15.0

### Minor Changes

- [#146](https://github.com/office-kit/xlsx/pull/146) [`9f947ed`](https://github.com/office-kit/xlsx/commit/9f947ed90d4951ed315629ade81a6f9cfc6b88c8) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: setHyperlinks and setComments, for sheets that carry one per row

  `setHyperlink` and `setComment` each scan the sheet's list to find the ref they
  replace, so putting a link or a note on every row costs time quadratic in the
  number of rows: 16 000 hyperlinks one at a time takes about 380 ms, and 16 000
  comments about 270 ms.

  The new `setHyperlinks(ws, entries)` and `setComments(ws, entries)` take the
  whole batch and resolve it against one index, built and dropped inside the call.
  The same 16 000 hyperlinks take about 7 ms and the comments about 3 ms. Each
  batch leaves the sheet exactly as the matching run of single calls would, down
  to the order entries end up in.

  The single-entry functions are unchanged, and no index outlives a call, so
  `ws.hyperlinks` and `ws.legacyComments` stay ordinary arrays that can be read
  and edited directly.

### Patch Changes

- [#146](https://github.com/office-kit/xlsx/pull/146) [`9f947ed`](https://github.com/office-kit/xlsx/commit/9f947ed90d4951ed315629ade81a6f9cfc6b88c8) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: XML containing literal `<!DOCTYPE` or `<!ENTITY` in comments, processing instructions, or CDATA no longer fails to load

  The declaration check now respects XML lexical context and stops at the root
  start tag, even within a chunk. Valid content loads consistently from strings,
  bytes, and streams regardless of chunk boundaries. Actual DTD and entity
  declarations remain forbidden.

## 0.14.0

### Minor Changes

- [#147](https://github.com/office-kit/xlsx/pull/147) [`5074ac5`](https://github.com/office-kit/xlsx/commit/5074ac582024ee339e83a44c5bbf7f0594c9c3c2) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: reading an entry twice no longer counts it twice against the decompression budget

  `readStream()` followed by `read()` on the same archive entry charged its payload
  to `maxTotalUncompressedBytes` twice, so a legitimate workbook could be rejected
  as a decompression bomb. Each entry is now charged the largest amount any single
  inflate of it produced, so reading one again costs nothing however the reads
  overlap. The per-entry size and ratio caps are unchanged, and an archive whose
  distinct entries genuinely exceed the total is still rejected.

  An entry rejected for exceeding the archive total remains rejected on repeated
  sync or streaming reads, including archives with understated directory sizes.

  perf!: loading a workbook no longer holds every part it has read

  Inflated entries were cached for the lifetime of the archive, which put the whole
  uncompressed package in memory. The cache now takes entries of 64 KB or less, 4 MB
  of them in total, and drops the least recently used first, which still covers the
  `.rels` parts a load re-reads. Loading a 10-sheet, 8.3 MB workbook holds about
  21 MB of inflated bytes instead of about 65 MB.

  `openZip().read(path)` returns a fresh array on every call as part of this. It
  previously handed back the same array once an entry had been read, so mutating one
  read's result changed what later reads of that path returned. Code that relied on
  that aliasing, or on two reads yielding the identical object, has to keep its own
  reference now.

  Repeated row-band queries retain their worksheet bytes and row index without
  re-inflating the part. Closing the workbook releases these caches and prevents
  subsequent band queries from using stale bytes.

- [#145](https://github.com/office-kit/xlsx/pull/145) [`45d6ad1`](https://github.com/office-kit/xlsx/commit/45d6ad1e03fd775e133a8ca6e4e1ac06b0e1ee7e) Thanks [@kibertoad](https://github.com/kibertoad)! - perf: saveWorkbook no longer holds whole worksheets in memory

  Worksheets are serialised straight into their ZIP entry instead of being built
  as a string, encoded, and held until every sheet is done. Saving a single
  500k-cell sheet now completes under an 88 MB heap cap where it previously needed
  192 MB; an eight-sheet, 2M-cell workbook needs 320 MB instead of 384 MB.

  **Saved bytes change.** `xl/_rels/workbook.xml.rels` is now written after the
  worksheet parts rather than before them, because its contents depend on whether
  serialising the sheets produced any shared strings. Code that reads the package
  through `loadWorkbook`, a zip library, or Excel is unaffected, since OPC resolves
  parts by name and archive position carries no meaning. Byte-for-byte consumers
  are: if you pinned `mtime` for reproducible output (added in 0.13.0) and store
  golden files or content hashes of saved workbooks, every one of them changes
  with this release and has to be regenerated.

- [#144](https://github.com/office-kit/xlsx/pull/144) [`ec45506`](https://github.com/office-kit/xlsx/commit/ec455065629df01aa84efd830c3f2b19657d4747) Thanks [@kibertoad](https://github.com/kibertoad)! - perf: streamed sheet reads no longer buffer a whole chunk's parse events

  Walking a worksheet queued every SAX event a single parser write produced
  before yielding the first row, so peak heap tracked whatever the parser was
  handed rather than staying flat. How much that was depended on the shape of
  the input: a materialised 40 MB sheet body went in whole, a streamed one at
  the zip reader's inflate granularity of roughly 450 KB. Both are now decoded
  and fed in 64 KB slices, whatever the producer hands over, and the event queue
  drains between writes.

  On a 200k-row, 5-column sheet, peak heap for `iterRows({ minRow: 2 })` drops
  from about 1240 MB to about 70 MB, and for a full-sheet walk from about
  200 MB to about 60 MB.

  Three changes in behavior come with it:

  - `iterRows({ minRow })` above row 1 no longer fails on sheets written by
    Excel. The band was replayed inside a rebuilt `<sheetData>` envelope that
    declared only the default namespace, so the `x14ac:dyDescent` Excel puts on
    nearly every `<row>` raised an unbound-prefix error. The replay now carries
    the worksheet's and sheetData's own namespace declarations.
  - Malformed XML throws `OpenXmlSchemaError` with the parser's own error as
    `cause`, instead of surfacing the raw `saxes` `Error`.
  - Streamed input is scanned for DTD and entity declarations across the whole
    document instead of only its first 256 characters. A `<!DOCTYPE` or
    `<!ENTITY` token further into the payload, inside a comment or a CDATA
    section for instance, is now rejected where it previously parsed.

### Patch Changes

- [#145](https://github.com/office-kit/xlsx/pull/145) [`45d6ad1`](https://github.com/office-kit/xlsx/commit/45d6ad1e03fd775e133a8ca6e4e1ac06b0e1ee7e) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: a failed `saveWorkbook` to a file path no longer leaves the partial file behind

  `toFile` deletes the half-written file when a save fails, but the delete raced
  the write stream's own file-handle close and lost on Windows, so a truncated
  `.xlsx` stayed at the destination. The cleanup now waits for the handle to
  close, and `saveWorkbook` (and the write-only `finalize()`) wait for the cleanup
  before rejecting, so the path is clear by the time the error reaches the caller.

## 0.13.0

### Minor Changes

- [#137](https://github.com/office-kit/xlsx/pull/137) [`6d29a1a`](https://github.com/office-kit/xlsx/commit/6d29a1a9cdc0ae921899cb982c67c76745a704b1) Thanks [@kibertoad](https://github.com/kibertoad)! - feat!: `SaveOptions.mtime` for byte-identical output, and `compressionLevel` is now wired through

  ZIP has no "no timestamp" encoding, so fflate stamped the wall clock into every
  entry's local header and central-directory record. Two saves of the same workbook
  therefore differed in bytes, which ruled out golden-file tests and
  content-addressed caching for anything this library writes.

  `saveWorkbook` / `workbookToBytes` now accept `mtime?: Date`, applied to every
  entry. `createWriteOnlyWorkbook` takes the same option. With `mtime` pinned and the
  core properties set from the caller's own data rather than the clock, identical
  input produces identical bytes.

  The stamp records the date's UTC wall time, so the archive is the same on every
  machine. ZIP's DOS date field carries no timezone, and fflate reads a `Date`
  through local-time getters, which would have made the bytes depend on the writer's
  `TZ`: a golden file committed from a laptop would not match the one CI renders
  from the same input. A date whose year falls outside 1980-2099, the range supported by
  the ZIP backend, is rejected with an `OpenXmlIoError` before anything is written
  rather than part-way through the first entry. Resolution is two seconds, per the
  format.

  `SaveOptions.compressionLevel` was declared but documented as "Reserved" and never
  read; it now reaches fflate's deflate stream on both the buffered and the streaming
  writer, and is typed `0 | 1 | ... | 9` rather than `number`. Two things change for
  callers who already set it: the type narrows, so `{ compressionLevel: someNumber }`
  no longer typechecks, and the value is now honoured, so output that silently came
  back at fflate's default level 6 changes in size and in bytes. A level outside
  `0..9` throws instead of falling back to fflate's default, which is what the old
  "Reserved" option effectively did. `CompressionLevel` is exported from
  `@office-kit/xlsx/zip`, alongside `ZipWriterOptions`.

  UTC timestamps remain identical across daylight-saving transitions, including
  local times that do not exist in the writer’s timezone.

## 0.12.0

### Minor Changes

- [#139](https://github.com/office-kit/xlsx/pull/139) [`9b3c46c`](https://github.com/office-kit/xlsx/commit/9b3c46cb654369b340deec6682f91a53840fc6e1) Thanks [@kibertoad](https://github.com/kibertoad)! - feat!: `ensureCell` for get-or-create, and `setCell`'s `value` is now mandatory

  `setCell(ws, row, col)` read like "reach the cell at (row, col)" and wrote `null`. A
  styling pass that walked already-populated rows therefore erased the values and
  formulas it touched, and nothing in the signature or the docstring said so. The
  cheatsheet and the formula recipe both taught the no-value form as the way to reach a
  cell, so the trap was the documented path.

  `value` is now required on `setCell` and `setCellByCoord`, which turns the mistake
  into a compile error rather than a wrong file. `ensureCell(ws, row, col)` returns the
  cell at a coordinate and allocates a blank one only when it does not exist, leaving
  an existing value untouched; `ensureCellByCoord(ws, 'B5')` is the A1-addressed form.
  That pattern already existed inside `applyToRange`, `setRangeStyle`,
  `setRangeWrapText`, `setRangeAlignment` and `setRangeBorderBox`; those now call
  `ensureCell` instead of open-coding it.

  Migration is mechanical, and the compiler points at every site:

  - `setCell(ws, r, c)` becomes `ensureCell(ws, r, c)`, and `setCellByCoord(ws, 'B5')`
    becomes `ensureCellByCoord(ws, 'B5')`
  - emptying a cell stays available and is now explicit. `null` is a `CellValue`,
    so `setCell(ws, r, c, null)` clears the value and leaves the cell in the sheet
    with its fill, border and number format, the way Excel's Delete key does.
    `deleteCell` drops the cell outright and `clearRange` does the same across a
    rectangle.

  `mergeCells` drops the cells underneath a merge, and reaching one of those
  coordinates with `ensureCell` allocates it again, so the written `<sheetData>` carries
  a blank `<c>` under the merge. Address the top-left coordinate when the merged block
  is what you mean.

  Also removed: `setCellFormula`, `setCellArrayFormula` and `setCellRichText` in
  `src/worksheet/worksheet.ts`. They were dropped from the public subpaths in an earlier
  "one way per task" trim and have been unreachable since. `ensureCell` plus
  `setFormula` / `setArrayFormula` covers the two formula wrappers. Rich text is
  `setCell(ws, r, c, { kind: 'rich-text', runs: makeRichText(runs) })`: `makeRichText`
  builds the runs and the `kind` wrapper is spelled out at the call site, where
  `makeErrorValue` / `makeDurationValue` hand back a `CellValue` outright.

- [#136](https://github.com/office-kit/xlsx/pull/136) [`ef50829`](https://github.com/office-kit/xlsx/commit/ef50829e8d21a379d1fb8cc062d718349c74a6b0) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: formula text starting with `=` produced a workbook Excel calls damaged

  OOXML stores formula text without the leading `=` (ECMA-376 §18.3.1.40), but no
  setter stripped it. `setFormula(cell, '=SUM(A1:A3)')` emitted
  `<f>=SUM(A1:A3)</f>`, which Excel reports as an unreadable-content error on open.
  The natural spelling was the broken one, and nothing in the types or the docs said
  so.

  Formula text is now normalised (leading `=`, plus the whitespace around it) both
  where it enters the model and where it is serialised, so a hand-built
  `FormulaValue` passed straight to `setCell` cannot produce a damaged file either.
  The other elements that carry OOXML formula text get the same treatment:
  `<formula1>` / `<formula2>` on a data validation, `<formula>` on a
  conditional-formatting rule, and a defined name's value.

  Two behaviour changes to watch for on upgrade:

  - Loading a workbook whose `<f>` carried a leading `=` (including any file this
    library wrote before this release) now gives `getFormulaText(cell)` as
    `'SUM(A1:A3)'` where it returned `'=SUM(A1:A3)'`, and re-saving writes the
    normalised text.
  - `makeDataValidation`, `makeCfRule`, `addDefinedName` and the builders over them
    (`addListValidation`, `addCustomValidation`, `addFormulaRule`, …) store the
    normalised text, so reading `dv.formula1` back returns it without the `=`.

  `makeFormula` and `makeArrayFormula` now throw `OpenXmlSchemaError` when the text
  normalises to nothing (`''` or `'='`). That case used to emit an empty `<f/>`,
  which Excel rejects as well, and loading a file that already contains one now
  throws rather than carrying a formula cell with no expression.

- [#136](https://github.com/office-kit/xlsx/pull/136) [`ef50829`](https://github.com/office-kit/xlsx/commit/ef50829e8d21a379d1fb8cc062d718349c74a6b0) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: formula value constructors, and the `<calcPr>` setters are now exported

  Placing a formula took two steps: reach or create a cell, then mutate it with
  `setFormula`. `makeFormula(text, { cachedValue })` returns the `CellValue`, so
  `setCell(ws, row, col, makeFormula('SUM(B5:I5)'), styleId)` is the whole write.
  `makeArrayFormula`, `makeSharedFormula` and `makeDataTableFormula` do the same
  for the other `<f>` kinds, and `setFormula` / `setArrayFormula` /
  `setSharedFormula` / `setDataTableFormula` stay as the form that applies the same
  value to a cell you already hold.

  Five helpers over the workbook's `<calcPr>` existed but none of them was
  reachable. `setCalcMode`, `setIterativeCalc`, `setCalcOnSave`, `setFullCalcOnLoad`
  and `setFullPrecision` are now exported from `@office-kit/xlsx/workbook`.

  `setFullCalcOnLoad(wb, true)` asks a calculating app to recompute the workbook on
  open instead of trusting the cached values in the file: reach for it when you
  wrote formulas this library cannot evaluate for you, or when the values you did
  cache may be stale. It does nothing for viewers that never calculate (Quick Look,
  Outlook and SharePoint previews, most thumbnailers), which show a `cachedValue`
  or an empty cell, so keep supplying one wherever the producer can compute it.

- [#141](https://github.com/office-kit/xlsx/pull/141) [`d26cd23`](https://github.com/office-kit/xlsx/commit/d26cd23d231cbf2e1523f77d52ea553debadc2c7) Thanks [@kibertoad](https://github.com/kibertoad)! - feat!: numeric coordinates wherever an A1 string was required, and one way to freeze panes

  Every range-taking helper insisted on an A1 string, so code that tracks rows and
  columns as integers had to format `"A4:H20"` for the callee to parse straight back
  into the numbers it started with. These now take `string | { minRow, minCol, maxRow,
maxCol }`, a union named `RangeRef` in `@office-kit/xlsx/utils`:

  - `@office-kit/xlsx/styles`: `setRangeStyle`, `setRangeFont`, `setRangeBackgroundColor`,
    `setRangeNumberFormat`, `setRangeAlignment`, `setRangeWrapText`, `setRangeProtection`,
    `setRangeBorderBox`, `formatAsHeader`, `clearRangeStyle`
  - `@office-kit/xlsx/worksheet`: `setRangeValues`, `getRangeValues`, `applyToRange`,
    `clearRange`, `getCellsInRange`, `replaceInRange`, `getRangeAddress`, `copyRange`,
    `moveRange`, `mergeCells`, `unmergeCells`

  `writeRange` takes a `{ row, col }` anchor alongside the A1 form. Bounds are validated
  against the sheet grid and inverted bounds are normalised, so `{ minRow: 5, maxRow: 1 }`
  covers the same cells as `"A5:A1"` instead of iterating nothing, and a fractional or
  off-grid bound throws before any cell is touched. `mergeCells` stores a normalised copy,
  so mutating a bounds object after the call no longer rewrites a merge that is already on
  the sheet.

  `setSelectedRange` keeps its string parameter, because an `sqref` can hold several
  ranges, and the `*Str` helpers (`shiftRangeStr`, `rangeAreaStr`, `expandRangeStr` and
  friends) stay string-in / string-out by definition.

  This widens one parameter rather than adding a second function, so each capability still
  has a single canonical helper that reads either spelling, the way `setFreezePanes` now
  reads either.

  **Breaking:** `setRangeValues` clips to the range it was given. Values past the bottom or
  right edge of `range` are dropped instead of written outside it, which is what
  `copyRange` already does against a smaller target, and it makes `getRangeValues` a true
  inverse. `setRangeValues(ws, 'A1', rows)` used to lay down a whole block from a one-cell
  range; `writeRange(ws, 'A1', rows)` is that behaviour, and it returns the bounding box it
  wrote.

  Formula text had the same string-concatenation problem. `tupleToCoordinate` and
  `boundariesToRangeString` gained `absoluteCol` / `absoluteRow`, so `$B$5` and
  `$A$4:$H$20` come out of the helpers.

  **Breaking:** `freezePanes(ws, rows, cols)` is removed. `setFreezePanes` now accepts
  `'B2' | { rows, cols } | undefined`, which covers both spellings through one function.
  The numeric form is also strictly more capable: `freezePanes` required both counts to be
  at least 1, so "freeze two rows and no columns" could not be expressed. Replace
  `freezePanes(ws, 1, 1)` with `setFreezePanes(ws, { rows: 1, cols: 1 })`.

- [#140](https://github.com/office-kit/xlsx/pull/140) [`3af5f73`](https://github.com/office-kit/xlsx/commit/3af5f735172c8cafaadc3ab42d473e9de5af24a9) Thanks [@kibertoad](https://github.com/kibertoad)! - feat: `registerCellStyle` and `patchCellFont`, so styling a report is not a second pass

  Two gaps made formatting a generated sheet cost far more calls than it should.

  `setCell` already accepted a `styleId` and the stylesheet already deduped xf records,
  but there was no way to obtain a `styleId` from a style spec without first having a
  cell to hang it on. `registerCellStyle(wb, spec)` returns one:

  ```ts
  const INT = registerCellStyle(wb, { numberFormat: "#,##0", border: THIN });
  setCell(ws, row, col, value, INT);
  ```

  The id names a complete style rather than a patch over the target cell: an axis
  missing from `spec` renders as the workbook default even where the target cell had
  something there. `setCellStyle` and `setRangeStyle` remain the patch-an-existing-cell
  paths, so reach for those when the cells already carry formatting you want to keep.

  `appendRow` and `appendRows` take matching `{ styleIds }`, positionally aligned with
  the values and reused for every row of an `appendRows` call:

  ```ts
  appendRows(ws, rows, { styleIds: [TEXT, INT, INT] });
  ```

  A column with a style id is written even when its value is empty, so a
  bordered-but-blank input column survives the append. Ids past a row's last value
  therefore add styled blank cells and widen the sheet; trim the array per row
  (`styleIds: columnStyles.slice(0, values.length)`) when the input is ragged.

  Saving now throws `OpenXmlSchemaError` when a cell's `styleId` names no entry in its
  workbook's `cellXfs` pool, naming the sheet and cell. Excel drops such a sheet behind
  the repair dialog, and an id reused across two workbooks is the easy way to get there.

  `patchCellFont(wb, cell, patch)` merges a partial font over the cell's current one.
  `setCellFont(wb, c, makeFont({ bold: true }))` is a legal call that registers a font
  with no `<name>` and no `<sz>`, after which Excel, LibreOffice and Sheets each
  substitute a different default and nothing warns. A field set to `undefined` is
  removed rather than kept, so `setBold`, `setItalic`, `setStrikethrough`,
  `setUnderline`, `setFontSize`, `setFontName` and `setFontColor` are all now this
  function with one field filled in, rather than seven hand-rolled merges.

- [#138](https://github.com/office-kit/xlsx/pull/138) [`502d305`](https://github.com/office-kit/xlsx/commit/502d3050f077c0d5107b742ebb23ddb564bfa27d) Thanks [@kibertoad](https://github.com/kibertoad)! - feat!: `addTable` / `addExcelTable` now reject a table that disagrees with the sheet under it

  A table whose `columns` count did not match the width of its `ref`, whose `ref` could not contain its
  header and totals rows, whose column names were empty or duplicated, or whose header
  cells did not hold the column names it declared, produced a workbook Excel treats as
  damaged. Excel "repairs" it by dropping the table, so the mistake surfaced as missing
  filters and a broken structured reference in the delivered file, a long way from the call
  that caused it.

  All of those now throw `OpenXmlSchemaError` at the call, naming the table and the offending
  header cell. A header cell has to hold text (a string, rich text, or a formula caching a
  string), since that is what Excel keeps in `tableColumn/@name`: write a numeric or date
  header as a string. Write the header row before adding the table, or pass
  `headerRowCount: 0` for a genuinely header-less table. Header-only tables with no
  data rows remain valid. Header and totals row counts must be unsigned 32-bit integers.

  `loadWorkbook` and `saveWorkbook` are unchanged: a mismatched table read from an input file
  still loads, and still saves, so read-modify-write of someone else's file keeps working.

  This can newly throw for code that previously appeared to work. Those are exactly the files
  Excel was already repairing.

## 0.11.1

### Patch Changes

- [#132](https://github.com/office-kit/xlsx/pull/132) [`6244117`](https://github.com/office-kit/xlsx/commit/6244117e0c142c3c65ab1be80624e3f6be070dd6) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `loadWorkbook` returned numeric character references such as `&#20219;` as literal text instead of decoding them ([#131](https://github.com/office-kit/xlsx/issues/131)). Decimal and hexadecimal references are now decoded in text and attributes, including the inline and shared strings openpyxl writes. A reference to a character XML does not allow (for example `&#0;`) now fails the load with `OpenXmlSchemaError` instead of being kept as literal text.

- [#133](https://github.com/office-kit/xlsx/pull/133) [`dcbc31a`](https://github.com/office-kit/xlsx/commit/dcbc31a5f7a9408301c4726617eab43cadf3e340) Thanks [@kibertoad](https://github.com/kibertoad)! - fix: types were silently lost on `moduleResolution: node16` / `nodenext`

  Relative imports inside the shipped `.d.ts` files had no file extension
  (`from './load'`), which Node's ESM rules reject. Consumers on
  `moduleResolution: node16` or `nodenext` got TS2834 inside `node_modules`,
  where the usual `skipLibCheck: true` discarded it, so every symbol imported
  from `@office-kit/xlsx/*` degraded to an error type: no autocomplete, and no
  type errors reported against the library's API.

  The declarations now carry `.js` extensions, so all of `node16`, `nodenext` and
  `bundler` resolve the full type graph with `skipLibCheck: false`. No runtime
  behaviour, export name or type signature changed.

  `moduleResolution: node10` remains unsupported, since the subpaths are declared
  only through `exports`.

## 0.11.0

### Minor Changes

- [#129](https://github.com/office-kit/xlsx/pull/129) [`7c2e3f9`](https://github.com/office-kit/xlsx/commit/7c2e3f98cad33a00fb2b7c7b4fe891affbcbbdd5) Thanks [@matt-felicity](https://github.com/matt-felicity)! - Expose the workbook `date1904` flag from `loadWorkbookStream` so streamed Excel date serials can be converted with the correct epoch.

## 0.10.0

### Minor Changes

- [#124](https://github.com/office-kit/xlsx/pull/124) [`3a8db65`](https://github.com/office-kit/xlsx/commit/3a8db654fb9b218d68c6ab9683e9d95b13a11995) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: an invalid hyperlink target is now rejected instead of producing a file Excel refuses ([#117](https://github.com/office-kit/xlsx/issues/117))

  `setHyperlink` accepted any string as `target` and the writer emitted it
  verbatim into the worksheet rels, so `{ target: 'https:// www.example.com' }`
  saved without complaint and Excel then reported "We found a problem with some
  content in …" and dropped content on repair. One bad row poisoned an entire
  export.

  The rels `Target` attribute is `xsd:anyURI`. Authoring a hyperlink now throws
  an `OpenXmlSchemaError` when the target is empty, contains whitespace or a
  control character, or has a non-ASCII host (percent-encoding does not rescue
  that one — the host has to be punycode). The check runs in `makeHyperlink`, so
  `setHyperlink`, `addUrlHyperlink` and `addMailtoHyperlink` are all covered.

  Reading is deliberately unaffected: a workbook whose rels already carry a
  broken target still loads, so it can be inspected and repaired.

  **Behaviour change:** `makeHyperlink`, `setHyperlink`, `addUrlHyperlink` and
  `addMailtoHyperlink` now throw on a target they previously accepted. That is
  the point of the change — the alternative was a workbook Excel refuses — but
  it can surface at a call site that used to succeed.

- [#122](https://github.com/office-kit/xlsx/pull/122) [`3bd3940`](https://github.com/office-kit/xlsx/commit/3bd39400e5731178ffd739a6da9bcd37ba76714e) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: rich text was flattened to plain text on save ([#114](https://github.com/office-kit/xlsx/issues/114))

  A shared string built from `<r>` runs came back as a single plain `<t>`: the
  loader collapsed rich-text `<si>` entries into their concatenated text before
  the worksheet reader saw them, so a cell with a bold first half round-tripped
  uniformly unformatted. Inline strings (`<c t="inlineStr"><is>`) lost their runs
  the same way on read.

  Rich-text `<si>` and `<is>` bodies now go through one CT_Rst parser and become
  `{ kind: 'rich-text' }` cell values, so per-run fonts survive. Cells holding
  rich text are written into `xl/sharedStrings.xml` as `<si><r>…</r></si>` —
  where Excel itself stores them — instead of being inlined per cell, so a
  formatted string repeated across cells costs one entry rather than one copy
  each. `<r>` runs with no `<rPr>` stay separate runs, since that is how Excel
  writes the unformatted half of a rich string.

  **Behaviour change:** a cell whose shared string is rich text now reads back
  as `{ kind: 'rich-text', runs }` where it used to read back as the concatenated
  plain string, and rich-text cells serialise into `xl/sharedStrings.xml` rather
  than as `t="inlineStr"`. Code that assumed `getCell(...).value` was a string
  for those cells needs to handle the union.

### Patch Changes

- [#125](https://github.com/office-kit/xlsx/pull/125) [`c5d706f`](https://github.com/office-kit/xlsx/commit/c5d706fd81275b1c14fa0997dcc3bd4ec6f93e41) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: drawing shapes were rewritten as chart graphicFrames with an empty r:id ([#110](https://github.com/office-kit/xlsx/issues/110))

  An anchor holding anything the model doesn't cover — a shape, a group, a
  connector — was written back as a chart `<xdr:graphicFrame>` carrying
  `<c:chart r:id=""/>`, so a rectangle came back as "Chart 1" with a dangling
  reference, its geometry gone and no drawing rels part written at all. Anchors
  sitting inside Excel's `<mc:AlternateContent>` wrapper were dropped outright,
  leaving an empty `<xdr:wsDr/>`. Together those are what still broke worksheets
  carrying form controls after [#105](https://github.com/office-kit/xlsx/issues/105): the worksheet side was fixed, but the shapes
  that draw the controls live in `drawing1.xml`.

  Unmodeled drawing content is now kept as the verbatim source XML and written
  back untouched — the whole anchor element, so `editAs` and the
  `<xdr:clientData fLocksWithSheet="0">` flags form controls rely on survive too
  — and `<mc:AlternateContent>` wrappers keep their place in document order,
  which is z-order. Relationships those nodes reference keep their original ids
  and their target parts, and the writer allocates ids for modeled charts and
  pictures around them.

- [#121](https://github.com/office-kit/xlsx/pull/121) [`2f7e6c4`](https://github.com/office-kit/xlsx/commit/2f7e6c4e2c3a9bb8051d74d83187513331fa1b58) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: an empty cached formula value and its `t="str"` were dropped on save ([#115](https://github.com/office-kit/xlsx/issues/115))

  `<c r="A1" t="str"><f>[1]Extern!$A$1</f><v/></c>` came back as
  `<c r="A1"><f>[1]Extern!$A$1</f></c>`: the reader collapsed an empty `<v/>`
  and an absent `<v>` into the same "no cached value" state, so the writer had
  nothing left to emit the type from.

  It matters for formulas that reference another workbook — Excel cannot
  recalculate those without opening the other file, so the cached value is the
  only thing it has to display. An empty `<v/>` is now read as a cached empty
  string and written back with its `t="str"`; a genuinely absent `<v>` still
  means "no cached value", and an empty `<v/>` on a numeric cell still carries
  no number.

- [#123](https://github.com/office-kit/xlsx/pull/123) [`b3dd9c0`](https://github.com/office-kit/xlsx/commit/b3dd9c0650d7399d07b919444cf4e30290753e94) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: cells without a value were dropped on save, leaving defined names dangling ([#111](https://github.com/office-kit/xlsx/issues/111))

  `<c r="B1"/>` and `<c r="C1" s="0"/>` disappeared from the saved sheet: the
  writer skipped any cell whose value was `null` unless it also carried a
  non-default style. Dropping a genuinely unreferenced empty cell is harmless,
  but an empty cell can still be the target of a `definedName`, a form control's
  `fmlaLink`, or a drawing or comment anchor — and those were left pointing at
  nothing.

  A valueless cell now always emits. `deleteCell` — not `setCell(…, null)` — is
  how a caller says the cell is gone; cells that were never in the model are
  still not written.

- [#119](https://github.com/office-kit/xlsx/pull/119) [`48b0d4d`](https://github.com/office-kit/xlsx/commit/48b0d4d7b91d90954b21488edeed97867fe36a23) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: styles.xml lost dxfs, tableStyles, colors and extLst on save ([#113](https://github.com/office-kit/xlsx/issues/113))

  Everything after `<cellStyles>` in `xl/styles.xml` was dropped when a loaded
  workbook was saved again. `<dxfs>` was only written when the pool held
  entries, and `<tableStyles>`, `<colors>` and `<extLst>` — where Excel keeps
  custom table styles, the MRU colour palette and the x14/x15 slicer and
  timeline styles — were never read in the first place. Every workbook Excel
  writes carries at least `<dxfs>` and `<tableStyles>`, so this hit essentially
  any real file.

  `Stylesheet` now carries the unmodeled tail (`stylesXmlTail`) verbatim and the
  writer re-emits it after `<dxfs>`, where `CT_Stylesheet` (ECMA-376 §18.8.39)
  puts it. `<dxfs count="0"/>` is now always written, matching Excel — a
  conditional-formatting rule's `dxfId` is an index into that list.

- [#118](https://github.com/office-kit/xlsx/pull/118) [`c97258e`](https://github.com/office-kit/xlsx/commit/c97258e8aef0eea93ebd11877663f26cdd4408d1) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: workbook.xml was written out of CT_Workbook order ([#112](https://github.com/office-kit/xlsx/issues/112))

  `CT_Workbook` (ECMA-376 §18.2.27) is an `xsd:sequence`, so the children of
  `<workbook>` have a normative order. Saving a workbook wrote `<definedNames>`
  straight after `<sheets>` — ahead of `<functionGroups>` and
  `<externalReferences>` — and `<pivotCaches>` ahead of `<calcPr>`. A workbook
  carrying both an external reference and a defined name therefore came back as
  a package Excel refuses to open.

  `workbook.xml` is now emitted in schema order: `functionGroups`,
  `externalReferences`, `definedNames`, `calcPr`, `oleSize`,
  `customWorkbookViews`, `pivotCaches`, `smartTagPr`, `smartTagTypes`,
  `fileRecoveryPr`, then any unmodeled tail (`webPublishing`,
  `webPublishObjects`, `extLst`) that was carried over from the loaded file.

- [#126](https://github.com/office-kit/xlsx/pull/126) [`21c4a26`](https://github.com/office-kit/xlsx/commit/21c4a260c6be6ea82378742b25967ed449f13249) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: workbook.xml lost mc:Ignorable and its namespace declarations on save ([#116](https://github.com/office-kit/xlsx/issues/116))

  Saving a workbook whose `xl/workbook.xml` carries the markup-compatibility
  block Excel writes into essentially every file stripped `mc:Ignorable` and the
  namespace declarations it names off the root, renamed the child prefixes
  (`x15ac:` → a generated `ns0:`, `xr:` → `x16:`), dropped the `xr2:uid` on
  `<workbookView>`, and moved `<workbookPr>` behind the `mc:AlternateContent`
  block. Excel reported the result as corrupt. This is the workbook-level sibling
  of [#105](https://github.com/office-kit/xlsx/issues/105), which fixed the same rewrite on the worksheet.

  The root's namespace declarations and `mc:Ignorable` are now carried through
  verbatim, and every captured child is written with the prefixes the root
  declares — `mc:Ignorable` names them by prefix, so the two have to agree.
  `<workbookView>` keeps namespaced attributes it doesn't model (`xr2:uid`),
  and the unmodeled head is emitted after `<workbookPr>`, where Excel puts it.

## 0.9.2

### Patch Changes

- [#108](https://github.com/office-kit/xlsx/pull/108) [`b28e960`](https://github.com/office-kit/xlsx/commit/b28e960474d56ac28abcc0bb86ea68d6d1140c49) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: round-tripping a sheet with form controls produced a package Excel refused ([#105](https://github.com/office-kit/xlsx/issues/105))

  Loading a worksheet that carries a form control (`<legacyDrawing>` + the
  x14-gated `<controls>` block Excel 2010+ writes) and saving it again wrote a
  file Excel reported as corrupt:

  - `<legacyDrawing r:id>` and its `vmlDrawing` relationship were dropped on
    sheets without comments — only the comment VML was ever re-linked — leaving
    the control's VML shape orphaned;
  - Excel's `<mc:AlternateContent><mc:Choice Requires="x14">` wrapper around
    `<controls>` / `<oleObjects>` was passed through as an opaque node, landing
    before `<drawing>` (out of `CT_Worksheet` order) with the `x14` prefix
    undeclared.

  `Worksheet` now exposes `legacyDrawingRId` next to `legacyDrawingHFRId`; any
  VML that is not a comment overlay keeps its relationship and part across a
  round-trip, and the `Requires="x14"` wrapper is read into the typed
  `controls` / `oleObjects` model and written back in schema order with
  `xmlns:x14` declared on the worksheet root.

## 0.9.1

### Patch Changes

- [#106](https://github.com/office-kit/xlsx/pull/106) [`994935e`](https://github.com/office-kit/xlsx/commit/994935ee6c6b736fe608b035a4e771103d524029) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: round-tripping a sheet with a header/footer picture (`<legacyDrawingHF>`) produced a file Excel refused to open ([#104](https://github.com/office-kit/xlsx/issues/104))

  `loadWorkbook` → `saveWorkbook` re-emitted `<legacyDrawingHF r:id="…"/>` but dropped the `vmlDrawing` relationship it points at, the VML part's own `.rels`, and the image behind it, and the surviving `.vml` part had no content type. Parts referenced by relationships the writer re-emits verbatim are now carried over together with their own relationships (transitively), and `<Default>` content types from the source manifest are preserved for such parts.

## 0.9.0

### Minor Changes

- [#100](https://github.com/office-kit/xlsx/pull/100) [`c74f9d0`](https://github.com/office-kit/xlsx/commit/c74f9d057f766a14c6dc26b41e57682d611e17ca) Thanks [@baseballyama](https://github.com/baseballyama)! - Renamed the package from `xlsx-kit` to `@office-kit/xlsx`. The old `xlsx-kit`
  package on npm is deprecated and will receive no further releases — install
  `@office-kit/xlsx` and update every subpath import (`xlsx-kit/io` →
  `@office-kit/xlsx/io`, and likewise for `/streaming`, `/workbook`, `/worksheet`,
  `/cell`, `/styles`, `/chart`, `/drawing`, `/node`, and the low-level `/xml`,
  `/zip`, `/packaging`, `/schema` escape hatches). No runtime behaviour changed.

### Patch Changes

- [#102](https://github.com/office-kit/xlsx/pull/102) [`9b1feba`](https://github.com/office-kit/xlsx/commit/9b1febad6bb7a1f6d0279e0bb9fceea2eaa2a36b) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: `loadWorkbook` rejected borders with `style="none"` ([#99](https://github.com/office-kit/xlsx/issues/99))

  Files written by OnlyOffice (and any producer that emits the explicit no-border
  value) set border sides to `style="none"`, which is the first value of
  ECMA-376's `ST_BorderStyle` enumeration. Loading such a file failed with
  `expected one of [thin, medium, ...]; got "none"`. `none` is now accepted and
  round-trips faithfully; it draws no stroke in HTML/SVG preview.

- [#101](https://github.com/office-kit/xlsx/pull/101) [`06dbfd8`](https://github.com/office-kit/xlsx/commit/06dbfd868e30eb6056114f696c8fbe8932b93ceb) Thanks [@michaelcradock76-spec](https://github.com/michaelcradock76-spec)! - Preserve the `_xlfn.` future-function prefix on read so dynamic-array formulas
  survive a load → save round-trip. The reader stripped `_xlfn.` / `_xlfn._xlws.`
  into the model, and the writer emits formula text verbatim, so a loaded
  `_xlfn.SCAN(...)` was written back as bare `SCAN(...)` — an unknown name that
  Excel renders as `#NAME?`. Formula text is now kept verbatim (matching openpyxl),
  fixing every future function (SCAN, BYCOL, LAMBDA, XLOOKUP, FILTER, SEQUENCE,
  LET, ANCHORARRAY, …).

## 0.8.0

### Minor Changes

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - **Breaking**: `Chartsheet.properties.tabColor` replaces `tabColorRgb`.

  Worksheets already expose `SheetProperties.tabColor` as a full `Color` (rgb / indexed / theme / auto / tint). Chartsheets carried a stringly-typed `tabColorRgb` instead, which forced callers to special-case the two sheet kinds and silently dropped every non-RGB colour attribute Excel produces.

  The new field is a `Color` object so both sheet kinds share one tab-colour model. Migration:

  ```ts
  // Before
  cs.properties = { tabColorRgb: "FF8800" };

  // After
  cs.properties = { tabColor: { rgb: "FF8800" } };
  ```

  Reads recover the additional `indexed` / `theme` / `auto` / `tint` attributes that the old shape discarded.

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: release streaming sinks when serialization fails, and bound the streaming write-only buffer against CJK payloads.

  When `saveWorkbook` or `createWriteOnlyWorkbook().finalize()` threw partway through serialization, the underlying sink stayed open — `toFile` would leave a half-written `.xlsx` on disk that callers could mistake for a successful save. `BufferedSinkWriter` now exposes an optional `abort(cause?)` hook; the ZIP writer + workbook writers call it from a surrounding `catch` so streaming destinations (`toFile` / `toWritable`) are released and the partial file is best-effort removed. The write-only workbook also exposes its own `abort(cause?)` for callers driving it from a custom pipeline.

  The streaming write-only worksheet's pending-byte counter and the XML stream writer's flush threshold now use an accurate UTF-8 length (`utf8ByteLength`) instead of `string.length`. The previous accounting undercounted CJK text by ~3×, letting the in-flight buffer grow well past the configured flush threshold; Japanese / Chinese workloads now flush at the documented ~64 KB ceiling.

  API:

  - `BufferedSinkWriter.abort(cause?)` is optional. Custom sinks don't need to implement it, but doing so lets `saveWorkbook` clean up streaming destinations on failure.
  - `WriteOnlyWorkbook.abort(cause?)` is the matching escape hatch on the write-only API.
  - `XlsxSink.toBytes` is now required at the type level. It was already required in practice — the writer threw at runtime when it was missing — and built-in sinks (`toBuffer` / `toBlob` / `toArrayBuffer` / `toFile` / `toWritable`) already implement it.

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: tighten three worksheet / cell mutation paths that previously produced silently-bad workbooks.

  - `copyRange` / `moveRange` no longer carry `hyperlinkId` / `commentId` across worksheets. Those fields are indexes into the source sheet's `hyperlinks` / `legacyComments` arrays and would point at unrelated records (or out of bounds) on the destination. Same-sheet copy / move still preserves them.

  - `setSheetState` refuses to hide the last visible sheet. Excel rejects workbooks with every sheet hidden ("Excel cannot use the object linking and embedding features…"); raising at mutation time keeps the workbook recoverable instead of producing a save Excel will reject.

  - `makeTextRun` throws `OpenXmlSchemaError` instead of `TypeError` so every public error path uses the documented `OpenXmlError` subclass hierarchy.

### Patch Changes

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - chore(ci): tighten the CI gate and surface CLAUDE.md hard rules in the linter.

  - The test matrix now runs on macOS and Windows alongside Ubuntu. Path-separator and TextDecoder differences that ubuntu-only CI would silently miss are now exercised on every PR. Each OS installs `libxml2-utils` / `libxml2` so the ECMA-376 conformance gate never silently degrades to "no schema validation ran".

  - A dedicated `perf` job runs `pnpm test:perf` with `PERF_GATE=1`, promoting the throughput / heap thresholds in `tests/perf/` from informational to fatal. CI runners are noisier than the M1 baseline the gates target — if a specific Node minor turns flaky, retune the thresholds in `vitest.perf.config.ts` rather than reverting this gate.

  - `typescript/no-explicit-any` is `error` in `src/` and `off` in `tests/` (where `as any` is a legitimate way to exercise error paths). The remaining intentional `any` in `src/schema/core.ts` is annotated with `// oxlint-disable-next-line typescript/no-explicit-any` and an explanation comment.

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - refactor: route every XML writer through one canonical `escapeXmlAttr` / `escapeXmlText` pair in `src/utils/escape.ts`.

  Before, twelve files each carried their own near-identical escape regex — `src/io/save.ts` deliberately skipped `>` while the rest escaped it, and three of them also escaped `\r` / `\n` / `\t` via numeric character references. The discrepancies were quiet correctness bugs (attribute values containing `]]>` rendered differently across writers) and a maintenance hazard.

  The unified helpers escape `&`, `<`, `>`, and `"`; whitespace bytes stay literal because our parser (`fast-xml-parser`) does not decode numeric character references and would otherwise break the round-trip.

  No user-visible behaviour change beyond consistent attribute escaping across every writer.

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - perf: drop quadratic / linear-scan patterns on four read/write hot paths.

  - The `loadWorkbook` resolver indexes each sheet's rels file once via the new `indexRelsById` helper instead of running a fresh `Array.find(r => r.id === relId)` per table / comments / drawing / chart / picture cross-reference. Worksheets with many drawings or pivot tables load in O(refs) instead of O(refs × rels).

  - `containsCommentMarker` in the VML drawing classifier replaces a byte-by-byte JS loop with a single latin1 `String.indexOf` — multi-megabyte legacy VML drawings load noticeably faster.

  - The streaming `iterParse` queue uses a head pointer instead of `Array#shift()`. A single SAX batch with hundreds of events (typical for a wide `<row>`) is now O(N) instead of O(N²); a stale dead-code branch in the prologue gate is gone too.

  - `serializeHyperlinks` allocates rIds via a `Set` index instead of nested `Array.some()` calls. Worksheets with hundreds of hyperlinks (dashboards / link-heavy index sheets) finish save in O(N) rather than O(N²).

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - refactor: collapse `describeWorkbook` into a single pass, harden `getRowValues`, and document `normalizePath`'s `..` handling.

  `describeWorkbook` used to walk every cell three times — once for `getWorkbookStats`, once for `getWorkbookCellsByKind`, and once again for the per-sheet counts. The new implementation fuses all three into one pass and shares the value-kind classifier with `countCellsByKind` via the newly exported `classifyCellValue` (so the two never drift on edge cases like `Date` vs `duration`).

  `getRowValues` no longer derives `maxCol` via `Math.max(...rowMap.keys())`. The spread is limited by V8's argument-count cap (~125 k), which `getRowValues` would silently blow past on a dense row near MAX_COL — the call now uses a linear scan to derive the max.

  `normalizePath` picks up an explanatory comment for the `..`-when-`out`-is-empty case, so the next reader doesn't have to second-guess whether path-traversal is possible (it isn't — the archive lookup catches escape attempts naturally).

- [#78](https://github.com/office-kit/xlsx/pull/78) [`2a46931`](https://github.com/office-kit/xlsx/commit/2a469317466508c8f18fd6f8181f70bacf42b051) Thanks [@baseballyama](https://github.com/baseballyama)! - fix: harden the ZIP64 read path against decompression bombs.

  Previously, archives whose End-of-Central-Directory carried ZIP64 sentinel values fell back to `fflate.unzipSync`, which inflates every entry up front. A crafted ZIP64-shaped xlsx could exhaust memory before the per-entry / archive-total caps ran. The random-access reader now parses ZIP64 EOCD + the Zip64 Extended Information extra field directly, so the existing decompression-bomb guards apply to ZIP64 archives the same way they apply to ZIP32.

  `loadWorkbook(decompressionLimits)` defaults are unchanged; only the underlying enforcement path is stricter.

## 0.7.1

### Patch Changes

- [#76](https://github.com/office-kit/xlsx/pull/76) [`e646e1c`](https://github.com/office-kit/xlsx/commit/e646e1c7217ce07a1d6357b5327f006002d86c21) Thanks [@baseballyama](https://github.com/baseballyama)! - `addAutoFilterColumn`, `makeHyperlink`, and `setPrintTitles` now throw
  `OpenXmlSchemaError` instead of the generic `Error` when their preconditions
  are violated. Existing catch blocks that check `err instanceof OpenXmlError`
  now match these errors uniformly with the rest of the library.

## 0.7.0

### Minor Changes

- [#74](https://github.com/office-kit/xlsx/pull/74) [`fb57bae`](https://github.com/office-kit/xlsx/commit/fb57baef237b13c3873a541ff6662ef6040d84bb) Thanks [@baseballyama](https://github.com/baseballyama)! - Harden the reader against decompression-bomb attacks and tighten release
  hygiene ahead of `1.0`:

  - `loadWorkbook` / `loadWorkbookStream` now apply a `decompressionLimits`
    guard by default (per-entry size cap, total archive cap, compression-ratio
    cap). The new `OpenXmlDecompressionBombError` (a subclass of
    `OpenXmlIoError`) is thrown when an archive trips the limit. Pass
    `decompressionLimits: false` to disable, or supply a partial override to
    tighten or loosen specific bounds.
  - `saveWorkbook` / `workbookToBytes` now validate sheet titles against
    Excel's rules (1–31 chars, forbidden `: \ / ? * [ ]`, no leading/trailing
    apostrophe, reserved `History`, case-insensitive uniqueness) at save time,
    catching invalid names that were introduced by direct mutation of
    `ws.title` after `addWorksheet`.
  - `size-limit` now tracks the minified parse size (no brotli, no gzip) of
    `@office-kit/xlsx/streaming` and `@office-kit/xlsx/io` in addition to the existing
    min+brotli budgets, so transitive bundle growth (e.g. the stylesheet
    writer chunk) is caught at PR time.
  - New `SECURITY.md` documents the supported versions, the private security
    advisory reporting process, and `decompressionLimits` recommendations for
    consumers.
  - New `CONTRIBUTING.md`, GitHub Issue / PR templates, a
    `template-compliance` workflow, and a project-specific `CLAUDE.md` for
    contributors and AI agents working in the repository.
  - `docs/migrate-from-openpyxl.md` realigned to the 0.6.x API surface
    (`iterRows`, `setCellByCoord`, `addWorksheet` returning an empty workbook,
    ZIP64 entry-count support, the current passthrough part list).

## 0.6.0

### Minor Changes

- [#71](https://github.com/office-kit/xlsx/pull/71) [`551901c`](https://github.com/office-kit/xlsx/commit/551901cbbd22952e8b26d5421e9371df08721130) Thanks [@baseballyama](https://github.com/baseballyama)! - Re-export DML colour, fill, and text-body primitives from `@office-kit/xlsx/drawing`. Chart styling reaches `<a:srgbClr>` / `<a:solidFill>` / `<a:bodyPr>…<a:p>…<a:r>` through `ShapeProperties.fill`, `Series.spPr`, `Axis.txPr`, etc., but the building blocks (`DmlColor`, `DmlColorWithMods`, `Fill`, `TextBody`, `TextParagraph`, `RunProperties`, …) and their constructors (`makeColor`, `makeSrgbColor`, `makeSchemeColor`, `makeSolidFill`, `makeTextBody`, `makeParagraph`, `makeRun`, `makeRunProperties`, …) previously had no public home. They now ship as part of `@office-kit/xlsx/drawing` alongside `makeShapeProperties`. Closes [#55](https://github.com/office-kit/xlsx/issues/55), closes [#56](https://github.com/office-kit/xlsx/issues/56).

- [#72](https://github.com/office-kit/xlsx/pull/72) [`80a06bf`](https://github.com/office-kit/xlsx/commit/80a06bff737d8034ed0e5de89686c0a3f6d953d3) Thanks [@baseballyama](https://github.com/baseballyama)! - `AxisShared.majorGridlines` and `AxisShared.minorGridlines` now accept `boolean | Gridlines` instead of just `boolean`. The `Gridlines` shape carries a `ShapeProperties`, so `<c:majorGridlines><c:spPr><a:ln>…</a:ln></c:spPr></c:majorGridlines>` can be emitted to colour / dash / weight the gridline (e.g. corporate-style light grey `D9D9D9`). The plain `true` form keeps emitting `<c:majorGridlines/>` so all existing call sites stay unchanged. Round-trip through `parseChartXml` is preserved for both forms. Closes [#57](https://github.com/office-kit/xlsx/issues/57).

### Patch Changes

- [#69](https://github.com/office-kit/xlsx/pull/69) [`2317545`](https://github.com/office-kit/xlsx/commit/2317545ae784c772bc65f088a0c0fb9063904c35) Thanks [@baseballyama](https://github.com/baseballyama)! - Rename the chart-internal `NumberFormat` interface to `ChartNumberFormat` and re-export it from `@office-kit/xlsx/chart`. The interface was already part of the public surface through `AxisShared.numFmt` and `DataLabelList.numFmt`, but the type itself was not exported — callers building axis / data-label options had to write the literal inline. The new name also disambiguates from the cell-stylesheet `NumberFormat` exported from `@office-kit/xlsx/styles`, which is a different shape (`{ numFmtId, formatCode }`). Closes [#58](https://github.com/office-kit/xlsx/issues/58).

- [#68](https://github.com/office-kit/xlsx/pull/68) [`060f436`](https://github.com/office-kit/xlsx/commit/060f436b46e79cd6d3ecf9613ce3a04278bb641c) Thanks [@baseballyama](https://github.com/baseballyama)! - Harden DrawingML `Fill` serializer against two natural mis-uses. (1) Passing a colour without `mods` (e.g. `{ base: { kind: 'srgb', value: 'FF0000' } }` instead of `{ base, mods: [] }`) no longer crashes the chart serializer with `Cannot read properties of undefined (reading 'map')`; the missing modifier list is now treated as empty. (2) Passing a `Fill` with an unknown `kind` (e.g. `'solid'` instead of `'solidFill'`) used to silently emit an empty `<c:spPr></c:spPr>` and lose the caller's styling intent; the serializer now throws `OpenXmlSchemaError` so the mistake surfaces immediately.

- [#73](https://github.com/office-kit/xlsx/pull/73) [`f376354`](https://github.com/office-kit/xlsx/commit/f376354bf305db80a615a2a5ba9597bd276e167a) Thanks [@baseballyama](https://github.com/baseballyama)! - Document the small set of openpyxl → @office-kit/xlsx defaults that differ, in particular that `createWorkbook()` returns an empty workbook with no sheets (unlike `openpyxl.Workbook()` which creates a default `'Sheet'`). Direct ports of openpyxl code that include a `wb.remove(wb.active)` call after `Workbook()` were translating that into a no-op `removeSheet(wb, 'Sheet')` — the new README "Migrating from openpyxl" subsection calls this out alongside the `setCell` and `makeBorder` / `makeSide` equivalents. Closes [#62](https://github.com/office-kit/xlsx/issues/62).

## 0.5.0

### Minor Changes

- [#66](https://github.com/office-kit/xlsx/pull/66) [`afecdc3`](https://github.com/office-kit/xlsx/commit/afecdc3b0b822f4d3ab3ecd16458c7a76a847f3e) Thanks [@baseballyama](https://github.com/baseballyama)! - Remove the silently-ignored `readOnly` / `keepLinks` / `keepVba` / `dataOnly` / `richText` placeholders from `LoadOptions`. They were declared on the public surface but the loader (`src/io/load.ts`) accepted them via `_opts` and dropped them on the floor, so production callers expecting `dataOnly: true` to suppress formulas — or `readOnly: true` to enable a special path — got the default behaviour instead. `LoadOptions` is now an empty type until the underlying behaviour ships; future toggles will land here once they actually do something. The `loadWorkbook(source, opts)` signature is unchanged.

### Patch Changes

- [#64](https://github.com/office-kit/xlsx/pull/64) [`b613607`](https://github.com/office-kit/xlsx/commit/b61360774e4f3b1423985ee5cf924093a991e32d) Thanks [@baseballyama](https://github.com/baseballyama)! - Treat sheet names as case-insensitive for uniqueness, matching Excel. Previously `addWorksheet(wb, 'Data')` followed by `addWorksheet(wb, 'data')` succeeded locally but produced a workbook Excel and LibreOffice refuse to open. `addWorksheet`, `addChartsheet`, `duplicateSheet`, `renameSheet`, and `pickUniqueSheetTitle` now compare titles case-insensitively. A case-only rename of the same sheet (`renameSheet(wb, 'Data', 'data')`) is allowed.

- [#51](https://github.com/office-kit/xlsx/pull/51) [`1cf8d0c`](https://github.com/office-kit/xlsx/commit/1cf8d0cc1f896366608c5d60aa40b4efc682bed9) Thanks [@baseballyama](https://github.com/baseballyama)! - Tighten the streaming I/O surface so the README's "fixed-memory" claims hold up
  in practice.

  - `toFile().toBytes().finish()` no longer re-reads the just-written file. The
    previous code called `fs.readFile(path)` from `finish()` and returned the
    full archive bytes, defeating the chunk-streamed write — a 10M-row workbook
    ended its save by reloading the entire output into memory. `finish()` now
    resolves with an empty `Uint8Array` once the underlying write stream has
    flushed; callers that need the bytes should `fs.readFile()` the path
    themselves.
  - `toFile` and `toWritable` honour write-stream backpressure: when `write()`
    returns `false`, subsequent chunks chain off a `drain` event before
    proceeding, so peak memory tracks the writable's `highWaterMark` rather
    than the producer's pace.
  - `workbookToBytes` no longer depends on `Buffer`. Browser bundles that omit
    the Node `Buffer` polyfill previously broke at `toBuffer().result()`
    because the in-memory sink ended its result with `Buffer.from(...)`. The
    helper now uses a `Uint8Array`-only sink; a regression test
    (`tests/phase-1/io/browser.test.ts`) saves a workbook with `globalThis.Buffer`
    shadowed to `undefined`.
  - The streaming read path inflates worksheet entries chunk-by-chunk. A new
    `ZipArchive.readStream(path)` returns a `ReadableStream<Uint8Array>` that
    drives fflate's `Inflate` incrementally, and `loadWorkbookStream`'s
    whole-sheet `iterRows()` feeds the SAX parser directly off that stream so
    the inflated worksheet body is never fully resident. Band queries
    (`minRow > 1`) still materialise the inflated sheet to build the row-offset
    index — that trade-off is unchanged.
  - Documentation: the `XlsxSink` / `BufferedSinkWriter` JSDoc no longer
    describes `toBytes()` as the "buffered mode" — that name was historical;
    the underlying object can either accumulate (buffered sinks) or forward
    chunks as they arrive (streaming sinks). The README also clarifies that
    the streaming reader still loads the compressed archive up front (ZIP
    needs random access to the central directory) — the win is that the
    inflated worksheet payload is never fully resident.

- [#63](https://github.com/office-kit/xlsx/pull/63) [`fa73fc5`](https://github.com/office-kit/xlsx/commit/fa73fc5a7e4c03a69eecc36acfb3a3f6482e525d) Thanks [@baseballyama](https://github.com/baseballyama)! - Tighten sheet-title validation on the streaming write path. The `createWriteOnlyWorkbook` `addWorksheet` call now applies the same rules as the buffered `addWorksheet` (no `: \ / ? * [ ]`, no leading / trailing apostrophe, not the reserved name `History`) and rejects duplicate titles case-insensitively so the streaming path can't produce a workbook Excel refuses to open.

## 0.4.0

### Minor Changes

- [`f9f273d`](https://github.com/office-kit/xlsx/commit/f9f273d390b034ac58a9d545b12ef650fa9a583a) Thanks [@baseballyama](https://github.com/baseballyama)! - Expose the full ECMA-376 axis attribute surface on `CategoryAxis` and
  `ValueAxis`. Previously the serializer emitted fixed defaults for several
  elements; these are now driven by typed fields, unblocking horizontal-bar
  reversal (`scaling.orientation: 'maxMin'`), 100 %-stacked axis caps
  (`scaling.max`), value-axis crossing rules, custom tick formatting, axis
  titles, and more.

  Newly exposed shared fields: `scaling` (`orientation`/`min`/`max`/`logBase`),
  `crosses`, `crossesAt`, `numFmt`, `majorTickMark`, `minorTickMark`,
  `tickLblPos`, `title`, `minorGridlines`. `ValueAxis` gains `crossBetween`,
  `majorUnit`, `minorUnit`. `CategoryAxis` gains `auto`, `lblAlgn`,
  `lblOffset`, `noMultiLvlLbl`. All previously-emitted defaults remain the
  output when fields are unset, so existing files are unchanged.

  New type exports: `AxisCrossBetween`, `AxisCrosses`, `AxisOrientation`,
  `AxisScaling`, `CategoryLabelAlignment`, `TickLabelPosition`, `TickMark`.

  Closes [#46](https://github.com/office-kit/xlsx/issues/46).

- [`2e5e460`](https://github.com/office-kit/xlsx/commit/2e5e4606f098ba9822bc4aaef76db324b51eeea9) Thanks [@baseballyama](https://github.com/baseballyama)! - Expose `overlap?: number` on `BarChart` (and `makeBarChart`). The serializer
  now emits `<c:overlap val="N"/>` (range -100..100) inside `<c:barChart>` when
  set, unblocking flush stacking (`overlap: 100`) and negative-space clustered
  bars. When unset, the serializer continues to emit the prior default of
  `<c:overlap val="100"/>` for `stacked` / `percentStacked` grouping so existing
  output is unchanged.

  Closes [#45](https://github.com/office-kit/xlsx/issues/45).

- [`19e8368`](https://github.com/office-kit/xlsx/commit/19e8368582c70ad89e0d6ec0265e8a7cb756ded1) Thanks [@baseballyama](https://github.com/baseballyama)! - Expose `style?: number` on `ChartSpace` (and `makeChartSpace`). The serializer
  emits `<c:style val="N"/>` (range 1..48) between `<c:roundedCorners>` and
  `<c:chart>`, selecting one of Excel's built-in "Chart Styles" gallery presets
  — the same single attribute openpyxl writes via `chart.style = N`.

  Closes [#48](https://github.com/office-kit/xlsx/issues/48).

- [`1541291`](https://github.com/office-kit/xlsx/commit/154129136198a2f22beef0a9796f2a2ba16fcaac) Thanks [@baseballyama](https://github.com/baseballyama)! - Add `DateAxis` and `SeriesAxis` types and `dateAx?` / `serAx?` slots on
  `PlotArea`. `DateAxis` carries `auto`, `lblOffset`, `baseTimeUnit`,
  `majorUnit`, `majorTimeUnit`, `minorUnit`, `minorTimeUnit` on top of the
  shared axis surface — unblocking time-series charts (`<c:dateAx>`).
  `SeriesAxis` adds `tickLblSkip` and `tickMarkSkip`, used by surface charts
  (`<c:serAx>`). The serializer emits both inside `<c:plotArea>` between the
  inferred cat/val axes and `<c:spPr>`; the parser round-trips them.

  New type exports: `DateAxis`, `SeriesAxis`, `TimeUnit`.

- [`0708aa8`](https://github.com/office-kit/xlsx/commit/0708aa81106db5f4276d1d214fc5714e25996fb3) Thanks [@baseballyama](https://github.com/baseballyama)! - Add `Layout` / `ManualLayout` types and expose `layout?: Layout` on
  `ChartTitle`, `PlotArea`, and `Legend`. The serializer emits
  `<c:layout><c:manualLayout>` with `layoutTarget`, `xMode` / `yMode` /
  `wMode` / `hMode`, and `x` / `y` / `w` / `h` when set, falling back to the
  existing empty `<c:layout/>` placeholder when unset — so output is unchanged
  for charts that don't configure manual layout. Parser round-trips both
  forms.

  New type exports: `Layout`, `LayoutMode`, `LayoutTarget`, `ManualLayout`.

- [`0989eec`](https://github.com/office-kit/xlsx/commit/0989eec45f879d05a7707da8402fd734f4a3208b) Thanks [@baseballyama](https://github.com/baseballyama)! - Expose per-point `dPt?: DataPoint[]` on `BarSeries` (used by bar / line /
  area / pie / doughnut / radar / stock / surface), `ScatterSeries`, and
  `BubbleSeries`, with the new `DataPoint` type carrying `idx`,
  `invertIfNegative?`, `marker?`, `bubble3D?`, `explosion?`, and `spPr?`.
  The serializer emits `<c:dPt>` children between the series'
  `<c:marker>`/`<c:spPr>` and `<c:dLbls>` per ECMA-376 sequence — unblocking
  per-slice colours on pie / doughnut charts, per-bar colours on single-series
  bar charts, and per-point styling on line / scatter / bubble.

  Closes [#44](https://github.com/office-kit/xlsx/issues/44).

- [`7f9e143`](https://github.com/office-kit/xlsx/commit/7f9e1430c32ad685b14e382c1a17abac41f24b4f) Thanks [@baseballyama](https://github.com/baseballyama)! - Add `invertIfNegative?: boolean` and `explosion?: number` to `BarSeries`
  (used by bar / line / area / pie / doughnut / radar / stock / surface) and
  `invertIfNegative?: boolean` to `BubbleSeries`. The serializer emits
  `<c:invertIfNegative>` and `<c:explosion>` between `<c:spPr>` and `<c:dPt>`
  per ECMA-376 sequence — unblocking per-series colour inversion on negative
  values and pie/doughnut slice explosion at the series level (in addition to
  the per-point `DataPoint.explosion`).

- [`ffa777c`](https://github.com/office-kit/xlsx/commit/ffa777caaddbf00f2cffc7fedce8d021a2a584f6) Thanks [@baseballyama](https://github.com/baseballyama)! - Expose `marker?: Marker` on `LineSeries` and `ScatterSeries` (with the new
  `Marker` / `MarkerSymbol` types). The serializer emits `<c:marker>` between
  the series' `<c:spPr>` and `<c:dLbls>` per ECMA-376 sequence, carrying
  `<c:symbol>`, `<c:size>`, and an optional nested `<c:spPr>` for marker
  fill / line colour — matching openpyxl's `series.marker = Marker(...)`.

  Closes [#47](https://github.com/office-kit/xlsx/issues/47).

- [`70a2f17`](https://github.com/office-kit/xlsx/commit/70a2f17bfe6a1106df04702de5e11e2ac16cd596) Thanks [@baseballyama](https://github.com/baseballyama)! - Extend `StockChart.hiLowLines` and `StockChart.upDownBars` to accept a
  detailed object form in addition to the existing boolean flag. The
  detailed form lets callers style the lines (`HiLowLines.spPr`) and the
  up/down bars (`UpDownBars.gapWidth` + `upBars.spPr` + `downBars.spPr`)
  with per-element shape properties.

  The boolean form (`hiLowLines: true`) keeps its existing meaning and
  output, so existing callers are unaffected. Parser round-trips both
  forms, picking the boolean form when no detail is found.

  New type exports: `BarFrame`, `HiLowLines`, `UpDownBars`.

- [`7cd181c`](https://github.com/office-kit/xlsx/commit/7cd181c9276dfe8c37675d3c4b1c77e020b82b64) Thanks [@baseballyama](https://github.com/baseballyama)! - Add `view3D?: View3D` and `floor?` / `sideWall?` / `backWall?` (typed
  `SurfaceFrame`) to `ChartSpace` (and `makeChartSpace`). The serializer
  emits `<c:view3D>` (with `rotX`, `rotY`, `depthPercent`, `hPercent`,
  `rAngAx`, `perspective`) and `<c:floor>` / `<c:sideWall>` / `<c:backWall>`
  (with `thickness` and `spPr`) between `<c:autoTitleDeleted>` and
  `<c:plotArea>` per ECMA-376 sequence — unblocking real 3-D chart viewpoints
  and wall styling for `bar3DChart` / `line3DChart` / `pie3DChart` /
  `area3DChart` / `surface3DChart`.

## 0.3.1

### Patch Changes

- [#41](https://github.com/office-kit/xlsx/pull/41) [`a04f645`](https://github.com/office-kit/xlsx/commit/a04f6459113810c638adf4247d1a201e34123d1c) Thanks [@baseballyama](https://github.com/baseballyama)! - Relax `engines.node` from `>=24.15.0` back to `>=22.0.0` so the published
  package installs on every active Node LTS line (22.x, 24.x) plus current
  (26.x), matching the CI matrix. 0.3.0 inadvertently shipped a Node 24+
  floor that excluded the still-supported 22.x LTS; this restores broader
  LTS coverage. The library does not rely on any Node 24-only API.

## 0.3.0

### Minor Changes

- [#32](https://github.com/office-kit/xlsx/pull/32) [`87a0051`](https://github.com/office-kit/xlsx/commit/87a005104f4d54b5fd0a1a747acc515d6cf9171e) Thanks [@baseballyama](https://github.com/baseballyama)! - **Breaking**: `iterRows` / `iterValues` (in `@office-kit/xlsx/worksheet`) now
  iterate **rectangularly** over the populated bounding box rather than
  skipping empty rows and gaps. `iterRows` yields
  `(Cell | undefined)[]` (one entry per `[minCol, maxCol]` position);
  `iterValues` yields `CellValue[]` with `null` filling the gaps.

  Default extent switches from `MAX_ROW`/`MAX_COL` (the 1M × 16K sheet
  limit) to `getMaxRow(ws)` / `getMaxCol(ws)` (the populated bounding
  box). The `IterRowsOptions.valuesOnly` flag is removed — it was already
  unread.

  Migration:

  - Aggregation callers that want populated rows only:
    `[...iterRows(ws)].filter((row) => row.some((c) => c !== undefined))`.
  - Cell-by-cell streaming over populated cells only: keep using `iterCells`
    (unchanged).

  Closes [#24](https://github.com/office-kit/xlsx/issues/24).

- [#31](https://github.com/office-kit/xlsx/pull/31) [`9297c46`](https://github.com/office-kit/xlsx/commit/9297c46aed63f566b081db97fc1f84ca9a24b3c0) Thanks [@baseballyama](https://github.com/baseballyama)! - Extend `cellValueAsString` (in `@office-kit/xlsx/cell`) with optional
  `dateFormat` / `emptyText` overrides and add a sibling
  `cellValueAsPrimitive` that maps a `CellValue` to the most natural JS
  primitive (`string | number | boolean | Date | null`) without forcing a
  single target type. Closes [#25](https://github.com/office-kit/xlsx/issues/25).

- [#30](https://github.com/office-kit/xlsx/pull/30) [`78d04fd`](https://github.com/office-kit/xlsx/commit/78d04fd8cee4f9b2b0991e14f471ede39adbef2f) Thanks [@baseballyama](https://github.com/baseballyama)! - Add `workbookToBuffer` to `@office-kit/xlsx/node`. One-shot Node-flavored helper
  that returns a `Buffer` directly, paralleling the existing `fromBuffer`
  source. Closes [#28](https://github.com/office-kit/xlsx/issues/28).

## 0.2.0

### Minor Changes

- [`b36ca45`](https://github.com/office-kit/xlsx/commit/b36ca453b08c91981baac42b3b5bc4aeeeef6ec0) Thanks [@baseballyama](https://github.com/baseballyama)! - Hardening and docs release.

  - Add a 3-tier ECMA-376 conformance validator and broaden conformance coverage to the writer surface, real-world fixtures, and fast-check property tests.
  - Add `knip` to CI to keep the public export surface tight; prune unused exports flagged by it.
  - Refresh the docs site: redesigned landing and docs UI with a new typography system, new logo and favicons, and new "Why @office-kit/xlsx" / comparison / motivation sections in the README.
  - Tighten release / dependency automation: pin dependencies, drop EOL Node 18/20 from the test matrix and add Node 26, bump the project Node engine to 22.22.2.
