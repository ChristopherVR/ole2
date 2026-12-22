# Limitations

This is the single place that lists what the package does not support. The README intentionally does not repeat it. This is a codec library, not a complete legacy Office renderer, and format detection alone does not imply that content is parsed or editable.

General rules:

- An unsupported edit throws `UnsupportedOle2EditError` from the document model, or returns the original bytes / a `rejected` or `unchanged` status from the lower-level functions. Check the result before reporting success.
- Capabilities describe an editing surface, not the eligibility of every target; a specific cell, shape or paragraph can still be refused.
- Processing is bounded by input, decoded-size, depth and record budgets. Input beyond a budget is refused rather than partially processed.
- Internal Office record offsets are not repaired by container-level stream edits.

For the per-format coverage table and the validation behind it, see [Format coverage](./legacy-coverage.md).

## CFB containers

- Resizing an existing stream works in place for every canonical v3 and v4 container, including mini streams and external DIFAT sectors. Files that reach 2 GiB are refused for v3.
- Reading accepts only irregularities that cannot change stream bytes; see [CFB compatibility](./cfb-compatibility.md). In-place edits refuse irregular containers until they are rebuilt with `repairCompoundFile`.
- `CfbStorage` and `CfbDocument` structural operations create, recursively delete, rename and move entries by rebuilding canonical allocation using the original v3/v4 version. They retain reachable stream contents and supported metadata, not physical layout, padding or slack. Irregular containers and incorrect v4 directory-sector counts are refused.
- Creating new storage entries is not done in place; it uses the structural rebuild above. A single stream must fit in one `Uint8Array`, and `buildCompoundFile` refuses output above 2 GiB.
- Allocations are appended, so shrinking a stream does not compact the file.
- Document properties: built-in and custom properties can be read, created, changed and deleted. Arrays and other undecoded types are kept as raw bytes. Irregular containers and malformed property streams are refused. Hosts may show some values from elsewhere: Word takes the creation date from the document body. See [Document properties](./document-properties.md).
- Password-protected DOC, XLS and PPT files open, edit and save with the password you supply. Encrypted OOXML packages are not opened, embedded objects of an encrypted DOC are preserved but not listed, and an XLS with drawings cannot be saved with XOR obfuscation. Byte-level functions need `decryptOfficeDocument` first. See [Password-protected files](./password-protection.md).

See [CFB v4 preservation](./cfb-v4-preservation.md) for the tested and refused scenarios.

## Word (DOC)

- Drawing objects can be created only in the main text, headers and footers. Grouped shapes can be moved and deleted as a whole, but their members cannot be edited one by one. A text box linked to another one cannot be deleted.
- OLE objects, form fields, content controls, WordArt, and charts cannot be created. Pictures are PNG, JPEG, EMF or WMF.
- A text edit that would remove a note or comment reference (use `remove()` on the note or comment), a drawing anchor, a content control mark, one half of a field, or a cell, row or section mark is refused with a specific `reason`. So is text in the empty paragraph that closes a story or text box.
- Fields are not calculated, so Word replaces a stored result when it updates the field.
- Text changes are refused when the file uses a table that MS-DOC reserves. In a template, the AutoText entries are kept but cannot be read or edited. Obsolete layout and undo caches are dropped.
- Edits are not recorded as tracked changes.
- Applying or changing a table style does not recalculate the formatting that Word copied from it into the cells. Borders, shading and conditional parts of a table style are kept but cannot be changed.
- Adding a comment to a file set to remove personal information keeps the author until Word saves it; Word then replaces the name.
- Each edit appends the changed paragraphs to the document stream; earlier versions of them stay in the file as unreferenced bytes until Word saves it.
- `createDoc` writes the built-in styles Normal and Heading 1 to 9 only; add others with `addStyle`.

## Excel (XLS)

- Excel 5.0/95 (BIFF5/7) workbooks can be read. Edits throw `biff5-read-only` until `upgradeToBiff8()` has rewritten the workbook as an Excel 97-2003 one. Charts, shapes, controls, filters, pivot tables, scenarios, printer settings, dialog sheets and Excel 4 macro sheets are carried over. The method returns a list of what was left out: VBA projects, whose format differs, embedded objects, consolidation and query settings, list boxes with several selected lines, and objects that are damaged or of an unknown kind. The file cannot be saved as Excel 5.0/95 afterwards. Excel 4 and earlier files throw `unsupported-version`.
- Setting a formula does not calculate it. It stores the caller's cached value or 0, and `recalculationRequired` signals stale results until `recalculate()` has calculated every formula. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- `recalculate()` keeps the stored result of a formula it cannot calculate, and of every formula that depends on it, and lists them with a reason. Not calculated are references to other workbooks for which the file keeps no values, circular references unless the workbook allows them, and the `FORECAST.ETS` functions, for which Microsoft has not published how Excel chooses the smoothing parameters and the season; the `resolver` option can supply them. VBA and add-in functions, `CUBE...`, `RTD`, `WEBSERVICE`, `STOCKHISTORY` and parts of `INFO` and `CELL` need the `resolver` option.
- `ACCRINT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE` and `ODDLYIELD` are not calculated for some dates at the end of a month, issue or settlement on a 31st with 30-day months, and some long first periods, where Excel counts days in a way that could not be worked out.
- `LET`, `LAMBDA` and the functions that take one cannot be written: a `.xls` file cannot hold them, and Excel replaces them with `#VALUE!` when it saves one. Formulas do not spill; functions that return arrays need an array formula of a fixed size.
- `recalculate()` follows English (United States) regional settings: decimal point, comma, English month names and the ANSI code page 1252. Dates such as `"1/2/2020"` in text need the `dateOrder` option.
- Calculated results agree with Excel 16 except for the last digits of a number. `RATE`, `IRR`, `XIRR`, `YIELD` and the inverse distributions are solved further than Excel does and can differ from its result by up to 1 part in 10 million. The Bessel functions are exact to about 13 digits, where Excel's have 3 to 9.
- Formula text shows only the file name of another workbook; `workbook.externalBooks` has the path. A name of another workbook has to be in the file already or be added with `setExternalName`. Formulas cannot use structured references such as `Table1[Price]`, for which the format has no token, or go beyond 65,536 rows and 256 columns.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- Row heights are not measured by this package, so `rows` shows the stored height until Excel has saved the file. Excel fits every row without a height of its own when it opens the file; `setRow(row, { height: null })` makes a row such a one. Sheet protection is not enforced.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets of a workbook with a VBA project cannot be removed. They cannot be copied either. Copying also refuses sheets with a query table, a list or form controls linked to cells, and does not copy custom views.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides of an edited string are dropped.
- Workbooks with record types outside MS-XLS refuse edits that move records.
- Gradient and picture fills of comment boxes are preserved but cannot be set.
- Data validation and conditional format formulas refer to other sheets only through a defined name. MS-XLS does not allow direct references, and Excel removes such a rule without a message when it saves the file. Add-in and VBA functions, and reference operators such as unions, are refused in rules too. A `.xls` file does not hold the gradient, border and axis settings of data bars that Excel 2010 added.
- Pivot tables can be created, changed, refreshed and removed. Not rebuilt are tables with calculated items in several fields or beside grouped fields, tables with settings of Excel 2007 or later unless `classic: true` gives those settings up, and tables on consolidated ranges; these are preserved and throw a reason such as `pivot-calculation-not-supported`.
- A pivot table on an external query or another workbook can be laid out again from the data stored with it, but not refreshed or created: this package opens no other files and makes no connections.
- Shapes other than pictures and charts, and VBA, are listed as unsupported rather than decoded, and are preserved.
- Charts: trend lines, error bars, data labels, data tables, drop lines, up and down bars and 3-D settings are named in `chart.unsupported` and preserved. Bubble, radar, surface and pie-of-pie charts and combinations of chart types can be edited but not created.
- Pictures in a group can be read and replaced, but not moved or removed on their own. Embedded objects, linked images and the cropping, rotation and colour effects of pictures cannot be created or changed. Picture sizes in points assume the column widths Excel has at 96 dpi, because XLS stores only the cells a picture reaches from and to.
- `createXls` starts from the standard palette.

## PowerPoint (PPT)

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), and masters a copy of their text styles. Edits to them are refused unless the caller opts in with `ooxmlMirror: 'discard'` or `shape.discardOoxmlMirror()`, which drops the copy and with it anything only OOXML can express.
- An edit is an incremental save, so replaced or deleted content stays in the file until `document.compact()`.
- Replacing text that holds a field or a whole hyperlink or bookmark range needs `removeAnchors: true`.
- `absoluteBounds` is undefined, and cannot be set, where a group stretches an already turned group unevenly; use `bounds` in group coordinates there.
- New gradients are linear or rectangular. PowerPoint 16 draws binary pattern fills correctly but lists them as textures.
- Connectors can be attached to rectangles, diamonds, ellipses, text boxes and pictures; other shapes need a position, because their connection sites are not modelled.
- Embedded objects can be listed, extracted, replaced, added and duplicated, but their preview picture is not redrawn. Slides with linked OLE objects or ActiveX controls cannot be duplicated. Sounds and movies can be replaced or relinked, not inserted.
- New slides are blank. Freeforms and WordArt cannot be created.
- Tables whose cells do not form a regular grid are read as groups only. A new row or cell takes the look of its neighbour; table styles are an OOXML feature and are not stored.
- Common entrance, exit and emphasis effects can be added. Motion paths, effects started by clicking a shape, and other effects are listed and can be retimed or removed but not created. Transition sounds are kept but not editable.
- A chart is an embedded Excel workbook: its cells can be edited, but series, axes and formatting are not modelled, and MS Graph data is only exposed as raw storage. Objects kept only in an OOXML copy, such as SmartArt, are seen as their fallback picture or group. VBA is preserved but not modelled.
- `editPptSlideText` keeps its original same-length contract; use the document model for other lengths.
- `salvagePptText` is read-only and best-effort; its `record-scan` mode can include text from superseded saves.

### PPT export

- **Several slide masters** are written following `[MS-PPT]` but the consecutive ids for masters after the first have not been verified by reopening in PowerPoint. The first id is verified for single-master decks.
- **Picture formats** are `png`, `jpg`, `emf`, `wmf` and `dib`. GIF, TIFF and SVG sources must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object.

## Visio (VSD)

- Editing needs binary version 11. Versions 5 and 6 are read only: Visio 16 refuses to open them under its default File Block settings and cannot save them, so an edit could not be verified. Version 6 is read without connections and actions; version 5 gives pages, shapes, geometry, text and fonts, and reading its names, formats, layers or rows throws `version-5`. Versions 1 to 4 are not decoded.
- Transforms, endpoints and geometry are the stored results of their formulas. Line, fill, text block, character and paragraph formats are resolved through master shapes and styles.
- Shapes that other shapes read through formulas cannot be deleted, and guides cannot be copied. Masters can be used but not created or edited, so a new connector needs a drawing that holds the `Dynamic connector` master.
- Actions can be changed and deleted but not added: what an action does is a formula, and formula text is not compiled.
- Text can change to any length, but only where a shape stores its own text; text fields can be neither added nor removed. Edited blocks are limited to 8 MiB.
- An edit that reaches a formula with functions other than arithmetic, `SQRT`, `ATAN2` or `GUARD` refuses, because Visio does not recalculate stored results when it opens a drawing.
- Visio computes the route of a dynamic connector, and a moved shape is refused (`glued-connector`, `obstructed-connector`) unless the route is one that was matched with Visio: a straight line where two rectangles face each other for 0.5 inch or more with a gap of at least 0.25 inch, or a single bend where both gaps are 0.75 inch or more. Other outlines, turned shapes, groups and routes that pass another shape are refused. Ends glued to a connection point always follow.
- Child coordinates remain local. Rendering is not verified. See [Visio native validation](./visio-com-native-validation.md).

## Publisher (PUB)

- Inspection only: known container signatures, versions and required streams.
- Publication pages, text frames, images and layout are not decoded, and there is no writer. Metadata editing is independent of publication content.

## VBA projects

- Only module source is read and written. The performance cache before MODULEOFFSET and the `__SRP_*` streams are never decoded; a regenerated project uses a version-independent `_VBA_PROJECT` stream, so the host recompiles from source on open.
- Designer storages (UserForms) and other unknown streams are preserved byte for byte, not modeled. Use `renameVbaModule` and `removeVbaModule` to rename or drop a designer together with its storage; editing `name` alone is refused on write.
- Password-protected or locked projects are reported, not unlocked; their CMG, DPB and GC values are written back unchanged.
- Text in code pages the runtime's `TextDecoder` lacks is decoded as Windows-1252 with a diagnostic. Source that the project code page cannot represent is refused when writing. GB18030 (54936) is written with its four-byte sequences, supplementary characters included.
- A Description or HelpFile containing a double quote or line break cannot be written to the PROJECT stream; it is kept in the dir stream and left out of PROJECT.
- `createVbaProject` defaults mirror projects saved by Excel, Word, PowerPoint and Visio 16 (Visio: a `ThisDocument` module on the Visio document base, stdole and Office references, no PROJECTCOMPATVERSION). Visio names a project it creates after the file; `createVbaProject` uses `VBAProject`, which Visio keeps.
- Real-Office acceptance: Excel, Word and PowerPoint load a written project and run a macro through COM. Visio loads it (modules, code and references check out), but a file opened through automation shows Visio's macro security notice, which has no per-session override, so running a macro is checked only interactively (`scripts/vba-host-acceptance.ps1 -VisioRunMacro`).
