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

- Excel 5.0/95 (BIFF5/7) workbooks can be read. Edits throw `biff5-read-only` until `upgradeToBiff8()` has rewritten the workbook as an Excel 97-2003 one. This leaves out charts, drawings, filters, pivot tables, scenarios, macros and printer settings, and returns a list of what was left out. The file cannot be saved as Excel 5.0/95 afterwards. Excel 4 and earlier files throw `unsupported-version`.
- Setting a formula does not calculate it. It stores the caller's cached value or 0, and `recalculationRequired` signals stale results until `recalculate()` has calculated every formula. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- `recalculate()` keeps the stored result of a formula it cannot calculate, and of every formula that depends on it, and lists them with a reason. Not calculated are references to other workbooks for which the file keeps no values, data tables, circular references, VBA functions, computed database criteria, and these functions: `ACCRINT`, `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `CUBE...`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `FORECAST.ETS`, `GETPIVOTDATA`, `INFO`, `PHONETIC`, `ASC`, `BAHTTEXT`, `WEBSERVICE`, `FILTERXML`, `RTD` and most dynamic-array functions. Workbooks set to "precision as displayed" are refused.
- `recalculate()` follows English (United States) regional settings: decimal point, comma, English month names and the ANSI code page 1252. Dates such as `"1/2/2020"` in text need the `dateOrder` option.
- Calculated results agree with Excel 16 except for the last digits of a number. `RATE`, `IRR`, `XIRR`, `YIELD` and the inverse distributions are solved further than Excel does and can differ from its result by up to 1 part in 10 million.
- Formula text can refer to cells of other workbooks but not to their names, and shows only the file name of the workbook; `workbook.externalBooks` has the path. It cannot use R1C1 or structured references, or go beyond 65,536 rows and 256 columns.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- Row heights are not fitted to new content. Sheet protection is not enforced.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets of a workbook with a VBA project cannot be removed. They cannot be copied either. Copying also refuses sheets with a query table, a list or form controls linked to cells, and does not copy custom views.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides of an edited string are dropped.
- Workbooks with record types outside MS-XLS refuse edits that move records.
- The border, shape, pattern fills and transparency of comment boxes are preserved but cannot be set.
- Data validation and conditional format formulas cannot refer to other sheets. New rules cannot be named presets of Excel 2007 such as "above average"; write them as `expression` rules. A `.xls` file does not hold the gradient, border and axis settings of data bars that Excel 2010 added.
- The definition of pivot tables is read, and `updatePivotTable` changes their source range and whether Excel refreshes them on opening. Their fields, filters and formats are preserved but cannot be changed, and their cells are not recalculated until Excel refreshes them.
- Shapes other than pictures and charts, and VBA, are listed as unsupported rather than decoded, and are preserved.
- Charts: trend lines, error bars, data labels, data tables, drop lines, up and down bars and 3-D settings are named in `chart.unsupported` and preserved. Bubble, radar, surface and pie-of-pie charts and combinations of chart types can be edited but not created.
- Pictures in a group can be read and replaced, but not moved or removed on their own. Embedded objects, linked images and the cropping, rotation and colour effects of pictures cannot be created or changed. Picture sizes in points assume the column widths Excel has at 96 dpi, because XLS stores only the cells a picture reaches from and to.
- `createXls` always starts from Arial 10 and the standard palette; the default font of a new workbook cannot be chosen.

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

- Editing needs binary version 11. Versions 5 and 6 are read only: Visio 16 refuses to open them under its default File Block settings and cannot save them, so an edit could not be verified. An upgrade to version 11 is not offered: of two sample drawings converted that way, Visio opened one and refused the other as corrupt, and the cause is not known yet. Version 6 is read without hyperlinks, comments, containers and the shapes of masters; version 5 gives the same, except that some user cells of its masters hold a value but no formula. Numbers in picas with points or ciceros with didots are refused. Versions 1 to 4 are not decoded: the sample collections of libvisio and Apache POI list no file of them.
- Transforms, endpoints and geometry are the stored results of their formulas. Line, fill, text block, character and paragraph formats are resolved through master shapes and styles.
- A shape of a master cannot be deleted while an instance uses it (`master-shape-in-use`). A new `Dynamic connector` master has a plain icon, fixed values where Visio's own follows the theme, and no `Connector` layer.
- A field cannot be inserted into a text that comes from the master and already has fields there (`inherited-text-field`); setting the shape's own text first allows it.
- Moving a container or changing its members neither resizes it nor moves what lies in it; Visio does that only while someone edits. New containers are plain rectangles, without the headings and styles of Visio's own.
- Version 11 has no encryption, so there is no password support for drawings.
- Formulas that depend on Visio's screen, fonts, language or program state are not calculated: `TEXTWIDTH`, `TEXTHEIGHT`, `PATHLENGTH` and the other path functions, `EVALTEXT`, `USERUI`, `USE`, and dates and currency in the format of the system. Setting one needs the caller's result, and an edit that reaches one refuses, because Visio does not recalculate stored results when it opens a drawing. Cells that came after Visio 2010 have no place in version 11 and are refused.
- Visio computes the route of a dynamic connector and publishes no rules for it. A route is written when it falls in a range where every sampled one matched Visio: roughly, shapes that face each other for a fifth of their size with a gap of at least 0.25 inch, or gaps from about 0.5 inch. Close or overlapping shapes, curved or concave outlines, turned groups, straight lines (style 16) to groups, changed page spacing, page scales, a detour around several shapes, crossing or neighbouring connectors, and connectors with a hand-made path are refused (`glued-connector`, `obstructed-connector`) unless `connectorRouting` is `'simple'`. Ends glued to a connection point always follow.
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
