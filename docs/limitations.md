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
- Allocations are appended and old ones released without erasing them, so shrinking a stream does not compact the file and its old bytes remain. `CfbDocument.compact()` rebuilds the container without them; it does not look inside streams.
- Document properties: built-in and custom properties can be read, created, changed and deleted. Arrays and other undecoded types are kept as raw bytes. Irregular containers and malformed property streams are refused. Hosts may show some values from elsewhere: Word takes the creation date from the document body. See [Document properties](./document-properties.md).
- Password-protected DOC, XLS and PPT files open, edit and save with the password you supply. Encrypted OOXML packages are not opened, a DOC with embedded objects cannot be saved with plain RC4, and an XLS with drawings cannot be saved with XOR obfuscation. Byte-level functions need `decryptOfficeDocument` first. See [Password-protected files](./password-protection.md).

See [CFB v4 preservation](./cfb-v4-preservation.md) for the tested and refused scenarios.

## Word (DOC)

- Drawing objects can stand only in the main text, headers and footers, as the format has no place for them elsewhere. Pictures are PNG, JPEG, BMP, EMF or WMF.
- Content controls do not exist in DOC: Word 16 turns them into plain text when it saves one. The custom XML tags of Word 2003 are kept but not listed, because current versions of Word no longer read or write them.
- `updateFields` works out fields that need no page layout. PAGE, NUMPAGES, PAGEREF, TOC and INDEX entries, word counts, linked files and questions to the reader keep their stored result, as does a REF to a table, picture or note. Paragraph numbers in a number format other than Arabic, Roman, letters, ordinals, words or a leading zero have no text (`listNumber.text`), and REF fields to them keep their result.
- Creating or editing a chart draws its picture, with the simplifications listed for PowerPoint charts below, until Graph draws it again. Other embedded objects keep the picture they have or show an empty frame; pass one with `setPreview`. Only ActiveX controls of Microsoft Forms can be added and changed; others can only be removed, because each writes its state in a form of its own. The number of series of a chart with trendlines or a second axis cannot change.
- As in Word, only text, character and paragraph formatting and whole table rows are recorded as tracked changes. Columns, merged cells, drawings, comments, bookmarks, styles and page setup change at once. An edit that would touch an unsettled change in a way Word cannot track is refused.
- Word 16 keeps the look of a table style when it saves a DOC, but drops the name of the style from the table.
- A text edit that would remove a note or comment reference (use `remove()` on the note or comment), a drawing anchor, a custom XML mark, one half of a field, or a cell, row or section mark is refused with a specific `reason`. So is text in the empty paragraph that closes a story or text box.
- Text changes are refused when the file uses a table that MS-DOC reserves. Obsolete layout and undo caches are dropped.
- `createDoc({ builtInStyles: true })` writes the built-in paragraph and character styles and Table Grid, not the other built-in table and list styles.
- Adding a comment to a file set to remove personal information keeps the author until Word saves it; Word then replaces the name.
- Each edit appends the changed paragraphs to the document stream. Earlier versions of them, including deleted text, stay in the file as unreferenced bytes until `document.compact()`. It keeps lists the document still has, such as fonts, styles and names of authors, even where no text uses them, and refuses a file with a table it cannot read.

## Excel (XLS)

- Excel 5.0/95 (BIFF5/7) workbooks can be read. Edits throw `biff5-read-only` until `upgradeToBiff8()` has rewritten the workbook as an Excel 97-2003 one. Charts, shapes, controls, filters, pivot tables, scenarios, printer settings, dialog sheets and Excel 4 macro sheets are carried over. The method returns a list of what was left out: VBA projects, whose format differs, embedded objects, consolidation and query settings, list boxes with several selected lines, and objects that are damaged or of an unknown kind. The file cannot be saved as Excel 5.0/95 afterwards. Excel 2, 3 and 4 files, with or without a compound file, are read too and become editable after `upgradeToBiff8()`. Their charts are not converted, consolidation settings and macros assigned to drawings are left out, and workspaces that only list other files are refused.
- Setting a formula does not calculate it. It stores the caller's cached value or 0, and `recalculationRequired` signals stale results until `recalculate()` has calculated every formula. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- `recalculate()` keeps the stored result of a formula it cannot calculate, and of every formula that depends on it, and lists them with a reason. Not calculated are references to other workbooks for which the file keeps no values, circular references unless the workbook allows them, and the `FORECAST.ETS` functions, for which Microsoft has not published how Excel chooses the smoothing parameters and the season; the `resolver` option can supply them. VBA and add-in functions, `CUBE...`, `RTD`, `WEBSERVICE`, `STOCKHISTORY` and parts of `INFO` and `CELL` need the `resolver` option.
- `LET`, `LAMBDA` and the functions that take one cannot be written: a `.xls` file cannot hold them, and Excel replaces them with `#VALUE!` when it saves one. Formulas do not spill; functions that return arrays need an array formula of a fixed size.
- `recalculate()` follows English (United States) regional settings: decimal point, comma, English month names and the ANSI code page 1252. Dates such as `"1/2/2020"` in text need the `dateOrder` option.
- Calculated results agree with Excel 16 except for the last digits of a number. `RATE`, `IRR`, `XIRR`, `YIELD` and the inverse distributions are solved further than Excel does and can differ from its result by up to 1 part in 10 million. The Bessel functions are exact to about 13 digits, where Excel's have 3 to 9.
- Formula text shows only the file name of another workbook; `workbook.externalBooks` has the path. A name of another workbook has to be in the file already or be added with `setExternalName`.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- `rows` shows the stored heights. Excel fits every row without a height of its own when it opens the file; `measureRows()` works those heights out before that, and `fitRows()` stores them. It knows the metrics of 18 common fonts from 6 points up; other fonts, wrapped and turned text need a callback, and rows that it cannot measure are returned with a reason. Of 3,784 rows with one line of text, all but 10 had the height of Excel. With the text widths of Excel's own screen, wrapped text agreed in 310 of 320 rows.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets with a list of a SharePoint server cannot be copied and such lists cannot be changed: there was no server to make a file with and to check the copy. Lists fed by an XML map cannot be changed either. A filter by icon is refused with `filter-not-supported` when the icons start at the result of a formula, or when a rule above them stops the others.
- Query tables do not fetch rows: `refreshQueryTable` takes them from the caller. Excel moves the cells below when a query returns more rows; this package refuses with `query-overlaps-cells` or, with `overwrite`, writes over them. Copying or removing a sheet of a workbook with a signed VBA project makes the signature invalid.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides stay with a string that keeps its text and are dropped with another text; `setPhonetic` sets them.
- A record type outside MS-XLS could hold a position in the file. Edits that move records are refused with `unsupported-pointer-record` when one of its values could be such a position; removing, moving and copying sheets are refused with any such record.
- Removed text and pictures can stay in the file until `document.compact()`. What the workbook still holds remains: stored pivot table data until the table is refreshed, and the contents of embedded files. The change history of a shared workbook and the values kept for links to other workbooks go with the options `changeHistory` and `externalValues`. In an Excel 5.0/95 workbook only the container is cleaned.
- Pivot tables can be created, changed, refreshed and removed. Tables with settings of Excel 2007 or later are rebuilt only with `classic: true`, which gives those settings up. As in Excel, a table cannot have both groups and calculated items (`pivot-field-is-grouped`). A table with calculated items whose fields have subtotals of another function than the automatic one is preserved but not rebuilt.
- Captions of date groups follow English (United States) settings, such as `1-Jan` and `1/1/2020 - 1/30/2020`. Excel renames them by its own date settings when it refreshes the table, and lists renamed items last. Excel 16 cannot open a `.xls` file again that it saved after refreshing a table with date groups; this also happens to tables made in Excel.
- A pivot table on an external query or another workbook can be laid out again from the data stored with it, but not refreshed or created: this package opens no other files and makes no connections.
- VBA is preserved but not part of the workbook model; `readVbaProject` and `createVbaProject` read and write it.
- Charts: pictures and controls inside a chart are named in `chart.unsupported` and preserved. As in Excel, bubble, surface and 3-D charts cannot be combined with other types, and the names and data of the series of a pivot chart belong to its pivot table. The plot area of a chart that Excel has not saved yet is estimated, so Excel can move shapes drawn in such a chart by a few points.
- ActiveX controls of other libraries than Microsoft Forms are added with `insertCustomActiveX` from a class id and state bytes that the caller has, because each control writes its state in a form of its own. Another path for a link to a part of a file needs the name of the part in the new file. The preview of an embedded or linked object has to be supplied. Formatting a shape drops the effects that only Excel 2007 and later know. XLS stores only the cells a picture reaches from and to, so sizes in points depend on the column widths of a screen: 96 dpi unless `screenDpi` says otherwise.
- `createXls` starts from the standard palette.
- Sheet protection only binds this package with `enforceProtection`. Sorting and filtering through `setCells` count as changes of cells.

### Same as in Excel

- Formulas are stored without structured references, because the format has no token for them. `setFormula` accepts `Table1[Price]` and stores the cells it means, as Excel does in a `.xls` file. Formulas do not go beyond 65,536 rows and 256 columns.
- Data validation and conditional format formulas refer to other sheets only through a defined name. MS-XLS does not allow direct references, and Excel removes such a rule without a message when it saves the file. Excel also refuses unions, intersections, `A1:INDEX(…)` and array constants there.
- A `.xls` file does not hold the gradient, border and axis settings of data bars that Excel 2010 added.
- Lists have no merged cells, do not overlap and need a data row. A list for a query needs a database as its source.
- Excel 16 does not open Excel 2, 3 and 4 files under its default File Block settings; it opens them after `upgradeToBiff8()`.
- Connectors cannot be attached to groups, only to their members.
- GIF and TIFF pictures are stored as PNG, because XLS has no type for GIF and Excel converts both.
- Many passwords open the same protected sheet: the file holds only a hash of 16 bits.

## PowerPoint (PPT)

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), and masters a copy of their text styles. Edits to them are refused unless the caller opts in with `ooxmlMirror: 'discard'` or `shape.discardOoxmlMirror()`, which drops the copy and with it anything only OOXML can express.
- An edit is an incremental save, so replaced or deleted content, pictures included, stays in the file until `document.compact()`.
- Replacing text that holds a field or a whole hyperlink or bookmark range needs `removeAnchors: true`.
- New gradients are linear or rectangular. PowerPoint 16 draws binary pattern fills correctly but lists them as textures.
- Connectors can be attached to every preset shape, but arcs, circular arrows, curved ribbons and a few other shapes with changed adjustments need a position, because their connection sites are not known then.
- Embedded objects can be listed, extracted, replaced, added and duplicated, but only charts get a new preview picture. Only ActiveX controls of Microsoft Forms can be added and changed; other controls only moved and duplicated, because each writes its state in a form of its own. Embedded sound is WAV only, and movies can only be linked, because the format has no embedded form for them.
- PPT has no slide sections, and PowerPoint 365 does not store its newer comments in it. Arcs in a freeform outline are read as curves; the connection sites of such an outline are not known.
- Tables whose cells overlap in both directions are read as groups, as PowerPoint does. A new row or cell takes the look of its neighbour; table styles are an OOXML feature and are not stored.
- Shapes inside a group cannot be animated or start an effect: PowerPoint drops such effects. Named motion paths resemble PowerPoint's curves but are not identical to them.
- The picture of an edited chart is drawn by this package until the chart is opened: 3-D charts have no perspective, gradients become one colour, and labels that were moved by hand return to their usual place. Microsoft Graph stores series as whole rows or columns of one sheet, and holds no titles linked to cells or custom lengths of error bars. Objects kept only in an OOXML copy, such as SmartArt, are seen as their fallback picture or group. VBA is preserved but not modelled.
- `editPptSlideText` keeps its original same-length contract; use the document model for other lengths.
- `salvagePptText` is read-only and best-effort; its `record-scan` mode can include text from superseded saves.

### PPT export

- **Picture formats** are `png`, `jpg`, `emf`, `wmf` and `dib`. GIF, TIFF and SVG sources must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object. Charts can also be added to the finished file as Excel objects with `slide.addChart`.

## Visio (VSD)

- The names of deleted pages, masters, styles, shapes and rows, and released sectors, stay in the file until `document.compact()`. A drawing whose blocks share space refuses it (`shared-or-overlapping-allocation`), and so do versions 5 and 6.
- Editing needs binary version 11. Versions 5 and 6 are read only: Visio 16 refuses to open them under its default File Block settings and cannot save them, so an edit could not be verified. `upgradeVsd` converts them to version 11 and lists the losses: VBA projects, printer settings, settings of add-ons, open stencils, metafile pictures and embedded objects (which become empty frames), and cropping of pictures. Hyperlinks and comments in these versions are refused when read, because no sample drawing shows how they are stored. A layer without a universal name keeps none, as in Visio's own conversion; Visio shows its local name. Versions 1 to 4 are not decoded: the sample collections of libvisio and Apache POI list no file of them.
- Transforms, endpoints and geometry are the stored results of their formulas. Line, fill, text block, character and paragraph formats are resolved through master shapes and styles.
- A shape of a master cannot be deleted while an instance uses it (`master-shape-in-use`). A new `Dynamic connector` master has a plain icon, fixed values where Visio's own follows the theme, and no `Connector` layer.
- A field cannot be inserted into a text that comes from the master and already has fields there (`inherited-text-field`); setting the shape's own text first allows it.
- Moving a container or changing its members neither resizes it nor moves what lies in it; Visio does that only while someone edits. New containers are plain rectangles, without the headings and styles of Visio's own.
- Version 11 has no encryption, so there is no password support for drawings.
- Some results in acres, hectares, picas with points and ciceros with didots are refused (`unsupported-formula-unit`): rounding an area, where Visio itself gives a value thousands of times too small; `INT`, `ROUND` and `TRUNC` of a negative pair, where it drops the whole units; and rounding a pair that lies exactly on a half, which it rounds either way.
- Formulas that depend on Visio's screen, fonts, language or program state are not calculated: `TEXTWIDTH`, `TEXTHEIGHT`, `PATHLENGTH` and the other path functions, `EVALTEXT`, `USERUI`, `USE`, and dates and currency in the format of the system. Setting one needs the caller's result, and an edit that reaches one refuses, because Visio does not recalculate stored results when it opens a drawing. Cells that came after Visio 2010 have no place in version 11 and are refused.
- Visio computes the route of a dynamic connector and publishes no rules for it. A route is written when it falls in a range where every sampled one matched Visio: roughly, shapes that face each other for a fifth of their size with a gap of at least 0.25 inch, or gaps from about 0.5 inch. Close or overlapping shapes, curved or concave outlines, turned groups, straight lines (style 16) to groups, changed page spacing, page scales, a detour around several shapes, crossing or neighbouring connectors, and connectors with a hand-made path are refused (`glued-connector`, `obstructed-connector`) unless `connectorRouting` is `'simple'`. Ends glued to a connection point always follow.
- Child coordinates remain local. Rendering is not verified. See [Visio native validation](./visio-com-native-validation.md).

## Publisher (PUB)

- Edits write the publication again without removed text and pictures. `document.compact()` does the same without another edit, for leftovers of the program that saved the file.
- In Publisher 98 and 2000 files only text and document properties can be edited in place. `upgradePublisher98` converts them to an editable publication and lists the losses: margin guides, text wrapping, picture cropping, the exact pattern (the closest one is used), and changed proportions of some adjustable forms. These versions store only that a shape has a shadow, so it becomes Publisher's usual one. Forms that these versions stored as pictures are drawn again when the picture holds the original drawing, and their position can then be off by the width of the line; other pictures stay pictures. Publisher removes a link without a preview when it saves in these formats, so it cannot be brought back. The box of a turned group can come out a few points larger; its shapes are in place.
- Tables cannot be grouped, turned or flipped, as in Publisher. A cell divided by a diagonal cannot be merged or split, and a group cannot be made from shapes inside a group.
- Mail merge fields, catalogue merge areas and Design Gallery objects are kept. Merge areas and Design Gallery groups can be recognised and moved but not created or ungrouped, and a part of a Design Gallery object that Publisher's wizard data names cannot be deleted. Mail merge fields need a data source and are not interpreted.
- HTML fragments read as plain rectangles; their code is kept but not found. Email, web address and data file settings of form buttons are not available.
- Picture recolouring, 3-D, glow, reflection and soft edges are kept but not read or changed. Shadows other than plain offset ones can be read but not made.
- Border art that comes with Publisher can be used only when the publication already stores it, because its pictures are not part of this library. Own art needs a WMF picture.
- Embedded and linked files get the preview picture that is passed in; this library does not draw one. Publisher shows a security notice ("Some active content has been disabled") when it opens a publication with such files, so files with objects written here have not been checked in Publisher, only read back by this library.
- Names of text styles have at most 31 characters, as Publisher refuses longer ones. When Publisher itself saves a style that is based on another style, it can drop the RGB font colour of that style, also from styles it made.
- `frame` counts from the corner of the page, also on both halves of a two-page master. Publisher's automation interface reports shapes on those halves from another origin, half a page away.
- Pages of a new publication get neutral printer settings.
- Text is limited to what a paragraph can hold: tabs, line breaks, paragraphs, page numbers and dates. Only one hyperlink can cover a piece of text.
- `frame` and `fontSizePoints` are stored values. Publisher shrinks text on opening where a frame asks for text to fit, so it can show another size. It also makes a table row taller when longer text needs it; the stored height stays as it was.

## VBA projects

- Only module source is read and written. The performance cache before MODULEOFFSET and the `__SRP_*` streams are never decoded; a regenerated project uses a version-independent `_VBA_PROJECT` stream, so the host recompiles from source on open.
- Designer storages (UserForms) and other unknown streams are preserved byte for byte, not modeled. Use `renameVbaModule` and `removeVbaModule` to rename or drop a designer together with its storage; editing `name` alone is refused on write.
- Password-protected or locked projects are reported, not unlocked; their CMG, DPB and GC values are written back unchanged.
- Text in code pages the runtime's `TextDecoder` lacks is decoded as Windows-1252 with a diagnostic. Source that the project code page cannot represent is refused when writing. GB18030 (54936) is written with its four-byte sequences, supplementary characters included.
- A Description or HelpFile containing a double quote or line break cannot be written to the PROJECT stream; it is kept in the dir stream and left out of PROJECT.
- `createVbaProject` defaults mirror projects saved by Excel, Word, PowerPoint and Visio 16 (Visio: a `ThisDocument` module on the Visio document base, stdole and Office references, no PROJECTCOMPATVERSION). Visio names a project it creates after the file; `createVbaProject` uses `VBAProject`, which Visio keeps.
- Real-Office acceptance: Excel, Word and PowerPoint load a written project and run a macro through COM. Visio loads it (modules, code and references check out), but a file opened through automation shows Visio's macro security notice, which has no per-session override, so running a macro is checked only interactively (`scripts/vba-host-acceptance.ps1 -VisioRunMacro`).
