# Limitations

This is the single place that lists what the package does not support. The README intentionally does not repeat it. This is a codec library, not a complete legacy Office renderer, and format detection alone does not imply that content is parsed or editable.

General rules:

- An unsupported edit throws `UnsupportedOle2EditError` from the document model, or returns the original bytes / a `rejected` or `unchanged` status from the lower-level functions. Check the result before reporting success.
- Capabilities describe an editing surface, not the eligibility of every target; a specific cell, shape or paragraph can still be refused.
- Processing is bounded by input, decoded-size, depth and record budgets. Input beyond a budget is refused rather than partially processed.
- Internal Office record offsets are not repaired by container-level stream edits.

For the per-format coverage table and the validation behind it, see [Format coverage](./legacy-coverage.md).

## CFB containers

- In-place edits, structural edits and property edits refuse a container that is not regular, unless you pass `repair: true` when you open or edit it. The container is then rebuilt first, and `repaired` lists what was wrong. A container with a stream that cannot be read also needs `repair: { dropUnreadable: true }`, which leaves that stream out. See [CFB compatibility](./cfb-compatibility.md).
- `CfbStorage` and `CfbDocument` create, delete, rename and move entries by rebuilding the container in its own version (v3 or v4). Stream contents and metadata stay; physical layout, padding and slack do not.
- Files are read and edited in memory, so an existing file and each of its streams must fit in one `Uint8Array`. Only writing has no such limit: `buildCompoundFileParts` takes streams in parts and produces a v4 file of any size in parts.
- Allocations are appended and old ones released without erasing them, so shrinking a stream does not compact the file and its old bytes remain. `CfbDocument.compact()` rebuilds the container without them; it does not look inside streams.
- Document properties: a damaged property stream is refused unless you pass `allowDamaged: true`, which reads what is left of it, or `dropDamaged: true`, which edits it and leaves out what cannot be read. Property sets that are a storage instead of a stream, which Office does not write for documents, are read and edited one stream at a time. See [Document properties](./document-properties.md).
- Encrypted Office files, DOCX, XLSX and PPTX included, open and save with the password you supply. Files protected with a certificate or with rights management (IRM), and packages with extensible encryption, are refused: their keys come from a certificate or a server. Byte-level functions need `decryptOfficeDocument` first. See [Password-protected files](./password-protection.md).

### Same as in Office and Windows

- A v3 file is limited to 2 GiB, as [MS-CFB] 2.9 requires. Use v4 for larger ones.
- Excel 16 can neither write nor open an XLS file with drawings or comments under XOR obfuscation, so that combination is refused. When Excel saves such a file it changes the scheme to RC4 CryptoAPI, and so does `serialize()`.
- Under XOR obfuscation and 40-bit RC4 the embedded objects of a DOC stay readable, as [MS-DOC] 2.2.6 requires. RC4 CryptoAPI encrypts them.
- A property set stream with custom properties holds no arrays, because [MS-OSHARED] 2.3.3.2.3 fixes its version at 0.
- Hosts show some values from elsewhere: Word takes the creation date from the document body.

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

- Excel 2 to 95 workbooks are read, with or without a compound file for Excel 2, 3 and 4, and become editable after `upgradeToBiff8()`, which returns a list of what it left out. For Excel 5.0/95 that is VBA macros, whose format is not documented, shapes inside charts, pivot tables with calculated fields or items, and damaged objects. For Excel 2, 3 and 4 it is charts, consolidation settings and macros assigned to drawings; workspaces that only list other files are refused.
- `toBiff5()` saves as Excel 5.0/95, and its `lost` names what that format does not hold. JPEG and EMF pictures and the pictures of ActiveX controls need a `convertPicture` callback; without it they are left out. Nothing is written in the formats of Excel 2, 3 and 4.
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
- Query tables do not fetch rows: `refreshQueryTable` takes them from the caller. Excel moves the cells below when a query returns more rows; this package refuses with `query-overlaps-cells` or, with `overwrite`, writes over them.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides stay with a string that keeps its text and are dropped with another text; `setPhonetic` sets them.
- A record type outside MS-XLS could hold a position in the file. Edits that move records are refused with `unsupported-pointer-record` when one of its values could be such a position; removing, moving and copying sheets are refused with any such record.
- Removed text and pictures can stay in the file until `document.compact()`. What the workbook still holds remains: stored pivot table data until the table is refreshed, and the contents of embedded files. The change history of a shared workbook and the values kept for links to other workbooks go with the options `changeHistory` and `externalValues`. In an Excel 5.0/95 workbook only the container is cleaned.
- Pivot tables can be created, changed, refreshed and removed. Tables with settings of Excel 2007 or later are rebuilt only with `classic: true`, which gives those settings up. As in Excel, a table cannot have both groups and calculated items (`pivot-field-is-grouped`). A table with calculated items whose fields have subtotals of another function than the automatic one is preserved but not rebuilt.
- Captions of date groups follow English (United States) settings, such as `1-Jan` and `1/1/2020 - 1/30/2020`. Excel renames them by its own date settings when it refreshes the table, and lists renamed items last. Excel 16 cannot open a `.xls` file again that it saved after refreshing a table with date groups; this also happens to tables made in Excel.
- A pivot table on an external query or another workbook can be laid out again from the data stored with it, but not refreshed or created: this package opens no other files and makes no connections.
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
- An Excel 5.0/95 file has 16,384 rows, 255 characters in a cell, one code page and 56 colours, and no merged cells, conditional formats, data validation, hyperlinks or tables.
- Many passwords open the same protected sheet: the file holds only a hash of 16 bits.

## PowerPoint (PPT)

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), and masters a copy of their text styles. Edits to them are refused by default. `ooxmlMirror: 'update'` edits both copies, and `'discard'` drops the copy and with it anything only OOXML can express. With `'update'` these edits are still refused: another shape type or adjustment, ungrouping a group that is kept as a copy, new or merged table cells, a partly transparent pattern, and animations that have a copy. The fallback picture of such a shape stays as it was, so programs that ignore the copy show the old look.
- Objects kept only in an OOXML copy, such as SmartArt, are seen as their fallback picture or group. `shape.ooxmlCopy` says what they are and gives the package; the package is not modelled or drawn.
- An edit is an incremental save, so replaced or deleted content, pictures included, stays in the file until `document.compact()`.
- Replacing text that holds a field or a whole hyperlink or bookmark range needs `removeAnchors: true`.
- Embedded objects can be listed, extracted, replaced, added and duplicated, but only charts get a new preview picture. Controls of other libraries than Microsoft Forms can be added and changed only with state bytes that such a control wrote, because each writes them in a form of its own.
- The picture of an edited chart is drawn by this package until the chart is opened: 3-D charts have no perspective, gradients become one colour, and labels that were moved by hand return to their usual place. Microsoft Graph stores series as whole rows or columns of one sheet, and holds no titles linked to cells or custom lengths of error bars.
- `editPptSlideText` keeps its original same-length contract; use the document model for other lengths.
- `salvagePptText` is read-only and best-effort. Its `record-scan` mode includes slides from superseded saves; `superseded` marks them where the file still tells.

### PPT export

- **Picture formats** are `png`, `jpg`, `emf`, `wmf`, `dib`, `gif` and `tif`. As in PowerPoint, GIF and TIFF pictures are stored as PNG. SVG sources, and TIFF files with floating-point or Lab colours or with several JPEG strips, must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object. Charts can also be added to the finished file as Excel objects with `slide.addChart`.

### Same as in PowerPoint

Checked with PowerPoint 16.

- Embedded sound is WAV only, and movies can only be linked. When PowerPoint saves embedded MP3, M4A or MP4 media as PPT, only a picture is left.
- Sections and comments of PowerPoint 365 are lost when it saves a PPT file. The older comments, which this package reads and writes, stay.
- A shape inside a group cannot be animated or start an effect. When PowerPoint saves a PPT file, it drops effects on such shapes, and effects that they start move to the main order.
- A table whose cells overlap in both directions is an ordinary group. The name of a table style exists only in the OOXML copy.
- Arcs in a freeform outline are drawn, but PowerPoint turns them into curves when it saves. `shape.path` gives curves and `shape.pathWithArcs` the arcs.
- A gradient of the kind `title` is drawn as a rectangular one. Round gradients have no binary form.
- Pattern fills are drawn correctly but listed as textures.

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
- In Publisher 98 and 2000 files only text and document properties can be edited in place. `upgradePublisher98` converts them to an editable publication and lists what is lost: kinds of patterns, forms, lines and colours that this library does not know, border art of more than one picture, and proportions of a few adjusted forms. A form that these versions stored as a picture is drawn again from the original inside it. If the picture was moved or scaled after it was saved, its position can be off by the width of the line, and pictures and patterns inside such a drawing are lost. A picture without an original stays a picture.
- `measureText`, `fitText` and `measureRows` work out what Publisher shows from text widths that you supply. In 260 boxes with one font, 220 sizes were the same as in Publisher and the others at most 0.4 points off. Lines are the same only where Publisher divides no words, or where your `hyphenate` function divides them like its dictionaries. Linked frames, columns, vertical text and tables with diagonal cells are refused. Text that runs around another shape is measured as if the shape were not there.
- `frame`, row heights and `fontSizePoints` are stored values until you call these methods; Publisher fits the text again when it opens the file.
- Merging takes records from the caller. This library does not open the list a publication names, and it does not apply its filters and sort order to your records.
- The parts and options of a Design Gallery object can be read and written, but this library does not draw the object again for other options. Bars for web navigation can be moved, ungrouped and deleted, not created.
- Border art takes WMF, PNG, JPEG, GIF, TIFF and BMP pictures; EMF is refused. The art that comes with Publisher can be used only when the publication already stores it, because its pictures are not part of this library.
- Embedded and linked files get the preview picture that is passed in.
- Text is limited to what a paragraph can hold: tabs, line breaks, paragraphs, page numbers, dates and merge fields.
- Layout guides make at most 256 columns and rows. Whether Publisher takes more has not been checked.

### Same as in Publisher

Checked with Publisher 16.

- Links in a text never overlap. A link that covers another one replaces it, and Publisher refuses one that covers part of another. A page number, date or merge field inside a link becomes plain text.
- Only a merged cell can be split. Merging cells with a diagonal joins their texts, and splitting gives every part the fill.
- A publication has one merge list and one merge area; on a copied page the area becomes a plain group. All submit buttons of a page share the form settings.
- Publisher draws border art only from WMF pictures: any other picture that is stored as it is gives an empty border. This library therefore wraps pictures in a WMF. Border art is drawn square and on white, also where the picture is transparent.
- Text that shrinks on overflow stops at 40 percent of its size and then runs out of the frame. A table row grows with its text, and the stored height stays as it was.
- Publisher shows a security notice ("Some active content has been disabled") when it opens a publication with embedded or linked files. This also happens with files it made. With macros disabled it opens a publication with a file embedded here, and keeps that file when it saves.
- Names of text styles have at most 31 characters. When Publisher saves a style that is based on another style, it can drop the RGB font colour of that style, also from styles it made.
- `frame` counts from the corner of the page, also on both halves of a two-page master. Publisher's automation interface reports shapes there from another origin, half a page away: to the left on the left half and to the right on the right half.
- Publisher 98 and 2000 store only that a shape has a shadow, so an upgraded shape gets Publisher's usual one. Publisher removes a link without a preview when it saves in these formats, so it cannot be brought back.
- Printer settings belong to a printer on the computer. A new publication gets neutral ones, and those of an opened file stay.

## VBA projects

See [VBA projects](./formats/vba.md) for what can be read and changed.

- Macros are text. This package does not compile, check or run them, and does not change code that mentions a renamed module or control.
- Controls of other libraries on a form, such as RefEdit, keep their settings, but only their place, name and other settings that the form stores can be read and changed. They stay in the frame or page they are in, because each writes its state in a form of its own.
- A new event procedure for a control on a sheet, slide or page has not been checked in Office. The hidden `Attribute VB_Control` line that Office writes for such controls is kept, but not added for new ones.
- Digital signatures are read, not verified and not made. They are read where the specification puts them in Excel, PowerPoint and Word files; no signed sample from Office was available to compare with. No specification says where a Visio drawing keeps one, so its `signatures` is always empty.
- Text in the Korean Johab code page (1361) is decoded as Windows-1252 with a diagnostic, and only text that fits Windows-1252 can be written in it.
- The macros of Excel 5.0/95 workbooks, which have another format, and of Visio 5 and 6 drawings are not read.
- `readVbaUserForm` keeps its original scope, single forms without frames, pages or pictures; `readVbaForm` reads all of them.
- Office checks: Excel, Word, PowerPoint and Visio 16 opened projects and forms written here, and their object model reported the expected modules, references, controls and values. How a form looks on screen was not compared. Excel, Word and PowerPoint also ran a macro of a written project. Visio shows its macro security notice for a file opened through automation, so a macro was run there only by hand (`scripts/vba-host-acceptance.ps1 -VisioRunMacro`).

### Same as in Office

- The compiled code in front of the source and the `__SRP_*` streams are not decoded. They are undocumented, MS-OVBA requires readers to ignore them and writers to leave them out (2.2.6, 2.3.4.1, 2.3.4.3), and Office compiles the source again when it opens a project without them. A changed project is written that way.
- A changed project loses its digital signature, because it fits only the code that was signed. Office removes it as well.
- Without the password, a project that is locked for viewing cannot be read or changed through the `vba` property, and no function finds out, removes or gets around a password. The lower-level `readVbaProject` still returns the source, because the format does not encrypt it. Passwords have at most 31 characters: Excel cuts a longer one.
- Source, module names, the description and the title of a form can only have characters of the project's code page; Office turns others into question marks, and this package refuses them. Texts of controls can have any character.
- A description or help file name with a line break is written to the dir stream only. Office writes it to the PROJECT stream too, and Excel and Word then report an invalid key when they open the file.
- PowerPoint names the module of a slide after the slide and gives a renamed one its old name back, so it cannot be renamed. Only slides with controls have one. Excel 4 macro sheets and dialog sheets have no module.
- Office rounds the height of a list box to whole lines and lays out the pages of a MultiPage by the height of their tabs when it opens a form, so it can show other values than were written.
- Visio names a project it creates after the file; `create` and `createVbaProject` use `VBAProject`, which Visio keeps.
