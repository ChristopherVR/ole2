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

- `updateFields` needs its options for what is not in the file: `layout` for page numbers, tables of contents and indexes, `include` for other files, `answer` for questions. Without them such fields keep their result and `reason` says why.
- Tables of contents and indexes are built in the main text outside tables only. Index entries sort by the rules of the most common languages; for another language, or page numbers with a chapter number, the field is skipped. Entries in notes are not collected. Without `measureText` the tab stop after a number is an estimate.
- An included file (INCLUDETEXT) comes in as plain text. Numbers in words cover most languages of Word; about 27 others are skipped (`unsupported-language`).
- The picture of a chart or an embedded file is drawn by this package until its program draws it again; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
- The state of an ActiveX control from another library than Microsoft Forms is bytes that only its library understands: `controlState` reads them and `setControlState` and `addControl({ classId, progId, state, preview })` write what you pass.
- `shape.remove()` and `comment.remove()` act at once while `recordChanges` is set. Deleting the text around them with `removeAnchors` is tracked. Adding, removing and resizing columns is not tracked, although Word notes a change of the table format with it.
- Attributes of a custom XML tag are read and kept, but new ones are refused (`xml-attributes`): Word 16 does not open files that store them as MS-DOC describes. Smart tags can have attributes, with characters whose order in Windows is known; East Asian ones are refused (`unsupported-tag-text`).
- The fonts of parts of a table style, such as the first row, can only be the 44 that Word numbers itself, among them Calibri, Arial, Times New Roman and Verdana; others are refused (`unsupported-table-part-font`).
- A text edit that would remove a note or comment reference, a drawing anchor, a custom XML mark or one half of a field is refused with a specific `reason`, unless `replaceRange(…, { removeAnchors: true })` asks for it. Cell, row and section marks go with their row, table or `removeBreak()`.
- Obsolete layout and undo caches, and what a file stores in tables that MS-DOC reserves, are dropped by a text change.
- Each edit appends the changed paragraphs to the document stream. Earlier versions of them, including deleted text, stay in the file as unreferenced bytes until `document.compact()`. It keeps unused styles, fonts and names of authors unless you pass `{ dropUnused: true }`. Damaged tables are refused.

### Same as in Word

Checked with Word 16 unless another source is named.

- Drawing objects can stand only in the main text, headers and footers. The format has tables of anchors for these alone (MS-DOC 2.5.6, PlcSpaMom and PlcSpaHdr), and Word refuses an anchor in a note, comment or text box.
- Tracked changes cover text, formatting of characters, paragraphs, rows, cells and pages, and new drawings by their anchor. Merged and split cells, table styles, comments, bookmarks, definitions of styles and moved shapes change without a track.
- Word keeps the look of a table style when it saves a DOC, but drops its name: the table then has the style Table Normal. This package keeps the name.
- For fonts of table style parts outside its own list, Word stores a number that changes with the documents it has open, so the style can show another font next time.
- Content controls do not exist in DOC: Word turns them into plain text when it saves one. Word also removes the custom XML tags of Word 2003 when it opens a file.
- The empty paragraph that closes a story or text box takes no text. Word does not let its user reach it either.
- A file set to remove personal information keeps the author of a new comment until Word saves it; Word then replaces the name.

## Excel (XLS)

- Excel 2 to 95 workbooks are read, with or without a compound file for Excel 2, 3 and 4, and become editable after `upgradeToBiff8()`, which returns a list of what it left out. For Excel 5.0/95 that is VBA macros with an unknown password and single macro lines that cannot be read (see [VBA projects](#vba-projects)), shapes inside charts, pivot tables with calculated fields or items, and damaged objects. For Excel 2, 3 and 4 it is charts, consolidation settings and macros assigned to drawings; workspaces that only list other files are refused.
- `toBiff5()` saves as Excel 5.0/95, and its `lost` names what that format does not hold. JPEG and EMF pictures and the pictures of ActiveX controls need a `convertPicture` callback; without it they are left out. Nothing is written in the formats of Excel 2, 3 and 4.
- Setting a formula does not calculate it. It stores the caller's cached value or 0, and `recalculationRequired` signals stale results until `recalculate()` has calculated every formula. `calculateAutomatically()` does that after every edit that can change a result; each edit then takes the time of a whole calculation. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- `recalculate()` keeps the stored result of a formula it cannot calculate, and of every formula that depends on it, and lists them with a reason. Values that are not in the workbook have to come from the caller: VBA and add-in functions, `CUBE...`, `RTD`, `WEBSERVICE`, `STOCKHISTORY` and parts of `INFO` and `CELL` through `resolver`, and current values of other workbooks through `externalWorkbook`. Without the latter the values that the file keeps are used.
- `FORECAST.ETS`, `.STAT` and `.CONFINT` are calculated for 2 to 10 values with equal steps and no season (seasonality 0, or up to 4 values). There they equalled Excel in every sample. For longer series, possible seasons, gaps in the timeline, and some series of 6 to 10 values that bend strongly, it is not known which smoothing parameters Excel chooses. Those are left to `resolver` with the reason `undocumented-algorithm`.
- `recalculate()` follows English (United States) settings unless `locale` names one of 75 regions or gives the settings. Excel itself was compared through the region codes of `TEXT` only, because the settings of Windows were not changed: separators in text that is read, the date order and the patterns of `DOLLAR` come from Windows' own data for the region. The letters of date formats, such as `TT.MM.JJJJ` in German, are built in for 15 languages; other regions need `formatLetters`. Without `locale` or `dateOrder`, dates such as `"1/2/2020"` in text are not calculated.
- Calculated results agree with Excel 16 except for the last digits of a number, usually from the 13th on. `RATE`, `IRR`, `XIRR`, `YIELD` and the Bessel functions take the same steps and approximations as Excel. In a few cases where these steps find no rate, Excel sometimes shows one all the same (6 of 283 samples of `IRR`, 1 of 400 of `RATE`); such formulas are listed with `no-convergence`.
- Formula text shows only the file name of another workbook, as Excel does while that workbook is open; read with `externalPaths` to see the folder too. A name of another workbook has to be in the file already or be added with `setExternalName`.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- `rows` shows the stored heights. Excel fits every row without a height of its own when it opens the file; `measureRows()` works those heights out before that, and `fitRows()` stores them. It knows the metrics of 18 common fonts from 6 points up; other fonts, wrapped and turned text need a callback, and rows that it cannot measure are returned with a reason. Of 3,784 rows with one line of text, all but 10 had the height of Excel. With the text widths of Excel's own screen, wrapped text agreed in 310 of 320 rows.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets with a list of a SharePoint server cannot be copied and such lists cannot be changed: there was no server to make a file with and to check the copy. Lists fed by an XML map cannot be changed either. A filter by icon is refused with `filter-not-supported` when the icons start at the result of a formula, or when a rule above them stops the others.
- Query tables do not fetch rows: `refreshQueryTable` takes them from the caller. Excel moves the cells below when a query returns more rows; this package refuses with `query-overlaps-cells` or, with `overwrite`, writes over them.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides stay with a string that keeps its text and are dropped with another text; `setPhonetic` sets them.
- A record type outside MS-XLS could hold a position in the file. Edits that move records are refused with `unsupported-pointer-record` when one of its values could be such a position; removing, moving and copying sheets are refused with any such record.
- Removed text and pictures can stay in the file until `document.compact()`. What the workbook still holds remains: stored pivot table data until the table is refreshed, and the contents of embedded files. The change history of a shared workbook and the values kept for links to other workbooks go with the options `changeHistory` and `externalValues`. In an Excel 5.0/95 workbook only the container is cleaned.
- Pivot tables can be created, changed, refreshed and removed, also with the settings of Excel 2007 and later, which are kept. Rules for sorting by one column and conditional formats that belong to a table are not followed: such a table is refused with `pivot-version-not-supported`, or loses these settings with `classic: true`. Of 810 generated tables, 770 were exactly like those of Excel; 14 differed in a value or label, for example `#DIV/0!` where Excel shows 0, or the order of items that tie, and 26 only in borders, alignment, number formats or stored settings.
- Captions of date groups follow English (United States) settings, such as `1-Jan` and `1/1/2020 - 1/30/2020`, unless `locale` is given.
- A pivot table on an external query or another workbook is created and refreshed from rows (`data`) or a workbook (`externalWorkbook`) that the caller supplies: this package opens no other files and makes no connections. Without them only its layout can change. Tables on an OLAP cube were not examined, because there was no cube to test with.
- Excel moves shapes in a chart that it has not saved yet by as much as its plot area differs from the place this package expects. Over 63 charts opened in Excel 16 that was about 1 point in most. It was up to 18 points where long names of bars were wrapped, 11 in a percentage chart with a legend in the corner, and 7 in a 3-D pie chart.
- ActiveX controls of other libraries than Microsoft Forms are added with `insertCustomActiveX` from a class id and state bytes that the caller has, because each control writes its state in a form of its own. Another path for a link to a part of a file needs the name of the part in the new file. Formatting a shape drops the effects that only Excel 2007 and later know. XLS stores only the cells a picture reaches from and to, so sizes in points depend on the column widths of a screen: 96 dpi unless `screenDpi` says otherwise.
- `createXls` starts from the standard palette.
- Sheet protection only binds this package with `enforceProtection`. Sorting and filtering through `setCells` count as changes of cells.

### Same as in Excel

- Bubble, surface and 3-D charts cannot be combined with other types: when one series gets such a type, Excel gives it to all of them.
- The data of the series of a pivot chart belongs to its pivot table. Excel refuses new series, other values and the scatter type.
- Embedded objects and ActiveX controls cannot stand in a chart, and form controls only on chart sheets.
- Formulas are stored without structured references, because the format has no token for them. `setFormula` accepts `Table1[Price]` and stores the cells it means, as Excel does in a `.xls` file. Formulas do not go beyond 65,536 rows and 256 columns.
- Data validation and conditional format formulas refer to other sheets only through a defined name. MS-XLS does not allow direct references, and Excel removes such a rule without a message when it saves the file. Excel also refuses unions, intersections, `A1:INDEX(…)` and array constants there.
- A `.xls` file does not hold the gradient, border and axis settings of data bars that Excel 2010 added.
- Lists have no merged cells, do not overlap and need a data row. A list for a query needs a database as its source.
- Excel 16 does not open Excel 2, 3 and 4 files under its default File Block settings; it opens them after `upgradeToBiff8()`.
- Connectors cannot be attached to groups, only to their members.
- GIF and TIFF pictures are stored as PNG, because XLS has no type for GIF and Excel converts both.
- An Excel 5.0/95 file has 16,384 rows, 255 characters in a cell, one code page and 56 colours, and no merged cells, conditional formats, data validation, hyperlinks or tables.
- Many passwords open the same protected sheet: the file holds only a hash of 16 bits.
- `LET`, `LAMBDA` and the functions that take one cannot be in a `.xls` file. Excel replaces them with `#VALUE!` when it saves one and keeps the last result.
- Formulas do not spill in a `.xls` file: Excel saves such a formula as an array formula of the size it had.
- A circular reference is an error until the workbook allows iteration (`setIteration`).
- `CUBE...` functions, `RTD`, `WEBSERVICE` and `STOCKHISTORY` show what a server returns; the file holds only the last results.
- A pivot table cannot have both groups and calculated items (`pivot-field-is-grouped`), and fields with calculated items take no subtotals of another function (`pivot-calculated-item-with-subtotal`).
- Excel renames date groups by the settings of Windows when it refreshes a table, and lists renamed items last.
- Excel 16 cannot open a `.xls` file again that it saved after refreshing a table with date groups, whether Excel or this package made the table. The files this package writes open. `refreshPivotTable` also repairs a file that Excel left in that state.
- Excel does not refresh a pivot table whose rows came from a program instead of a connection.

## PowerPoint (PPT)

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), and masters a copy of their text styles. Edits to them are refused by default. `ooxmlMirror: 'update'` edits both copies, and `'discard'` drops the copy and with it anything only OOXML can express. With `'update'` these edits are still refused: another shape type or adjustment, ungrouping a group that is kept as a copy, new or merged table cells, a partly transparent pattern, and animations that have a copy. The fallback picture of such a shape stays as it was, so programs that ignore the copy show the old look.
- Objects kept only in an OOXML copy, such as SmartArt, are seen as their fallback picture or group. `shape.ooxmlCopy` says what they are and gives the package; the package is not modelled or drawn.
- An edit is an incremental save, so replaced or deleted content, pictures included, stays in the file until `document.compact()`.
- Replacing text that holds a field or a whole hyperlink or bookmark range needs `removeAnchors: true`.
- `object.replace` keeps the preview picture unless a new one is passed. Controls of other libraries than Microsoft Forms can be added and changed only with state bytes that such a control wrote, because each writes them in a form of its own.
- The picture of a chart or an embedded file is drawn by this package until someone opens it; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
- `editPptSlideText` keeps its original same-length contract; use the document model for other lengths.
- `salvagePptText` is read-only and best-effort. Its `record-scan` mode includes slides from superseded saves; `superseded` marks them where the file still tells.

### PPT export

- **Picture formats** are `png`, `jpg`, `emf`, `wmf`, `dib`, `gif` and `tif`. As in PowerPoint, GIF and TIFF pictures are stored as PNG. SVG sources, and TIFF files with floating-point or Lab colours or with several JPEG strips, must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object. Charts can also be added to the finished file as Excel objects with `slide.addChart`.

### Same as in PowerPoint

Checked with PowerPoint 16.

- Microsoft Graph takes its series from whole rows or whole columns of one sheet, keeps a formula in a title as plain text, and has no custom lengths of error bars. The same holds for its charts in Word.
- Embedded sound is WAV only, and movies can only be linked. When PowerPoint saves embedded MP3, M4A or MP4 media as PPT, only a picture is left.
- Sections and comments of PowerPoint 365 are lost when it saves a PPT file. The older comments, which this package reads and writes, stay.
- A shape inside a group cannot be animated or start an effect. When PowerPoint saves a PPT file, it drops effects on such shapes, and effects that they start move to the main order.
- A table whose cells overlap in both directions is an ordinary group. The name of a table style exists only in the OOXML copy.
- Arcs in a freeform outline are drawn, but PowerPoint turns them into curves when it saves. `shape.path` gives curves and `shape.pathWithArcs` the arcs.
- A gradient of the kind `title` is drawn as a rectangular one. Round gradients have no binary form.
- Pattern fills are drawn correctly but listed as textures.

## Pictures of charts and embedded files

This holds for Word, Excel, PowerPoint and Publisher. `preview` and `setPreview` put a picture of your own in its place.

- An embedded workbook shows its chart or the cells of its window. WordArt, unusual preset shapes and the look of conditional formats are left out of the cells. Other Office files show the picture they carry of themselves. All other files, and linked ones, which are not opened, show a plain icon with their name; Office shows the icon of the program instead.
- Pictures of charts follow the layout of Excel 16. In 64 charts, half of the 1,480 texts were within 0.6 points of their place in Excel's own picture and 90 % within 1.6, in a picture 690 points wide. Charts that Excel 2007 or later never saved have another layout there; it is followed less closely: in 12 such charts 90 % of the texts were within 5.3 points.
- Microsoft Graph places the parts of a chart by rules of its own, which are followed only roughly: its plot area is taller, and it breaks long names in the legend.
- 3-D charts are drawn in perspective with plain shading, without the lights, bevels and materials of Excel 2007 and later. Shadows, glows and transparency are not drawn.
- Chart fills with pictures other than PNG, JPEG and BMP show one colour.

## Visio (VSD)

- The names of deleted pages, masters, styles, shapes and rows, and released sectors, stay in the file until `document.compact()`. In versions 5 and 6 it clears unused bytes and released sectors but keeps every name. It refuses a drawing in which blocks share space and names are left over (`unused-names-in-shared-blocks`) or share a table of pointers in two ways (`shared-or-overlapping-allocation`), and one with a block of an unknown kind that points to the bytes it would clear (`unresolved-pointer`).
- Editing needs binary version 11. Versions 5 and 6 are read only: Visio 16 refuses to open them under its default File Block settings and cannot save them, so an edit could not be verified. `upgradeVsd` converts them to version 11 and lists the losses: a VBA project that is damaged; linked objects and damaged pictures, which become empty frames; a print setup with unequal margins, scales or sheet counts, because no sample shows which value is which; and drawing settings of an unknown kind. Comments in both versions and hyperlinks in version 5 are refused when read, because no sample drawing shows how they are stored. Versions 1 to 4 are not decoded: no documentation or sample with a clear licence was found, and the sample collections of libvisio and Apache POI list no file of them.
- The outer shape of a master cannot be deleted while an instance uses it (`master-shape-in-use`); Visio leaves an empty group there. Shapes inside it can.
- A new `Dynamic connector` master behaves like Visio's own and follows the theme, but it has an icon of this library and no help entry or prompt.
- Containers are resized and moved only by the methods for it, not by moving a member. New headings are plain, without the styles of Visio's gallery. `fitContainer` refuses a turned group that holds members without an outline.
- Some formulas are refused: a currency amount as the result of a cell; the currency code `XXX`; a few time pictures such as `ttttt` and `g`, and times that would round up to midnight; `TEXTWIDTH` and `TEXTHEIGHT` of vertical text; path functions other than `SEGMENTCOUNT` on a polyline row; and some sums and roundings of pairs of units (`unsupported-formula-unit`). `TEXTWIDTH`, `TEXTHEIGHT` and formats of the system need `doc.formulaSettings`. An edit that reaches such a cell refuses, because Visio does not recalculate stored results when it opens a drawing.
- Visio computes the route of a dynamic connector and publishes no rules for it. A route is written where every sample matched Visio, those that were not used to find the rule too. Refused (`glued-connector`, `obstructed-connector`) unless `connectorRouting` is `'simple'`:
  - shapes that overlap, in other styles than right-angled, or that only just overlap;
  - shapes so placed that two routes are nearly as good;
  - glue to connection points other than the middles of the sides and the centre, where the route turns;
  - several shapes in the way that leave no single free lane;
  - lines within 0.25 inch beside another connector, two connectors from one side of a shape where one changes the route of the other, crossings within 0.1 inch of a corner or 0.5 inch of each other, and other settings for line jumps than those of a new page;
  - moves after which Visio may also change a connector that is glued to other shapes: about half of these it leaves alone, and no rule was found;
  - connectors with a path made by hand.
- Moving a shape that no connector is glued to does not change connectors near it. What Visio does then was not measured.
- Child coordinates remain local. Rendering is not verified. See [Visio native validation](./visio-com-native-validation.md).

### Same as in Visio

- Transforms, endpoints and geometry are the stored results of their formulas. Line, fill, text block, character and paragraph formats are resolved through master shapes and styles.
- Drawings have no passwords. Visio has none either: since Visio 2003 it ignores the password of its document protection.
- Cells that came after Visio 2010, such as those for gradients, glow and themes, have no place in version 11. Visio 16 drops them when it saves this version.
- `USERUI` depends on the program that shows the drawing, so it is not calculated.
- Visio also leaves containers and their members where they are when a program, not a person, moves a shape. `FitToContents` does nothing to a turned container.
- A layer of version 5 or 6 without a universal name keeps none in Visio's own conversion too; Visio shows its local name.
- Rounded areas are thousands of times too small, and `INT`, `ROUND` and `TRUNC` of a negative pair of units lose its whole units. These are Visio's results.

## Publisher (PUB)

- Edits write the publication again without removed text and pictures. `document.compact()` does the same without another edit, for leftovers of the program that saved the file.
- In Publisher 98 and 2000 files only text and document properties can be edited in place. `upgradePublisher98` converts them to an editable publication and lists what is lost: kinds of patterns, forms, lines and colours that this library does not know, border art of more than one picture, and proportions of a few adjusted forms. A form that these versions stored as a picture is drawn again from the original inside it. If the picture was moved or scaled after it was saved, its position can be off by the width of the line, and pictures and patterns inside such a drawing are lost. A picture without an original stays a picture.
- `measureText`, `fitText` and `measureRows` work out what Publisher shows from text widths that you supply. In 260 boxes with one font, 220 sizes were the same as in Publisher and the others at most 0.4 points off. Lines are the same only where Publisher divides no words, or where your `hyphenate` function divides them like its dictionaries. Linked frames, columns, vertical text and tables with diagonal cells are refused. Text that runs around another shape is measured as if the shape were not there.
- `frame`, row heights and `fontSizePoints` are stored values until you call these methods; Publisher fits the text again when it opens the file.
- Merging takes records from the caller. This library does not open the list a publication names, and it does not apply its filters and sort order to your records.
- The parts and options of a Design Gallery object can be read and written, but this library does not draw the object again for other options. Bars for web navigation can be moved, ungrouped and deleted, not created.
- Border art takes WMF, PNG, JPEG, GIF, TIFF and BMP pictures; EMF is refused. The art that comes with Publisher can be used only when the publication already stores it, because its pictures are not part of this library.
- The picture of an embedded or linked file is drawn by this package unless you pass one, until someone opens the file; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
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
- Controls of other libraries on a form: RefEdit and nine common controls of Windows (ProgressBar, Slider, ListView, TreeView, StatusBar, TabStrip, Toolbar, ImageList and ImageCombo of MSCOMCTL.OCX) have settings that can be read and changed. Not covered are what these controls hold (images, tabs, buttons, panels, columns and nodes), their fonts and their own mouse pictures. The format of the common controls is not documented; the settings were found by changing each alone in Excel 16, so states of much older versions of the controls are not checked. Of 1,247 random settings written here the controls reported 1,246 as written; the other was a value outside of its limits, which is refused now. Controls of any other library can be placed, named and moved, but their own settings are not read. Only RefEdit can be added: a new common control needs the licence of its maker.
- Controls of other libraries on a sheet or slide need their `Attribute VB_Control` line and reference through `vba.edit` when they are new. For controls of Microsoft Forms this is done here. This package adds no controls to Visio drawings; when a shape with a control is deleted there, its line stays in the module.
- Verifying a signature says whether the project is the one that was signed and whether the key of the certificate signed it. Whether to trust the certificate is left to you: chains, revocation and dates are reported or stored, not judged. An old signature without a time stamp says nothing about when it was made.
- Where a Visio drawing keeps a signature is not known. No specification says it, no signed sample was found, and Visio 16 recognised none in the places that the other formats use. Its `signatures` is always empty, and `sign` refuses with `vba-signature-place-unknown`.
- Macros of Excel 5.0/95 have no source text in the file, only compiled instructions whose format is not documented. Their meaning was worked out from workbooks that hold the same macros in both formats. In 8,828 lines that were held back for the check, 8,747 were equal to the text of Office and 77 differed only in upper and lower case. A line that cannot be read becomes `<<line not read>>`, which the editor does not compile, so that it cannot be overlooked, and `lost` of `upgradeToBiff8()` says that there are such lines. The spaces inside a line follow the rules of the editor. Excel 16 itself did not convert such macros on the computer used for the checks, so its result could not be compared; after the upgrade it opened 100 of 102 workbooks from public collections with their macros, and the upgrade refused the other two because cells outside the macros could not be verified. A workbook whose macros have a password needs it as `macroPassword`.
- The macros of Visio 5 and 6 were checked with three drawings that have a project; no others were found.
- Korean Johab text (code page 1361) equals the table of Windows for every pair of bytes. Excel 16 opened such a project and ran a function of it, but whether the editor shows the Korean letters was not checked, because that needs a Korean Windows.
- `readVbaUserForm` keeps its original scope, single forms without frames, pages or pictures; `readVbaForm` reads all of them.
- Office checks: Excel, Word, PowerPoint and Visio 16 opened projects and forms written here, and their object model reported the expected modules, references, controls and values. Event procedures of new controls ran in Excel, PowerPoint and Word. Two forms with 43 controls of all kinds of Microsoft Forms, and one with 24 filled labels at uneven places, were shown by Excel and compared with the same forms made in its designer: no pixel differed. This was done at one screen resolution, and with the settings used in those forms. Visio shows its macro security notice for a file opened through automation, so a macro was run there only by hand (`scripts/vba-host-acceptance.ps1 -VisioRunMacro`).

### Same as in Office

- The compiled code in front of the source and the `__SRP_*` streams are not decoded. They are undocumented, MS-OVBA requires readers to ignore them and writers to leave them out (2.2.6, 2.3.4.1, 2.3.4.3), and Office compiles the source again when it opens a project without them. A changed project is written that way.
- A changed project loses its digital signature, because it fits only the code that was signed. Office removes it as well.
- Without the password, a project that is locked for viewing cannot be read or changed through the `vba` property, and no function finds out, removes or gets around a password. The lower-level `readVbaProject` still returns the source, because the format does not encrypt it. Passwords have at most 31 characters: Excel cuts a longer one.
- Source, module names, the description and the title of a form can only have characters of the project's code page; Office turns others into question marks, and this package refuses them. Texts of controls can have any character.
- A description or help file name with a line break is written to the dir stream only. Office writes it to the PROJECT stream too, and Excel and Word then report an invalid key when they open the file.
- PowerPoint names the module of a slide after the slide and gives a renamed one its old name back, so it cannot be renamed. Only slides with controls have one. Excel 4 macro sheets and dialog sheets have no module.
- Office rounds the height of a list box to whole lines and lays out the pages of a MultiPage by the height of their tabs when it opens a form, so it can show other values than were written.
- Excel and PowerPoint do not start a control of a sheet or slide whose module lacks its `Attribute VB_Control` line or whose project lacks the reference to its library. Word writes these lines itself when it opens a document.
- `Declare` statements of Excel 5.0/95 macros have no `PtrSafe`, which 64-bit Office demands. They come across as they are and have to be adapted by hand.
- PowerPoint writes the path of a temporary file of Microsoft Forms again into the project when it saves a presentation with forms. The V3 signature covers that path and no longer fitted then in the file that was checked; the other two did.
- Office draws the edges of controls up to 1.25 points away from the stored place. Forms made in its designer show the same.
- Visio names a project it creates after the file; `create` and `createVbaProject` use `VBAProject`, which Visio keeps.
