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
- `CfbStorage` and `CfbDocument` create, delete, rename and move entries by rebuilding the container, unless you set `editOptions = { inPlace: true }`, which leaves everything else where it is. See [In-place edits](./cfb-compatibility.md#in-place-edits-and-released-bytes).
- Released sectors keep their old bytes unless you ask for them to be cleared: `clearReleased` for an edit, `serialize({ clearUnused: true })` or `clearUnusedSectors` for a whole file. `compact()` leaves them out. None of these looks for unused bytes inside a stream.
- The models of DOC, XLS, PPT, VSD and PUB work in memory. Only the container functions of `openCompoundFile` and `buildCompoundFileParts` take files and streams of any size.
- An edit through `openCompoundFile` goes straight to the file. A refused edit or a source that fails leaves the old content; a power failure while the allocation tables are being written can damage the file.
- Document properties: a damaged property stream is refused unless you pass `allowDamaged: true`, which reads what is left of it, or `dropDamaged: true`, which edits it and leaves out what cannot be read. See [Document properties](./document-properties.md).
- Encrypted Office files, DOCX, XLSX and PPTX included, open and save with the password you supply. Byte-level functions need `decryptOfficeDocument` first. See [Password-protected files](./password-protection.md).
- Files protected with a certificate, with rights management (IRM) or by an extension open with a key, or a decryption function, that you supply; this package does not contact a rights management server and does not use the certificate store. The copy as a web page that Office 2003 to 2013 could add to a file under rights management is reported (`hasViewerCopy`) but not decrypted; the document itself is. The rights management form follows [MS-OFFCRYPTO] and its example streams; it was not checked against a server. See [Keys that are not a password](./password-protection.md#keys-that-are-not-a-password).

### Same as in Office and Windows

- A v3 file is limited to 2 GiB, as [MS-CFB] 2.9 requires. Use v4 for larger ones.
- Excel 16 can neither write nor open an XLS file with drawings or comments under XOR obfuscation, so that combination is refused. When Excel saves such a file it changes the scheme to RC4 CryptoAPI, and so does `serialize()`.
- Under XOR obfuscation and 40-bit RC4 the embedded objects of a DOC stay readable, as [MS-DOC] 2.2.6 requires. RC4 CryptoAPI encrypts them.
- A property set stream with custom properties holds no arrays, because [MS-OSHARED] 2.3.3.2.3 fixes its version at 0.
- Hosts show some values from elsewhere: Word takes the creation date from the document body.

See [CFB v4 preservation](./cfb-v4-preservation.md) for the tested and refused scenarios.

## Word (DOC)

- `updateFields` needs its options for what is not in the file: `layout` for page numbers, tables of contents and indexes, `include` for other files, `answer` for questions. Without them such fields keep their result and `reason` says why.
- Index entries sort by the rules of 80 languages of Word. An index with entries that need the reading or the strokes of a character is skipped (`unsupported-language`): Chinese in mainland order, headings of Chinese characters in Taiwan and Hong Kong order, Chinese characters in Korean, Hangul in Japanese. In 1,080,024 comparisons of neighbours with Word 0.04 % came out the other way round, all of them single vowel signs of Indian scripts, prevowels of Thai and a few symbols and rare letters.
- Without `measureText` the tab stop after a number in a table of contents is exact for text in Latin letters in 29 common fonts, apart from kerning, which shifts it by up to 2.8 points in some of them. For other fonts and scripts it is an estimate.
- `include` can give INCLUDETEXT a DOC: its text comes in with styles, lists, tables, pictures, fields and bookmarks, as in Word. Notes, comments, floating drawings, embedded objects, ActiveX controls and section breaks do not come along; a field that would need them is skipped (`unsupported-content`, `section-break`). Word brings these along.
- Amounts in words (`\* DollarText`) in Portuguese are skipped: Word 16 crashes on them, so there is nothing to follow.
- The picture of a chart or an embedded file is drawn by this package until its program draws it again; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
- The state of an ActiveX control from another library than Microsoft Forms is bytes that only its library understands: `controlState` reads them and `setControlState` and `addControl({ classId, progId, state, preview })` write what you pass.
- Attributes of smart tags must sort as Windows sorts them, or Word drops the tags. That order is known here for text in Latin, Greek, Cyrillic, kana, Hangul and Chinese characters; other scripts and rarer signs are refused (`unsupported-tag-text`). Windows set to Chinese, Japanese or Korean sorts Chinese characters differently; how Word there takes a file with several such attributes is not checked.
- New attributes of custom XML tags are stored in the only layout Word 16 opens, which differs from MS-DOC. Word 16 removes the tags, so only Word 2003 could show whether it reads the values; that is not checked.
- `replaceRange` keeps drawings anchored at the ends of the range, and comments on text before it, as Word does when its user types over a selection. An edit that would remove another note or comment reference or drawing anchor, a custom XML mark or one half of a field is refused with a specific `reason`, unless `replaceRange(…, { removeAnchors: true })` asks for it. Cell, row and section marks go with their row, table or `removeBreak()`. In 285 random replacements with `removeAnchors: true` 248 gave the text and anchors of Word. The others differ because this package removes exactly the range: Word also tidies spaces when text is deleted and often keeps a paragraph mark at the end of a selection; and because a comment on text that starts exactly at the range, or a comment mark right at its end, can end up on the other side of the new text.
- Obsolete layout and undo caches, and what a file stores in tables that MS-DOC reserves, are dropped by a text change.
- Each edit appends the changed paragraphs to the document stream. Earlier versions of them, including deleted text, stay in the file as unreferenced bytes until `document.compact()`, or `document.serialize({ compact: true })`, which compacts whenever you save. It keeps unused styles, fonts and names of authors unless you pass `{ dropUnused: true }`.
- `compact()` refuses a document with tables outside its table stream. `compact({ dropDamaged: true })` leaves out damaged tables that the text can do without and returns a list of them: bookmarks, ranges and dates of comments, smart tags, document variables, commands, spelling states, print settings, mail merge and the like, and also damaged pictures and settings of form fields. Word 16 opened all 276 files made by damaging 25 such tables in up to six ways and compacting them, with the text unchanged. Damaged text, styles, fonts, notes, fields, sections, lists, text boxes, drawings and custom XML tags still refuse, or stay as they are when only their contents are wrong.

### Same as in Word

Checked with Word 16 unless another source is named.

- Drawing objects can stand only in the main text, headers and footers. The format has tables of anchors for these alone (MS-DOC 2.5.6, PlcSpaMom and PlcSpaHdr), and Word refuses an anchor in a note, comment or text box.
- Tracked changes cover text, formatting of characters, paragraphs, rows, cells and pages, and new and removed drawings by their anchor. Merged and split cells, table styles, comments, bookmarks, definitions of styles and moved shapes change without a track. A comment goes at once when it is deleted; deleting the text with its mark is tracked.
- Columns come and go at once, with their text. What Word tracks is the new width of the table, so rejecting the change does not bring the column back. A new width of a column is tracked in full.
- A table of contents takes headings and entries from the main text, its tables and its text boxes, not from notes, comments, headers and footers. An index also takes those of footnotes and endnotes. An index that stands outside the main text shows the error message of Word.
- Word keeps the look of a table style when it saves a DOC, but drops its name: the table then has the style Table Normal. This package keeps the name.
- The fonts of parts of a table style, such as the first row, can only be the 44 that Word numbers the same way in every session, among them Calibri, Arial, Times New Roman and Verdana. Word numbers all others in the order it meets them: the same file showed Georgia for number 45 when it was opened first, and Tahoma after another document. No number stands for such a font, so Word's own files change their look as well, and this package refuses them (`unsupported-table-part-font`).
- Content controls do not exist in DOC: Word turns them into plain text when it saves one. Word also removes the custom XML tags of Word 2003 when it opens a file.
- The empty paragraph that closes a story or text box takes no text. Word does not let its user reach it either.
- A file set to remove personal information keeps the author of a new comment until Word saves it; Word then replaces the name.

## Excel (XLS)

- Excel 2 to 95 workbooks are read, with or without a compound file for Excel 2, 3 and 4, and become editable after `upgradeToBiff8()`, which returns a list of what it left out. For Excel 5.0/95 that is VBA macros with an unknown password and single macro lines that cannot be read (see [VBA projects](#vba-projects)), pivot tables with calculated fields or items, and damaged objects. For Excel 2, 3 and 4 it is sounds in notes and macros of drawings whose text has no form today, such as those of a file whose name has a control character. A text of a chart that is linked to a cell keeps its last value, but not the link.
- `toBiff5()` saves as Excel 5.0/95, and its `lost` names what that format does not hold. JPEG and EMF pictures and the pictures of ActiveX controls need a `convertPicture` callback; without it they are left out. `toBiff(2)`, `toBiff(3)` and `toBiff(4)` write worksheets for Excel 2, 3 and 4 and also list what is lost: these files get no charts, drawings, pictures, controls or macro sheets, although Excel 2 to 4 had simple ones.
- Setting a formula does not calculate it. It stores the caller's cached value or 0, and `recalculationRequired` signals stale results until `recalculate()` has calculated every formula. `calculateAutomatically()` does that after every edit that can change a result; each edit then takes the time of a whole calculation. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- `recalculate()` keeps the stored result of a formula it cannot calculate, and of every formula that depends on it, and lists them with a reason. Values that are not in the workbook have to come from the caller: VBA and add-in functions, `CUBE...`, `RTD`, `WEBSERVICE`, `STOCKHISTORY` and parts of `INFO` and `CELL` through `resolver`, and current values of other workbooks through `externalWorkbook`. Without the latter the values that the file keeps are used.
- `FORECAST.ETS`, `.STAT` and `.CONFINT` are calculated for 2 to 10 values with equal steps and no season (seasonality 0, or up to 4 values). There they equalled Excel in every sample. For longer series, possible seasons, gaps in the timeline, and some series of 6 to 10 values that bend strongly, it is not known which smoothing parameters Excel chooses. Those are left to `resolver` with the reason `undocumented-algorithm`.
- `recalculate()` follows English (United States) settings unless `locale` names one of 75 regions or gives the settings. Excel itself was compared through the region codes of `TEXT` only, because the settings of Windows were not changed: separators in text that is read, the date order and the patterns of `DOLLAR` come from Windows' own data for the region. The letters of date formats, such as `TT.MM.JJJJ` in German, are built in for 15 languages; other regions need `formatLetters`. Without `locale` or `dateOrder`, dates such as `"1/2/2020"` in text are not calculated.
- Calculated results agree with Excel 16 except for the last digits of a number, usually from the 13th on. `RATE`, `IRR`, `XIRR`, `YIELD` and the Bessel functions take the same steps and approximations as Excel. In a few cases where these steps find no rate, Excel sometimes shows one all the same (6 of 283 samples of `IRR`, 1 of 400 of `RATE`); such formulas are listed with `no-convergence`.
- Formula text shows only the file name of another workbook, as Excel does while that workbook is open; read with `externalPaths` to see the folder too. A name of another workbook has to be in the file already or be added with `setExternalName`.
- `rows` shows the stored heights. Excel fits every row without a height of its own when it opens the file; `measureRows()` works those heights out before that, and `fitRows()` stores them. Single lines are known in 94 fonts and had the height of Excel in all 10,433 rows compared, at 96 and 144 dpi. Wrapped and turned text is known in 15 fonts: 2,360 of 2,371 rows with random fonts, sizes, line breaks and angles agreed, and the others were mostly a few pixels off. Rows in other fonts, with characters outside code page 1252, or with tiny bold text are returned with a reason unless callbacks measure them. Between 96 and 144 dpi, text of 11 pixels is uncertain. When you turn wrapped text in Excel itself, the height also depends on the one before; the height given is the one on opening.
- Lists of a SharePoint server are read, copied with their sheet and changed as MS-XLS describes them; `updateList(name, { source: 'range' })` ends the link. Their rows, columns and header row stay as the server gave them (`list-is-sharepoint`), changed cells are not marked for the server, and the data it sent is not decoded. There was neither a server nor a public file: the test file was made from the specification. Excel 16 opens it and all changed copies, but shows such a list as plain cells without the link. Lists of single cells of an XML map cannot be changed.
- Query tables do not fetch rows: `refreshQueryTable` takes them from the caller and moves the cells around them as Excel does. In 125 refreshes repeated by Excel 16, 101 gave the same sheet, and in none of the others did a value or formula differ. Three differ by less than 0.2 points in the size of a shape, four in the width that Excel shows for columns without one of their own, one in how a name is written, one in where the hidden name of a filter ends and one in the validation of a column beside the query. The other 14 differ in conditional formats: a rule that covers part of the query and looks at other rows through a relative reference is divided by a simpler rule than Excel's. A list with a total row whose query is set to insert whole rows needs enough empty rows below it (`query-overlaps-cells`). Sheets with scenarios, label ranges or published ranges, and form controls in rows that are deleted, are refused.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides stay with a string that keeps its text and are dropped with another text; `setPhonetic` sets them.
- Some record types outside MS-XLS, up to 0x10ff the 43 that Excel 16 reads without a known meaning and all above, could hold a position in the file. Edits that move records are refused with `unsupported-pointer-record` when one of their values could be such a position; removing, moving and copying sheets are refused with any such record. In 427 public workbooks with undocumented records only 5 damaged ones are still refused.
- Removed text and pictures can stay in the file until `document.compact()`. What the workbook still holds remains: stored pivot table data until the table is refreshed, and the contents of embedded files. The change history of a shared workbook and the values kept for links to other workbooks go with the options `changeHistory` and `externalValues`. Links that are calculated afterwards without the other workbook give `#REF!`. In workbooks of Excel 4.0 and earlier `externalValues` is refused.
- Pivot tables can be created, changed, refreshed and removed, also with the settings of Excel 2007 and later, which are kept. Rules for sorting by one column and conditional formats that belong to a table are not followed: such a table is refused with `pivot-version-not-supported`, or loses these settings with `classic: true`. Of 810 generated tables, 770 were exactly like those of Excel; 14 differed in a value or label, for example `#DIV/0!` where Excel shows 0, or the order of items that tie, and 26 only in borders, alignment, number formats or stored settings.
- Captions of date groups follow English (United States) settings, such as `1-Jan` and `1/1/2020 - 1/30/2020`, unless `locale` is given.
- A pivot table on an external query or another workbook is created and refreshed from rows (`data`) or a workbook (`externalWorkbook`) that the caller supplies: this package opens no other files and makes no connections. Without them only its layout can change. Tables on an OLAP cube were not examined, because there was no cube to test with.
- Excel moves shapes in a chart that it has not saved yet by as much as its plot area differs from the place this package expects. In 98 generated charts that were not used to find the rules, this was 1.2 points or less in half of them, 1.7 in three quarters and 4.5 in 90 %. It was 0.9 points at most in 3-D column and bar charts and 1.4 to 5 in 3-D pies. The largest shift was 57 points. Large shifts come from radar charts with long names and from area and bar charts with long names beside a legend.
- ActiveX controls of other libraries than Microsoft Forms are added with `insertCustomActiveX` from a class id and state bytes that the caller has, because each control writes its state in a form of its own. Formatting a shape keeps effects such as a glow, which only Excel 2007 and later know, except when the shape becomes one that Excel draws as a freeform (heart, arc, trapezoid and others), for WordArt of Excel 2003, for a shape inside a group that has a copy of its own, and in a file that Excel 2003 or older saved last. A hidden fill or line then loses its details. XLS stores only the cells a picture reaches from and to, so sizes in points depend on the column widths of a screen: 96 dpi unless `screenDpi` says otherwise.
- Sheet protection only binds this package with `enforceProtection`.

### Same as in Excel

- Bubble, surface and 3-D charts cannot be combined with other types: when one series gets such a type, Excel gives it to all of them.
- The data of the series of a pivot chart belongs to its pivot table. Excel refuses new series, other values and the scatter type.
- Embedded objects and ActiveX controls cannot stand in a chart, and form controls only on chart sheets.
- Formulas are stored without structured references, because the format has no token for them. `setFormula` accepts `Table1[Price]` and stores the cells it means, as Excel does in a `.xls` file. Formulas do not go beyond 65,536 rows and 256 columns.
- Data validation and conditional format formulas refer to other sheets only through a defined name. MS-XLS does not allow direct references, and Excel removes such a rule without a message when it saves the file. Excel also refuses unions, intersections, `A1:INDEX(…)` and array constants there.
- A `.xls` file does not hold the gradient, border and axis settings of data bars that Excel 2010 added.
- Lists have no merged cells, do not overlap and need a data row. A list for a query needs a database as its source.
- Excel 16 does not open Excel 2, 3 and 4 files under its default File Block settings; it opens them after `upgradeToBiff8()`. It cannot save these formats itself.
- Files of Excel 2 and 3 have one worksheet. A formula with a function of a later version, or with cells of another sheet there, becomes its result. Excel 16 shows the sheets of an Excel 4 workbook in the standard colours, whatever palette they have.
- A workspace of Excel 2, 3 or 4 has no cells. It lists files, which Excel opens; `readXlsWorkspace()` returns their names.
- Excel 16 refuses an Excel 5.0/95 file with a damaged object as a whole. `upgradeToBiff8()` leaves the object out, names it and keeps the rest. A shape whose name alone is damaged is kept without it, as in Excel.
- Connectors cannot be attached to groups, only to their members.
- Part of an array formula or data table cannot change on its own. Excel drops a value for one of its cells or shows an error; this package always reports it.
- A value for a hidden cell of a merged range is dropped by Excel without a message. Here such a cell accepts only `null`.
- Renaming a sheet changes formulas and names, but not the name inside text: `INDIRECT` arguments, `HYPERLINK` formulas and the locations of hyperlinks on cells and shapes keep the old one.
- Another path for a link to a part of a file needs the name of the part in the new file, or `part: null`. Excel's own `ChangeLink` fails without one.
- Locked cells of a protected sheet cannot be sorted, even with the permission `sort`.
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

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), masters a copy of their text styles, and slides one of their animations. Edits to them are refused by default. `ooxmlMirror: 'update'` edits both copies, and `'discard'` drops the copy and with it anything only OOXML can express.
- With `'update'` the picture that other programs show is drawn again. It differs from PowerPoint's own by 1 to 3 of 255 on average for most fills, lines and effects, by up to 5 for soft edges, and by up to 11 for dashes, patterns and round gradients that start in a corner. Shapes with bevels, a 3-D rotation, arrowheads, compound or custom dashed lines, a few presets, or text that only the picture shows keep the old picture unless the option `fallbackPicture` gives one. Members of an ungrouped 3-D group are shown flat there.
- SmartArt has a model of its nodes, layout, style and colours, and node texts can be changed. Nodes cannot be added, moved or removed, nor the layout changed. PowerPoint lays the graphic out itself; the drawn picture for other programs keeps the old places, and leaves out shadows, bevels and pictures. Ink and 3-D models in a copy are seen as their picture; `shape.ooxmlCopy` gives the package.
- An edit is an incremental save, so replaced or deleted content, pictures included, stays in the file until `document.compact()`.
- Table cells that lie on top of each other are read as PowerPoint reads them when what is left of each cell is a rectangle with its first square (234 of 234 random tables). Others are refused, because no rule was found.
- Replaced text keeps the fields, hyperlinks and bookmarks of the words it shares with the old text. If no word is left for one of them, the edit needs `removeAnchors: true`.
- `object.replace` keeps the preview picture unless a new one is passed. Controls of other libraries than Microsoft Forms can be added and changed only with state bytes that such a control wrote, because each writes them in a form of its own.
- The picture of a chart or an embedded file is drawn by this package until someone opens it; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
- `recoverPpt` repairs a damaged save history as long as one complete save or the lists of objects are left. Otherwise `salvagePptText` gives the text, read-only and best-effort. Its `record-scan` mode includes slides from superseded saves; `superseded` marks them where the file still tells.

### PPT export

- **Picture formats** are `png`, `jpg`, `emf`, `wmf`, `dib`, `gif`, `tif` and `svg`. SVG files are stored as EMF. A metafile has no filters, blend modes or masks of several colours, so SVG files with these are refused, as are text along a path, vertical text, overlapping translucent parts in a translucent group, `foreignObject`, and the other cases in [SVG files](./ppt-export.md#svg-files). The error names the reason. Text keeps its letters and is drawn with the font of the reader, without kerning; animations and scripts are ignored.
- **Media**: embedded sound is written as WAV. Movies and other sounds are linked, as the format cannot hold them.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: ink and 3-D models have no binary record. Callers write a preview picture and can attach the OOXML as a `metroBlob`, so that PowerPoint 2007 and later open the native object. Charts are written as Excel objects and SmartArt with a drawn picture; both can carry the OOXML too. The OOXML itself comes from the caller.

### Same as in PowerPoint

Checked with PowerPoint 16.

- GIF and TIFF pictures are stored as PNG. TIFF files with 64-bit offsets (BigTIFF), with WebP inside or with a transparency mask instead of an image are not converted; PowerPoint does not show them either.
- Microsoft Graph takes its series from whole rows or whole columns of one sheet, keeps a formula in a title as plain text, and has no custom lengths of error bars. The same holds for its charts in Word.
- Embedded sound is WAV only, and movies can only be linked. When PowerPoint saves embedded MP3, M4A or MP4 media as PPT, only a picture is left. Its charts become Excel objects.
- Sections and comments of PowerPoint 365 are lost when it saves a PPT file. The older comments, which this package reads and writes, stay.
- A shape inside a group cannot be animated: PowerPoint drops such effects when it opens the file. When it groups shapes, it drops their effects and moves those they start to the main order; this package refuses to group them. A member can start an effect that is added later.
- A table whose cells need more rows than it was saved with is an ordinary group. The name of a table style exists only in the OOXML copy.
- Arcs in a freeform outline are drawn, but PowerPoint turns them into curves when it saves. `shape.path` gives curves and `shape.pathWithArcs` the arcs.
- A gradient of the kind `title` is drawn as a rectangular one. Round gradients have no binary form and need an OOXML copy.
- Pattern fills without an OOXML copy are drawn correctly but listed as textures, and drawn opaque and darker when they are partly transparent.

## Pictures of charts and embedded files

This holds for Word, Excel, PowerPoint and Publisher. `preview` and `setPreview` put a picture of your own in its place.

- An embedded workbook shows its chart or the cells of its window, with shapes, WordArt, pictures and conditional formats. The outlines of 136 preset shapes were compared with what Excel 16 prints: half were within 0.6 points at their farthest place, and 90 % within 1.4. The rules of conditional formats marked the same cells as Excel's sheets in about 70 generated columns. Not drawn are shadows, 3-D effects and picture or texture fills of shapes (they show one colour), and changed brightness, contrast or colour of pictures. Letters at the tight ends of ring-shaped WordArt are not bent. Curved arrows can look different when their adjustments lie outside what their handles allow. The icons of icon sets are drawn by this package and look different from those of Excel. A rule is left out when its formula cannot be calculated, for example because it uses `RAND` or a macro.
- Other Office files show the picture they carry of themselves. All other files, and linked ones, which are not opened, show an icon with their name. It has a sign for the kind of file, by its extension; Office shows the icon of the installed program instead.
- Pictures of charts follow the layout of Excel 16. In 64 charts, half of the 1,480 texts were within 0.6 points of their place in Excel's own picture and 90 % within 1.6, in a picture 690 points wide.
- Charts that Excel 2007 or later never saved have another layout there. It was measured on generated charts, and checked on 90 others. Distances in points:

  | Charts | Plot area: half, 90 % | Texts: half, 90 % |
  | --- | --- | --- |
  | 40 flat charts with axes | 1.2, 18.7 | 0.6, 6.7 |
  | 22 pie and doughnut charts | 0.9, 2.0 | 0.7, 1.7 |
  | 17 3-D charts with axes | 9.0, 59.6 | 3.3, 33.4 |
  | 11 radar charts | 12.6, 36.3 | 1.1, 28.6 |

  Still different are radar and 3-D charts with long names, area and bar charts with long names beside a legend, and when Excel turns or shortens the names of an axis.
- The layout of Microsoft Graph was measured in the same way. In 36 charts kept for the check the worst edge of the plot area was 1.9 points off in half of them, 3.6 in 90 % and 19 at most. 3-D column charts were not checked, because Graph does not tell where their plot area is. Charts so small that Graph uses letters of 5 points can differ.
- Shadows, glows, soft edges, bevels, materials, lights and transparency of Excel 2007 and later are drawn, close to Excel but not equal to it. Bevelled blocks of 3-D charts always have round edges without Excel's small highlights. Glow and blurred shadows of text are simplified. A see-through chart area is mixed with white. Reflections, bevels of the lower edge and the 3-D rotation of flat shapes are not drawn. Very large effects are left out, so that a picture never needs more than a million blended pixels.
- Metafiles that fill a chart or lie on a sheet are drawn without raster operations other than copies, clip regions that are not rectangles, colour tables and EMF+ records.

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
- In Publisher 98 and 2000 files only text and document properties can be edited in place. For everything else `upgradePublisher98` converts the file to an editable publication and lists what is lost. All patterns, forms, colours, lines and side lines, cell fills, stored drawings and border art of several pictures come out as Publisher 16 opens them. The list then names damaged border art and crop values, colours with a mark that Publisher opens no file with, and pictures of embedded files, which Publisher draws again.
- `measureText`, `fitText` and `measureRows` work out what Publisher shows from text widths that you supply. Lines are the same only where Publisher divides no words, or where your `hyphenate` function divides them like its dictionaries. Of 100 boxes with fitted text that wraps, 98 had Publisher's size and 2 were 0.1 points off. Of 498 boxes whose lines end at line breaks, 418 had the same size; most of the others are 0.1 points off, and some with sizes above 300 points up to 3 percent. Lines around another shape were the same on 297 of 312 pages; on most of the others a line that fits by less than 0.2 points broke elsewhere. One freeform was off by 2 points, and one diamond took one line more.
- These methods refuse fitted text in columns, text with shapes, phonetic guides or horizontal text in vertical text in it, text around shapes in a turned frame, and text that follows the outline of a form whose outline this library does not know.
- `frame`, row heights and `fontSizePoints` are stored values until you call these methods; Publisher fits the text again when it opens the file.
- Merging takes records from the caller or, with `readMergeList`, from a text file whose bytes you supply. This library does not open the list a publication names, and does not read databases and workbooks as lists. The filters and the sort order are applied when you ask for it. The publication does not store the types of columns, so you state which ones hold numbers or dates. Records that someone unticked one by one in Publisher are not left out.
- `shape.setDesign` draws logos, dots, boxes, barbells and coupons of the Design Gallery again in another design. Other objects, and options beside the design, keep their looks: `setDesignObject` changes only the record. Calendars can show another month, not take another design. Of 143 changes, each compared with Publisher in 3 sizes, 135 were the same; the only difference in the other 8 is the height of an invisible ground behind dots 3 and 4, by 2 percent.
- Bars for web navigation are drawn and stored as Publisher does. A bar whose links follow the pages of the publication by themselves can be read; new bars keep the links you give them.
- Border art takes WMF, EMF, SVG, PNG, JPEG, GIF, TIFF and BMP pictures. EMF and SVG pictures with parts that WMF has no counterpart for, such as gradients and cut-outs that are not rectangles, are refused with a reason. The art that comes with Publisher can be used only when a publication already stores it (`borderArtPictures` takes it from there), because its pictures are not part of this library.
- The picture of an embedded or linked file is drawn by this package unless you pass one, until someone opens the file; see [Pictures of charts and embedded files](#pictures-of-charts-and-embedded-files).
- Barcodes and the sample texts of wizards are not named in `text.fields`; Publisher refuses to make a barcode through automation, so there was none to read. Shapes, phonetic guides, horizontal text in vertical text, page numbers, dates, merge fields and links can be read and written.
- A shape that is put in a text must be a shape, text box, picture or line of its own. Tables, groups and linked frames are refused.

### Same as in Publisher

Checked with Publisher 16.

- Links in a text never overlap. A link that covers another one replaces it, and Publisher refuses one that covers part of another. A page number, date or merge field inside a link becomes plain text.
- Only a merged cell can be split. Merging cells with a diagonal joins their texts, and splitting gives every part the fill.
- Layout guides make at most 256 columns and 256 rows; Publisher refuses 257.
- Publisher's automation interface refuses to change the options of a Design Gallery object that is already on a page, so `setDesign` was compared with new objects.
- A copy of a page keeps the button that a navigation bar shows as chosen. A publication for printing has no navigation bars; Publisher removes them from one.
- A publication has one merge list and one merge area; on a copied page the area becomes a plain group. All submit buttons of a page share the form settings.
- Publisher draws border art only from WMF pictures: any other picture that is stored as it is gives an empty border. This library therefore wraps pictures in a WMF. Border art is drawn square and on white, also where the picture is transparent.
- Text that shrinks on overflow stops at 40 percent of its size and then runs out of the frame. A table row grows with its text, and the stored height stays as it was.
- Publisher shows a security notice ("Some active content has been disabled") when it opens a publication with embedded or linked files. This also happens with files it made. With macros disabled it opens a publication with a file embedded here, and keeps that file when it saves.
- Names of text styles have at most 31 characters. When Publisher saves a style that is based on another style, it can drop the RGB font colour of that style, also from styles it made.
- `frame` counts from the corner of the page, also on both halves of a two-page master. Publisher's automation interface reports shapes there from another origin, half a page away: to the left on the left half and to the right on the right half.
- Publisher 98 and 2000 store only that a shape has a shadow, so an upgraded shape gets Publisher's usual one. Merge fields are plain text in these formats. Publisher removes a link without a preview when it saves in these formats, so it cannot be brought back.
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
