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

- Text and formatting of every story can be edited, but these items cannot be created or deleted: text boxes and other drawings, pictures, sections, fields, tables and table columns. Notes, comments, table rows and bookmarks can.
- A text edit that would remove a note or comment reference (use `remove()` on the note or comment), a drawing anchor, a content control mark, one half of a field, or a cell, row or section mark is refused with a specific `reason`. So is text in the empty paragraph that closes a story or text box.
- A row that starts a vertical merge covering other rows cannot be copied or deleted.
- A document with no header story at all gets no first header or footer; empty slots of a document that has one can be filled.
- Fields are not calculated, so Word replaces a stored result when it updates the field.
- One run holds at most 255 bytes of direct formatting and one paragraph about 480 bytes; more is refused.
- Text changes are refused when the file uses a table that MS-DOC reserves, or holds an AutoText (glossary) document. Obsolete layout and undo caches are dropped.
- Edits are not recorded as tracked changes.
- Read-only: cell widths and merging, table styles, list level overrides, custom note marks, drawing and picture properties. A comment that has replies cannot be deleted.
- Adding a comment to a file set to remove personal information keeps the author until Word saves it; Word then replaces the name.
- Each edit appends the changed paragraphs to the document stream; earlier versions of them stay in the file as unreferenced bytes until Word saves it.
- There is no fresh-document writer.

## Excel (XLS)

- Excel 5.0/95 (BIFF5/7) workbooks can be read but not edited: edits throw `biff5-read-only`. Excel 4 and earlier files throw `unsupported-version`.
- Formulas are written but never evaluated. A new formula stores the caller's cached value or 0, and `recalculationRequired` signals stale results. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- Formula text cannot refer to other workbooks, use R1C1 or structured references, or go beyond 65,536 rows and 256 columns.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- Row heights are not fitted to new content. Sheet protection is not enforced.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets of a workbook with a VBA project cannot be removed. They cannot be copied either. Copying also refuses sheets with a query table, a list or form controls linked to cells, and does not copy custom views.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides of an edited string are dropped.
- Workbooks with record types outside MS-XLS refuse edits that move records.
- Comments can be added, changed and removed, but the size, position and text formatting of their boxes cannot be set.
- Data validation and conditional format formulas cannot refer to other sheets. Colour scales, data bars, icon sets and top-10 rules are identified and removable, but not decoded or written. Conditional formats cannot set a number format.
- Shapes other than pictures and charts, pivot tables and VBA are listed as unsupported rather than decoded, and are preserved.
- Charts: trend lines, error bars, data labels, data tables, drop lines, up and down bars and 3-D settings are named in `chart.unsupported` and preserved. Bubble, radar, surface and pie-of-pie charts and combinations of chart types can be edited but not created.
- Pictures in a group can be read and replaced, but not moved or removed on their own. Embedded objects, linked images and the cropping, rotation and colour effects of pictures cannot be created or changed. Picture sizes in points assume the column widths Excel has at 96 dpi, because XLS stores only the cells a picture reaches from and to.
- `createXls` always starts from Arial 10 and the standard palette; the default font of a new workbook cannot be chosen.

## PowerPoint (PPT)

- Shapes saved by newer PowerPoint versions can carry an OOXML copy (`metroBlob`), and masters a copy of their text styles. Edits to them are refused unless the caller opts in with `ooxmlMirror: 'discard'` or `shape.discardOoxmlMirror()`, which drops the copy and with it anything only OOXML can express.
- An edit is an incremental save, so replaced or deleted content stays in the file until `document.compact()`.
- Text cannot replace a field marker (slide number, date), and dropping a hyperlink or bookmark range needs `removeAnchors: true`. Hyperlinks cannot be added.
- `absoluteBounds` cannot be set for shapes inside a rotated or flipped group; set `bounds` in group coordinates instead.
- Gradient, pattern and picture fills are reported by kind; only solid fills can be written.
- Animated shapes cannot be deleted, and slides with embedded, linked or media objects cannot be duplicated.
- New slides are blank and new shapes are text boxes. Pictures can be replaced but not inserted.
- Tables are groups of shapes; charts, embedded objects, animations, transitions and VBA are preserved but not modelled.
- `editPptSlideText` keeps its original same-length contract; use the document model for other lengths.
- `salvagePptText` is read-only and best-effort; its `record-scan` mode can include text from superseded saves.

### PPT export

- **Several slide masters** are written following `[MS-PPT]` but the consecutive ids for masters after the first have not been verified by reopening in PowerPoint. The first id is verified for single-master decks.
- **Picture formats** are `png`, `jpg`, `emf`, `wmf` and `dib`. GIF, TIFF and SVG sources must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI, the only scheme the PPT format has.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object.

## Visio (VSD)

- Binary version 11 only. Earlier versions are not decoded: Visio 16 cannot save them, so there is nothing to verify a reader against.
- Transforms, endpoints and geometry are the stored results of their formulas. Line, fill, text block, character and paragraph formats are resolved through master shapes and styles. User, property, action and connection-point rows are kept but not exposed.
- Shapes, pages, geometry rows, styles, fonts and pictures can be neither added nor removed. Polyline and NURBS point lists are read-only.
- Text can change to any length, but only where a shape stores its own text; text fields can be neither added nor removed. Edited blocks are limited to 8 MiB.
- An edit that reaches a formula with functions other than arithmetic, `SQRT`, `ATAN2` or `GUARD` refuses, because Visio does not recalculate stored results when it opens a drawing.
- Shapes with a glued connector, and glued line ends, cannot be moved or resized: the connector's route is computed by Visio.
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
