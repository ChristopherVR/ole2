# Limitations

This is the single place that lists what the package does not support. The README intentionally does not repeat it. This is a codec library, not a complete legacy Office renderer, and format detection alone does not imply that content is parsed or editable.

General rules:

- An unsupported edit throws `UnsupportedOle2EditError` from the document model, or returns the original bytes / a `rejected` or `unchanged` status from the lower-level functions. Check the result before reporting success.
- Capabilities describe an editing surface, not the eligibility of every target; a specific cell, shape or paragraph can still be refused.
- Processing is bounded by input, decoded-size, depth and record budgets. Input beyond a budget is refused rather than partially processed.
- Internal Office record offsets are not repaired by container-level stream edits.

For the per-format coverage table and the validation behind it, see [Format coverage](./legacy-coverage.md).

## CFB containers

- Supported resize layouts: v3 containers with 512-byte sectors and at most 109 header-listed FAT sectors, and v4 regular streams with 4096-byte sectors.
- Reading accepts only irregularities that cannot change stream bytes; see [CFB compatibility](./cfb-compatibility.md). In-place edits refuse irregular containers until they are rebuilt with `repairCompoundFile`.
- `CfbStorage` and `CfbDocument` structural operations create, recursively delete, rename and move entries by rebuilding canonical allocation using the original v3/v4 version. They retain reachable stream contents and supported metadata, not physical layout, padding or slack. Irregular containers and incorrect v4 directory-sector counts are refused.
- Not supported in place: creating new storage entries, external DIFAT expansion, variable-length v4 mini-stream edits and v4 mini/regular transitions, and high 64-bit stream sizes.
- Allocations are appended, so shrinking a stream does not compact the file.
- Only existing SummaryInformation text properties can be edited, and only when the value fits its slot. Creating or expanding properties and full property-set models are not supported.

See [CFB v4 preservation](./cfb-v4-preservation.md) for the tested and refused scenarios.

## Word (DOC)

- Only main-body paragraphs and a bounded direct-formatting slice (bold, italic, font size, underline, paragraph alignment) are modeled.
- No style resolution and no new formatting records.
- No paragraph insertion or removal and no embedded paragraph breaks.
- Edits inside field code or result ranges and other CP-dependent structures are refused; tables, objects and other stories have no editable model.
- Mirrored alignment admits only direction-independent center and justify.
- There is no fresh-document writer.

## Excel (XLS)

- Excel 5.0/95 (BIFF5/7) workbooks can be read but not edited: edits throw `biff5-read-only`. Excel 4 and earlier files throw `unsupported-version`.
- Formulas are written but never evaluated. A new formula stores the caller's cached value or 0, and `recalculationRequired` signals stale results. `requestRecalculation()` marks the file so that Excel recalculates it on opening; edits through the general path set this mark themselves.
- Formula text cannot refer to other workbooks, use R1C1 or structured references, or go beyond 65,536 rows and 256 columns.
- Part of an array formula or data table cannot change on its own, and hidden cells of a merged range accept only `null`.
- Row heights are not fitted to new content. Sheet protection is not enforced.
- Renaming a sheet does not change its name inside text, such as `INDIRECT` arguments and internal hyperlink locations.
- Sheets of a workbook with a VBA project cannot be removed. Added sheets are empty; there is no sheet copy.
- Assigning a string to a rich text cell removes its runs; `setRichText` sets them. Phonetic guides of an edited string are dropped.
- Workbooks with record types outside MS-XLS refuse edits that move records.
- Comments can be added, changed and removed, but the size, position and text formatting of their boxes cannot be set.
- Data validation and conditional format formulas cannot refer to other sheets. Colour scales, data bars, icon sets and top-10 rules are identified and removable, but not decoded or written. Conditional formats cannot set a number format.
- Charts, pictures, drawings, pivot tables and VBA are listed as unsupported rather than decoded, and are preserved. There is no fresh-workbook writer.

## PowerPoint (PPT)

- Text edits keep the UTF-16 length, original encoding and control/field marker positions; arbitrary growth is not supported.
- Slides with an OOXML `metroBlob` mirror, and physical text atoms shared by several active slide positions, are refused.
- Shape geometry edits cover only unmirrored top-level small-anchor rectangles and text boxes. Shared, grouped, inherited, rotated or flipped geometry is refused.
- Direct character runs are read-only apart from existing inline text-box font sizes; there is no style insertion, run splitting or inheritance resolution.
- Notes fields, rich-run changes and note creation are refused. Outline-to-shape text references can stay unresolved, and group/child coordinates remain local.
- Encrypted files cannot produce a model.
- `salvagePptText` is read-only and best-effort; its `record-scan` mode can include text from superseded saves.
- Layout, masters, pictures and animations are not decoded into an editable presentation model.

### PPT export

- **Several slide masters** are written following `[MS-PPT]` but the consecutive ids for masters after the first have not been verified by reopening in PowerPoint. The first id is verified for single-master decks.
- **Picture formats** are `png`, `jpg`, `emf`, `wmf` and `dib`. GIF, TIFF and SVG sources must be converted by the caller first.
- **Media**: embedded sound is written as a playable WAV. The model has no video record, so video and non-WAV audio should be passed as their poster picture.
- **Encryption** uses RC4 CryptoAPI only; the pre-CryptoAPI Office 95 scheme is not written.
- **Modern-only content**: charts, SmartArt, ink and 3D models have no binary record of their own. Callers write a preview picture and can attach the element's OOXML as a `metroBlob` so PowerPoint 2007+ reopens it as the native object.

## Visio (VSD)

- Binary version 11 only. Earlier versions are not decoded.
- Pages, shapes, stored transforms, UTF-16 text and move/line geometry are read. Styles, masters, general ShapeSheet and formula evaluation, rich text, embedded content, complex geometry and general drawing reconstruction are not.
- Text edits must fit the original allocation and exact decoded length. Insufficient capacity or work budgets refuse.
- Transform edits need an exclusive top-level literal transform with understood unit tags and no parent or master dependency. Literal path points are not rescaled when transform dimensions change.
- Child coordinates remain local and inherited rendering is unresolved.
- Native transform, rendering and complete round-trip parity are unverified. See [Visio native validation](./visio-com-native-validation.md).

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
