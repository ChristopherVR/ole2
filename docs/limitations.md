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

- BIFF8 only; BIFF5 and earlier throw `unsupported-version`.
- Formulas are never evaluated or written. Cached results are retained and `recalculationRequired` signals that the consuming application must recalculate.
- Missing scalar cells can be explicitly created only after a numeric predecessor in a verified existing ROW/DBCELL block, within saved DIMENSIONS and with an existing cell XF. No implicit creation, new rows, blank/formula creation or edits to merged followers. Existing LABELSST strings can become finite numbers, booleans or defined Excel errors; legacy LABEL records and formula string results refuse.
- Records and layouts with unsafe pointer relocation are refused atomically.
- A selected rich string becomes plain text while other shared aliases keep their formatting.
- Charts, pictures, drawings, conditional formatting, data validation, pivot tables and VBA are listed as unsupported rather than decoded. There is no fresh-workbook writer.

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
