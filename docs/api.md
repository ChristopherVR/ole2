# API

The primary API is `parseOle2` and the concrete `parseDoc`, `parseXls`, `parsePpt`, `parseVsd` and `parsePub` helpers. `createDoc`, `createXls`, `createPpt`, `createVsd` and `createPub` make new files. See [Document models](./formats/models.md) and [Password-protected files](./password-protection.md). This page covers the lower-level functions, which remain available and compatible.

The `ole2-parser-*`, `ole-document-doc-*`, `legacy-excel-*` and `legacy-ppt-*` modules are importable as granular subpaths.

## Format detection and Excel previews

```js
import {
  identifyLegacyOffice,
  readOleXlsGrid,
  writeOleXlsNumericCellEdit,
} from '@christophervr/ole2';

const kind = identifyLegacyOffice(fileBytes); // Uint8Array or ArrayBuffer
const grid = readOleXlsGrid(xlsBytes); // Uint8Array; first worksheet, bounded preview
const edited = writeOleXlsNumericCellEdit(xlsBytes, { row: 0, col: 0, value: 42 });
if (edited === xlsBytes) console.log('This edit was not supported.');
```

Unsupported edits return the exact input byte array; check that result before reporting success.

## Excel

`readXlsWorkbook(xlsBytes)` returns a structured `XlsWorkbook`: sheets, cells, XF styles with fonts, fills, borders and number formats, merges, views, comments, hyperlinks, data validation, conditional formats and names. It throws `XlsReadError` with `code` `'encrypted'`, `'unsupported-version'` (unknown versions and workspaces that only list files) or `'corrupt'`. For a protected file, pass the result of `decryptOfficeDocument(bytes, password)`; see [Password-protected files](./password-protection.md).

Reading calculates nothing: cells carry the cached result Excel saved, and the formula text when every token is understood. `XlsDocument.recalculate(options?)` calculates the formulas of a BIFF8 document and returns `{ calculated, changed, uncalculated }`; see the [Excel guide](formats/excel.md#calculation) for its options, such as `locale`, `resolver` and `externalWorkbook`. `calculateAutomatically(options?)` repeats that after every edit, and `lastCalculation` has the latest result. `XLS_LOCALES` and `xlsLocale(region)` give the built-in regional settings. `parseXls(bytes, { externalPaths })` shows the folders of other workbooks in formula text. `XlsDocument.toBiff5(options?)` returns the workbook as an Excel 5.0/95 file, with a list of what was lost; `codePage` (1252 unless given) sets the text encoding, and `convertPicture` turns pictures into PNG or BMP. `XlsDocument.toBiff(version, options?)` does the same for Excel 2, 3 and 4, with `sheet` for a single worksheet. `readXlsWorkspace(bytes)` lists the files of an Excel 2, 3 or 4 workspace. What this reader does not decode is listed in `unsupported`; `XlsDocument` has the charts, pictures, shapes and controls.

### Numeric edits

```ts
const result = editXlsNumericCell(bytes, { worksheetIndex: 0, row: 1, col: 1, value: 2.75 });
```

Supports existing NUMBER, RK and MULRK cells and returns `status: 'edited'` with `bytes` and `recalculationRequired: true`, or `status: 'unchanged'` with the original bytes and a reason. RK values must be exactly representable. This fixed-length path preserves all other records and compound-file bytes, including nested streams. Formula tokens and saved cached results are retained; nothing is recalculated.

### String edits

`editXlsStringCell` returns an explicit outcome for the existing first-worksheet string editor. Supported string changes retain existing rich shared-string data and UTF-16 characters.

`editXlsPreservedStringCell` is a compatibility editor for existing LABELSST/RK/NUMBER/MULRK cells. It retains original SST/CONTINUE data, neighboring cell records and selected XF, and updates supported workbook pointers. New application code can assign `parseXls(bytes).sheets[0].cell(row, col).value` and call `serialize()`. See [the preservation API guide](./xls-preserved-string-edits.md).

## Pictures

- `convertSvgToEmf(svg, { loadImage })` draws an SVG file as an enhanced metafile, and `isSvg(bytes)` recognises one. See [SVG files](./ppt-export.md#svg-files).

## Containers

- `parseOle2(bytes, { repair: true })`, and the same option of `parseDoc`, `parseXls`, `parsePpt`, `parseVsd` and `parsePub`, rebuilds an irregular container before opening it. `document.repaired` has the report. `resizeCompoundFileStream`, `replaceCompoundFileStream` and `editOleDocumentProperties` take the option too.
- `buildCompoundFileParts(nodes, options)` lays out a compound file and returns `{ size, parts(), partsAsync() }`. A stream is a `Uint8Array` or `{ size, parts() }`. See [CFB compatibility](./cfb-compatibility.md#large-files-in-parts).
- `openCompoundFile(input, { clearReleased })` opens a compound file of any size from a `Blob`, a file handle or `{ size, read, write? }`, and returns a `CompoundFile` whose streams are read and edited in parts. See [CFB compatibility](./cfb-compatibility.md#large-files-in-parts).
- `clearUnusedSectors(bytes)`, `serialize({ clearUnused: true })` and the option `clearReleased` overwrite released sectors with zeros. `CfbDocument.editOptions` also has `inPlace`.
- `readOlePropertySetStorage`, `editOlePropertySetStorage`, `createOlePropertySetStorage`, `listOlePropertySets` and `olePropertySetName` handle property sets that are a storage. See [Document properties](./document-properties.md#property-sets-that-are-a-storage).
- `readOfficeKeyProtection`, `decryptOfficeDocumentWithKeys`, `protectOfficeDocumentWithRights`, `protectOfficeDocumentWithExtension` and `readOfficeDataSpaces` handle files whose key is not a password. See [Password-protected files](./password-protection.md#keys-that-are-not-a-password).
- `readOfficeEncryption`, `decryptOfficeDocument` and `encryptOfficeDocument` also work on encrypted DOCX, XLSX and PPTX files, and take or return the zip package as bytes. See [Password-protected files](./password-protection.md).

## Pictures of files

`drawObjectPicture(source, size?)` draws the picture that stands for an embedded or linked file, as an enhanced metafile (EMF): the cells or the chart of a workbook, a Microsoft Graph chart, the picture an Office file carries of itself, or an icon with a caption and a sign for the kind of file. Cells are shown with their conditional formats, shapes, WordArt and pictures. See [what it leaves out](./limitations.md#pictures-of-charts-and-embedded-files). `source` holds `data`, `path`, `fileName`, `progId`, `chart`, `icon`, `caption` and `dpi`; `size` is in points. `dpi` is the resolution of the screen, 96 when left out: Excel lays out charts that Excel 2007 or later never saved in its pixels. The documents call it for objects added without a `preview`.

## Metadata

```js
import { readLegacyOfficeMetadata, writeLegacyOfficeMetadata } from '@christophervr/ole2';

console.log(readLegacyOfficeMetadata(fileBytes));
const edited = writeLegacyOfficeMetadata(fileBytes, 'title', 'New title');
if (edited === fileBytes) console.log('Unchanged or unsupported edit.');
```

`writeLegacyOfficeMetadata` sets one SummaryInformation text property and adds the property or stream when it is missing. For all built-in and custom properties with their types, use `documentProperties` on a document model, or `readOleDocumentProperties` and `editOleDocumentProperties` on bytes. `readOlePropertySets` and `editOlePropertySets` work on a raw property stream. See [Document properties](./document-properties.md).

## Word

`tryWriteOleDocParagraphEdit(bytes, paragraphIndex, text)` returns either `status: 'edited'` with its strategy or `status: 'rejected'` with the original bytes and a reason. Equal-length plain-text edits retain original runs and character-position tables, including untouched headers and fields elsewhere. Growing edits retain paragraph and first-run formatting.

`DocDocument` also has `updateFields({ layout, include, answer, referenceFormatting })`, `entryFields` and `addEntryField`, `smartTags`, `addSmartTag`, `xmlTags` and `addXmlTag`, `replaceRange(from, to, text, { removeAnchors, removeTables, tidy })`, `addBuiltInStyles({ all })`, `compact({ dropUnused, dropDamaged })`, `serialize({ compact })`, and `controlState` and `setControlState` on its objects. `remove` of rows and tables and `deleteColumn` take `{ removeAnchors }`. The [Word guide](./formats/word.md) shows how they are used.

DOC readers and editors accept optional `OleDocProcessingLimits`. Defaults bound main text to 16,777,216 UTF-16 units and piece/field processing to 65,536 entries before allocation. The document model uses these defaults.

## PowerPoint

`readPptSlideTexts(bytes)` follows the active user-edit/persist directory rather than scanning stale saves. It returns slide ids and outline/inline text atoms. Encrypted input is rejected with `PptTextError.code === 'encrypted'`; decrypt it first with `decryptOfficeDocument`.

```js
import { readPptSlideTexts, editPptSlideText } from '@christophervr/ole2';

const atom = readPptSlideTexts(pptBytes).slides[0].texts[1];
const result = editPptSlideText(pptBytes, {
  slideIndex: 0, textIndex: 1,
  expectedText: atom.text, text: replacement,
});
if (result.status === 'edited') save(result.bytes);
else if (result.status === 'unsupported') console.log(result.reason);
```

The replacement must fit the existing encoding and keep its UTF-16 character count. Paragraph and control characters and field markers must remain at the same offsets. Only the selected text payload changes; unknown records, nested streams, images and save history stay byte-for-byte intact. Outline and inline text are listed separately by storage order. `replacePptSlideText` names a text the same way and takes any length; it saves like the document model.

To create a new deck, use `createPpt` ([PowerPoint](./formats/powerpoint.md#new-presentations)) or, from a neutral model, [PPT export](./ppt-export.md).

For damaged decks that `readPptSlideTexts` refuses, `salvagePptText(bytes)` recovers read-only text, reports which recovery mode it used, and marks slides of superseded saves in `superseded`. `recoverPpt(bytes)` returns a file that opens again when only the save history is damaged. See [CFB compatibility](./cfb-compatibility.md#powerpoint-text-recovery).

## Visio

The [Visio guide](./formats/visio.md) covers `VsdDocument`, its pages and its shapes. The options have types of their own: `VsdNewContainer` and `VsdContainerResize` for containers, `VsdFormulaSettings`, `VsdFormulaLocale`, `VsdTextMeasure` and `VsdTextMeasureRequest` for `doc.formulaSettings`.

## Compound files

`parseCompoundFile(bytes, { strict? })` accepts the safe irregularities that real writers produce and reports them in `warnings`. It provides lookup by name, path (`getStreamByPath`) and directory ID (`getStreamById`). `buildCompoundFile`, `listCompoundFile` and `repairCompoundFile` write nested containers, support add, delete and move round trips, and rebuild damaged files canonically. See [CFB compatibility](./cfb-compatibility.md).

## Container resizing

```ts
const result = resizeCompoundFileStream(bytes, ['ObjectPool', 'Workbook'], replacement);
```

Success returns `{ ok: true, bytes }`; refusal returns `{ ok: false, bytes: originalInput, reason }`. Mini streams may grow, shrink, become empty or move to and from regular allocations, and existing mini IDs, root bytes and directory metadata survive root growth. Allocations are appended unless `reuseReleased` is set, so a smaller payload does not compact the physical file; `compact()` of the document classes rebuilds it. Format-specific callers must update internal Office record offsets and lengths themselves. See [Limitations](./limitations.md#cfb-containers) for the supported layouts.

## VBA projects

Documents parsed with `parseDoc`, `parseXls`, `parsePpt` and `parseVsd` have a `vba` property (`VbaDocument`) for their macros and forms: see [VBA projects](./formats/vba.md). The functions below work on a project by itself.

The [MS-OVBA] codec is exported from the root and from the `@christophervr/ole2/vba` subpath.

```ts
const project = readVbaProject(vbaProjectBin); // or readVbaProject(xlsBytes, { storagePath: ['_VBA_PROJECT_CUR'] })
project.modules.find(module => module.name === 'Module1')!.source += 'Sub Added()\r\nEnd Sub\r\n';
const bytes = writeVbaProject(project);
```

- `readVbaProject(bytes | CfbStorage, { limits?, storagePath? })` reads a project root storage: `vbaProject.bin`, a `.doc` `Macros` storage, an `.xls` `_VBA_PROJECT_CUR` storage, or a `CfbStorage` handle (for example the storage inside a `.ppt` VBA atom once decompressed). It returns the dir stream information, every reference kind, the modules (kind, stream name, flags and source decoded with the project code page), the PROJECT stream properties (lines it does not model are kept verbatim in `extraProperties`), the protection summary and the entries it does not regenerate (designer storages, `PROJECTlk`, unknown streams), which are preserved as opaque bytes. Read-only facts about the input (`hasVbaProjectStream`, the `_VBA_PROJECT` version and `diagnostics`, such as an ignored malformed `PROJECTwm`) are under `project.report`. Each module keeps `originalSource` (code page, text and bytes) so unchanged source is written back byte for byte, also after `structuredClone`. Byte input may come from another realm; any container failure surfaces as `VbaError`.
- `writeVbaProject(project, { reuseOriginal?, majorVersion? })` returns the original bytes when the project is unchanged, and otherwise regenerates the dir stream, the PROJECT and PROJECTwm streams and every module stream (no performance cache, MODULEOFFSET 0), writes a version-independent `_VBA_PROJECT` stream so the host recompiles from source, drops the `__SRP_*` caches and copies preserved entries. `writeVbaProjectNodes(project)` returns the same entries as paths relative to the project storage, for splicing into a `.doc` or `.xls` container; for an unchanged project it returns the entries as read. Writing checks that each module's `Attribute VB_Name` matches its name and that each designer has its storage and a `VBFrame` naming it.
- `createVbaProject({ host, name?, documentModules?, ... })` and `createVbaModule({ kind, name, code?, base? })` create a minimal project and new modules with the headers the VBA editor writes. Excel gets ThisWorkbook and Sheet1, Word and Visio ThisDocument, PowerPoint no document module.
- `renameVbaModule(project, name, newName)` and `removeVbaModule(project, name)` keep a module's name consistent everywhere it appears: `Attribute VB_Name`, the stream name, a designer's root storage and its `VBFrame` `Begin` line, the `[Workspace]` line and, when the last designer goes, the `Package=` lines.
- `compressVbaContainer` and `decompressVbaContainer` implement [MS-OVBA] 2.4.1; the compressor reproduces the specification's examples byte for byte. Its match search stops at the longest possible match and after 256 candidates per position, so hostile input cannot make it quadratic; on rare inputs it can pick a shorter match than an unbounded search, which only changes the size of valid output.
- Reading is bounded by `VbaLimits` (`maxStreamBytes`, `maxTotalBytes`, `maxModules`, `maxReferences`, `maxRecordBytes`, `maxEntries`, `maxDepth`; for PROJECT stream lines `maxRecordBytes` counts decoded characters); malformed input, exceeded limits and invalid models throw `VbaError` with a `code`.
- `project.protection` reports whether the project has a password, is locked for viewing or has protection bits set, from the documented CMG, DPB and GC encoding. `verifyVbaPassword(project, password)` compares a password with the stored hash, and `setVbaProtection(project, { password?, lockForViewing?, currentPassword? })` sets, changes or removes one; a project with a password needs it as `currentPassword`. Nothing finds out or gets around a password that you do not know.
- `readVbaForm(project, name)`, `editVbaForm(project, name, change)` and `createVbaForm(project, form)` read, change and add UserForms with all controls of Microsoft Forms, as `VbaDocument.form`, `editForm` and `addForm` do. `VbaFormEditor` has `set`, `add`, `change`, `move` and `remove`.
- `verifyVbaSignature(project, kind, part, options?)` checks a digital signature, such as `vbaProjectSignature.bin`, against a project, and `signVbaProject(project, kind, signer, options?)` makes that part. `kind` is `legacy`, `agile` or `v3`. Both return promises and use Web Crypto. `VbaDocument.verifySignatures` and `sign` do this for a document.

### Inspecting a simple UserForm

This older reader covers forms without frames, pages and pictures. Use `readVbaForm` for all others.

`readVbaUserForm(project, name)` reads the original [MS-OFORMS control data](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/9c79701a-8c3e-4429-a139-b60ac3a1d50a)
and [MS-OVBA frame](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/76ecef26-5e1c-4729-8074-c76584e25b6b).
The name is case-insensitive. The result is a detached snapshot of the caption, modal setting,
client size and controls, with coordinates in points. It never instantiates controls or executes code.
The original streams stay intact when the project is written.

The reader supports top-level labels, command buttons, text boxes, check boxes,
option buttons, toggle buttons, list boxes, combo boxes, spin buttons and scroll bars.
For [choice controls](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/ab2e4c6e-32b7-4c6a-bc5c-bd5be9d92e81),
inspect the saved group name, selection mode and drop-down style. A three-state
button can have a `null` value. List and combo boxes must use a single unbound
column. Lists populated at run time are outside the saved design. Numeric controls
retain their signed endpoints, even when the minimum exceeds the maximum.
The reader also reports nonempty tags and tips, command defaults, tab stops
and special multiline input settings.

It returns `undefined` for locked projects, missing forms, malformed data or unsupported designs,
including nested or custom controls. It accepts at most 128 controls, a 64 KiB frame
and 1 MiB of site and object data per form. Fonts and visual styling are not reproduced.
