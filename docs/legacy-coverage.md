# Legacy format coverage and validation

This package owns binary legacy Office codecs. Modern OOXML and viewer rendering
remain in their consumer repositories. Container correctness, format parsing,
format writing, existing-file preservation and native application behavior are
separate validation layers.

| Layer/format | Read coverage | Write/edit coverage | Remaining parity gaps |
| --- | --- | --- | --- |
| MS-CFB v3/v4 | Bounded directory, FAT/DIFAT, mini/regular stream reads, 64-bit v4 sizes; typed storage/stream hierarchy | Structural create/delete/rename/move via version-preserving canonical rebuild or in place; clearing of released sectors; reading and editing files of any size in parts; preserving in-place resizing of regular and mini streams in v3 and v4, including external DIFAT growth; irregular containers with the `repair` option; v4 output of any size in parts | Document models of files that do not fit in memory |
| MS-OLEPS properties | SummaryInformation, DocumentSummaryInformation and user-defined properties with every type of the specification; the sound part of damaged streams with `allowDamaged` | Create, change, grow and delete built-in and custom properties of any type, including missing streams; damaged streams with `dropDamaged`; property sets that are a storage, as one set | None known |
| Password protection | XOR, 40-bit RC4 and RC4 CryptoAPI for DOC and XLS; RC4 CryptoAPI for PPT; agile and standard AES for DOCX, XLSX and PPTX packages; certificates, rights management and extensible encryption with keys from the caller | The same schemes, keeping or changing the password; certificates, licences and extensions from the caller | Copies as a web page in files under rights management; no check against a rights management server |
| DOC 97-2003 | Every story, tables, sections, notes, comments, text boxes, fields, bookmarks, lists, styles, pictures; direct and resolved formatting | Text of any length in every story; all formatting that is read; creating and deleting paragraphs, tables, rows, columns, merged cells, fields, links, sections, pictures, shapes, grouped shapes, WordArt, text boxes, form fields, ActiveX controls, embedded objects, charts, notes, comments, tracked changes, smart tags, lists and styles, with all built-in ones; results of fields, tables of contents and indexes; fresh documents | Page layout: page numbers for fields come from a callback; some fields that include a document from inside a table, header, note or text box |
| XLS BIFF8, BIFF5/7 | Cells, formulas, rich text, styles, merges, layout, names, hyperlinks, comments, data validation, conditional formats, pictures, shapes, form and ActiveX controls, embedded and linked objects, charts, pivot tables, external references; lists, query tables, filters, phonetic guides, sheet protection; the same model for the cells of BIFF5/7 and BIFF2-BIFF4 | All of these in any cell or sheet; formula calculation with data tables, circular references, regional settings and other workbooks; sheet copy; row heights; fresh workbooks; BIFF2-BIFF7 after an upgrade to BIFF8; saving as BIFF2-BIFF5 | New pivot tables on OLAP cubes; functions the format cannot store, such as `LET` and `LAMBDA`; lists of a SharePoint server |
| PPT 97-2003 | Slides, masters, notes, shapes with slide coordinates, outline and inline text, direct and inherited formatting, tables, links, pictures, embedded objects, media, transitions and animations; nodes, layout and colours of SmartArt | Creating, editing and deleting all of these (of SmartArt also nodes, layout, colours and style), with charts, sounds, linked movies, motion paths, freeforms and form controls; slide add/move/duplicate/delete; master text styles; fresh presentations; separate neutral WDeck exporter; repair of a damaged save history | The state of ActiveX controls of other libraries than Microsoft Forms, which the caller supplies; the picture of SmartArt in the layouts that are not drawn here; ink and 3-D models; embedded sound other than WAV and embedded movies, which the format cannot hold |
| Binary VSD v11; v2 to v6 read | Pages, shapes, guides, masters, layers, text, all geometry rows, pictures, connections, user, property, action and connection point rows, resolved formats; the same in v2 to v6 except comments and containers | Creating, editing and deleting shapes, pages, geometry, layers, styles, fonts, pictures, connections and rows, with dependent formulas; crossing connectors; containers with headings; fresh drawings; v2 to v6 after an upgrade to v11 | Version 1; some dynamic connector routes |
| PUB 2002 and later; 98 and 2000 read | Pages, masters, layout guides, text and styles, shapes, freeforms, WordArt, groups, pictures, tables, embedded and linked objects, web form controls, HTML fragments, mail merge lists, fields and areas, Design Gallery objects, navigation bars, shapes and phonetic guides in texts, all effects, links and colour schemes; fewer parts in 98 and 2000 | Creating, editing and deleting all of these; merging with records of the caller or a text file, with the stored filters and order; sizes of fitted text and table rows, lines in columns, linked frames and around shapes; other designs of gallery objects; fresh publications; 98 and 2000 text in place, or everything after `upgradePublisher98` | Design Gallery objects with pictures of the gallery, advertisements, mastheads, tables of contents and response forms, other designs of calendars, and options beside the design; connecting to the data source of a merge |
| VBA projects in DOC, XLS, PPT and VSD, and `vbaProject.bin` | Modules, references, project settings, protection, UserForms with every Microsoft Forms control, RefEdit and common controls of Windows, digital signatures and whether they fit, macros of Excel 5.0/95 and Visio 5 and 6 | Creating and removing projects; adding, changing, renaming and removing modules, in step with sheets and slides; creating and editing forms; setting, changing and removing a known password; signing with a key of the caller | New common controls, and rows and nodes that exist only while a form runs; settings of controls of other libraries; trust in certificates; signatures in Visio drawings |

Edits preserve unknown records and streams. PPT shapes with an OOXML `metroBlob`
copy refuse edits unless the caller chooses to edit both copies or to discard that copy. Rebuilding a
container keeps every reachable stream but not physical padding or slack. See
[the v4 preservation scope](cfb-v4-preservation.md). Synthetic CFB checks establish
container correctness, separately from native application comparisons.

The current refusals are listed in [Limitations](limitations.md).

## Independent evidence

The primary API is the checked `parseOle2` document union with concrete format
helpers. Unsupported/ambiguous Office models fall back to an explicit CFB view
with diagnostics in automatic mode; checked expectations reject instead. See
[document models](document-model.md) for mutation, serialization and compatibility
contracts. Container operations and semantic Office models remain distinct.

The regression suite combines supplied binary Office files, generated records,
allocation corruption, directory tree invariants, save-history overrides and
exact unrelated-byte preservation. The packed npm consumer verifies the public
barrel and subpaths independently of the source checkout.

Windows native snapshots are available through
`scripts/native-office-snapshot.ps1` and `scripts/compare-native-snapshots.mjs`.
Word, Excel and PowerPoint 16 were actually launched on Christopher-PC for this
increment. Captured native comparisons passed for DOC paragraph replacement,
DOC modifier preservation, the four-sheet XLS B2 numeric edit, and PPT
`Product Overview` → `Product Snapshot` while retaining captured slide geometry
and notes. Numeric formula caches change only through `recalculate()`.

The next preservation increment independently passed native comparisons for
semantically unchanged DOC/XLS/PPT regular-stream relocation, nested DOC
paragraph growth, Unicode and 24,000-code-unit continued-SST strings, and
rich-string/shared-alias preservation on a later XLS sheet. A repository-owned
PowerPoint fixture covers ASCII and Unicode text edits with reproducible
generation and recorded provenance. Original SST entries and unrelated BIFF
records are retained; BOUNDSHEET/INDEX and ExtSST pointers are updated or the
edit is explicitly refused. Excel formula caches are retained until `recalculate()`.

These snapshots cover the fields listed in
`test/fixtures/NATIVE-VALIDATION.md`; they do not establish complete layout,
rendering, complete run-level style, object or media fidelity. The newer XLS
rich-string case captures individual character fonts; it does not establish
general rich-text editing fidelity. Historical DOC/PPT provenance is
unverified in the manifest; the repository-owned Excel generator is reproducible.
No personal documents, embedded macros or objects are executed.

The next bounded write increment uses repository-owned native fixtures for DOC
paragraph alignment, physical XLS blanks, PPT notes and VSD text. Native Word
center/justify and eight Excel blank-value cases pass normal open/save/reopen
comparisons. PowerPoint ASCII and Unicode notes pass captured comparisons;
native saves regenerate some note shape IDs in both edited and unchanged-save
controls. Visio accepts the production `Hello\n\n` to `World\n\n` text output
and its native save/reopen, with only the captured target text changed. The
0.9.0 corrupt output and historical 0.9.1 safe refusal remain documented in
[the native Visio gate](visio-com-native-validation.md). These cases establish
the declared fields, not rendering, pagination or complete format fidelity.

An additional native fixture exposed an admitted Jello text edit rejected by
Visio in 0.10.0. The 0.10.1 writer preserves exact decoded block length as well
as encoded allocation, without adding decoded padding. Five production text
cases pass native open/save/reopen; edits without a bounded exact fit refuse.
PPT slide/outline text and geometry writes also refuse overlapping live persist
objects and save-history metadata. No-op edits retain bytes and clean state.

The paragraphs above record earlier releases and their then-current refusals.
Since then the general editors for each format were compared with Office 16:
edited files were opened, read back, saved and reopened in Word, Excel,
PowerPoint and Visio. The format guides state what was and was not compared.
The outlines of Visio shapes were also compared with Visio's own export. Other
rendering, other Office versions and original files of versions 2 to 6 of Visio,
which Visio 16 refuses to open by default, were not covered.

## Next engineering priorities

1. Grow a reproducible, licensed corpus, including files saved by the original
   Office 95-2003 applications. Keep unsupported and malformed input explicit.
2. Widen the Publisher corpus: its format has no public specification, so every
   rule here comes from files saved by Publisher.
3. Keep unknown and rarely used parts, such as controls of other libraries in DOC,
   listed until they are modelled.

References: [MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/53989ce4-7b05-4f8d-829b-d08d6148375b),
[MS-DOC](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/ccd7b486-7881-484c-a137-51170af7cc22),
[MS-XLS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/cd03cb5f-ca02-4934-a391-bb674cb8aa06),
[MS-PPT](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/6be79dde-33c1-4c1b-8ccc-4b2301c08662).
