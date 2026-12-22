# Typed editable legacy documents

The primary API parses a compound file into an editable document class. This
follows the viewer's document/content navigation pattern while retaining opaque
binary bytes rather than pretending the legacy formats have a complete model.

```ts
import {parseOle2, parseDoc, parseXls, parsePpt, parseVsd, parsePub} from '@christophervr/ole2';

const document = parseOle2(bytes); // CFB | DOC | XLS | PPT | VSD | PUB document classes
if (document.kind === 'xls') document.sheets[0]!.cell(1, 0).value = 'Updated';

const ppt = parseOle2<'ppt'>(pptBytes, {expect: 'ppt'});
ppt.slides[0]!.texts[0]!.text = 'Native title updated';
const savedPpt = ppt.serialize();

const doc = parseDoc(docBytes);
doc.paragraphs[0]!.text = 'A longer plain paragraph outside fields.';
const savedDoc = doc.serialize();

const xls = parseXls(xlsBytes);
xls.sheets[0]!.cell(1, 0).value = 'Unicode Ω 日本';
const savedXls = xls.serialize();
```

All six classes extend `Ole2DocumentBase`, which also provides
[`documentProperties`](document-properties.md). DOC, XLS, PPT, VSD and PUB hand out
stable handles for their content; see the [Word](formats/word.md),
[Excel](formats/excel.md), [PowerPoint](formats/powerpoint.md),
[Visio](formats/visio.md) and [Publisher](formats/publisher.md) guides. CFB exposes stream handles by full storage path:
`cfb.stream(['Custom', 'Data']).bytes = replacement`. That edits the container and
does not repair Office record offsets.

## Checked parsing

The generic is a format key (`'cfb' | 'doc' | 'xls' | 'ppt' | 'vsd' | 'pub'`), not a document-class
cast. The overload requires `{expect: K}` for `parseOle2<K>` and validates that
expectation at runtime. Both `parseOle2<'ppt'>(bytes)` and an explicit `'ppt'`
generic combined with `{expect: 'xls'}` fail TypeScript compilation.
`parseDoc`, `parseXls`, `parsePpt`, `parseVsd` and `parsePub` return concrete checked classes.
The union includes `pub` after version 0.17: Publisher 2002 and later files, which used to
come back as `cfb`, are now a `PubDocument`, and exhaustive switches must handle it.

Default parsing returns a union discriminated by the immutable `kind` getter.
Ambiguous root format streams or a malformed or unsupported Office model, or a
protected file without its [password](password-protection.md),
return a `CfbDocument` with explicit `diagnostics` and, when uniquely recognized,
`detectedFormat`. This is container inspection, not successful Office decoding.
Checked Office parsing throws `Ole2DocumentError` instead of returning a false
model, and its subclass `Ole2PasswordError` for a missing or wrong password. `{expect: 'cfb'}` explicitly selects container inspection for any valid
compound file. Invalid CFB allocation/header parsing still throws.

VSD version 11 has a bounded drawing model with editing; versions 5 and 6 have a
read-only one, and `version` tells them apart. `upgradeVsd` converts the older two to
version 11, and `createVsd` makes a new drawing. Other versions give structural inspection only.
PUB has an editable model from Publisher 2002 on. Publisher 98 and 2000 files stay a
`CfbDocument`; read them with `readPublisher98` or convert them with `upgradePublisher98`.

## Mutation and serialization

`capabilities.read`, `.write` and `.limitations` describe the supported surface,
not guaranteed eligibility of a particular target. Setters invoke the bounded
format writers, validate the candidate model and commit only supported changes.
An unsupported mutation throws `UnsupportedOle2EditError` with its reason before
changing bytes, model values, `dirty` or `revision`. A no-op leaves them unchanged.
Success marks `dirty` and increments `revision`. Existing handles observe later
supported edits rather than retaining stale snapshots. DOC character-run handles
are revision snapshots and expire after a successful edit; reacquire `.runs`.

`serialize()` returns a new byte array retaining all opaque data supported by the
underlying preservation strategy. It does not reset dirty state, write a file or
reconstruct unsupported content. A document opened with a password is protected
again unless `serialize({ password: null })` asks otherwise. Input bytes, returned streams, entry CLSIDs and
serialization output cannot alias owned bytes. Inspection snapshots are detached;
only supported model setters edit the document. Protected base methods are
internal adapter hooks, not a supported external mutation API.

| Model | Supported mutations | Main limitations |
| --- | --- | --- |
| DOC | Text of any length in every story; all formatting that is read; create and delete paragraphs, tables, rows, columns, fields, links, sections, pictures, shapes, text boxes, form fields, ActiveX controls, embedded objects, charts, notes, comments, tracked changes and bookmarks | Fields that need page layout are not updated |
| XLS | Cells, formulas and their calculation, rich text, styles, merges, layout, sheets, names, hyperlinks, comments, data validation, conditional formats, pictures, shapes, form and ActiveX controls, embedded and linked objects, charts and pivot tables | BIFF5/7 needs `upgradeToBiff8()` first; pivot tables with settings of Excel 2007 or later need `classic: true` |
| PPT | Text, formatting, shapes, tables, pictures, links, embedded objects, charts, sounds, linked movies, comments, transitions, animations, slides, layouts, notes and master text styles | Shapes with an OOXML copy need an opt-in; movies cannot be embedded |
| VSD v11 | Shapes, pages, text, transforms, geometry, formats, layers, styles, pictures, connections and shape data | Versions 5 and 6 are read only until `upgradeVsd` converts them; some connector routes refuse |
| PUB 2002 and later | Pages, master pages, text, styles, fields, shapes, WordArt, groups, pictures, tables, embedded and linked objects, web form controls, effects, links, colour schemes and page setup | Publisher 98 and 2000 files need `upgradePublisher98`, which drops some formatting |
| CFB | Stream resizing in place; create, delete, rename and move entries by rebuilding | Irregular containers refuse until repaired |

[Limitations](limitations.md) has the complete list, and
[Format coverage](legacy-coverage.md) the native comparisons.

Replaced content can remain in the saved file: PPT keeps it in the earlier save, DOC
as unreferenced bytes, XLS in its string table, VSD in its list of names, and
container resizing releases sectors without erasing them. Do not treat an edit alone
as redaction. `document.compact()`, which every document type has, writes the file
again with only what the document still holds, and clears released sectors and the
space behind the end of streams. It keeps document properties with their preview
picture, passwords, macros and embedded files. It is an edit like any other: it adds
one revision, and a refusal leaves the document as it was.

## Compatibility and migration

The direct accessors of earlier versions (`directBold`, `directFontSizePoints`,
`directUnderline`, `directAlignment`) remain, and now also write values that were
missing or shared. DOC character-run handles expire after an edit; reacquire
`paragraph.runs`. The lower-level functions keep their narrower contracts.

The root `parseOle2` keeps the complete `Ole2File` inspection shape (`entries` and
`getStream`) while returning the document union. `parseCompoundFile` names the
original raw reader. The original `ole2-parser-read` subpath and operation
functions remain compatibility entry points; no existing API was deleted.
New application code should navigate the models rather than assembling operation
helpers. The factory's checked generic never asserts a class from erased types.

The model is a reviewed vertical slice, not complete legacy-format read/write
parity. Native snapshots test declared fields; they do not establish rendering,
all rich runs, media/objects or every unsupported record's semantics.
