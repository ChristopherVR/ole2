# Typed editable legacy documents

The primary API parses a compound file into an editable document class. This
follows the viewer's document/content navigation pattern while retaining opaque
binary bytes rather than pretending the legacy formats have a complete model.

```ts
import {parseOle2, parseDoc, parseXls, parsePpt, parseVsd} from '@christophervr/ole2';

const document = parseOle2(bytes); // CFB | DOC | XLS | PPT | VSD document classes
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

All five classes extend `Ole2DocumentBase`, which also provides
[`documentProperties`](document-properties.md). DOC, XLS, PPT and VSD hand out
stable handles for their content; see the [Word](formats/word.md),
[Excel](formats/excel.md), [PowerPoint](formats/powerpoint.md) and
[Visio](formats/visio.md) guides. CFB exposes stream handles by full storage path:
`cfb.stream(['Custom', 'Data']).bytes = replacement`. That edits the container and
does not repair Office record offsets.

## Checked parsing

The generic is a format key (`'cfb' | 'doc' | 'xls' | 'ppt' | 'vsd'`), not a document-class
cast. The overload requires `{expect: K}` for `parseOle2<K>` and validates that
expectation at runtime. Both `parseOle2<'ppt'>(bytes)` and an explicit `'ppt'`
generic combined with `{expect: 'xls'}` fail TypeScript compilation.
`parseDoc`, `parseXls`, `parsePpt` and `parseVsd` return concrete checked classes.
Adding `vsd` widens the default union; exhaustive switch consumers must handle it.

Default parsing returns a union discriminated by the immutable `kind` getter.
Ambiguous root format streams or a malformed/encrypted/unsupported Office model
return a `CfbDocument` with explicit `diagnostics` and, when uniquely recognized,
`detectedFormat`. This is container inspection, not successful Office decoding.
Checked Office parsing throws `Ole2DocumentError` instead of returning a false
model. `{expect: 'cfb'}` explicitly selects container inspection for any valid
compound file. Invalid CFB allocation/header parsing still throws.

VSD version 11 has a bounded drawing model with editing. Earlier binary versions
remain unsupported for drawing decoding, with structural inspection available.
PUB page models remain unimplemented.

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
reconstruct unsupported content. Input bytes, returned streams, entry CLSIDs and
serialization output cannot alias owned bytes. Inspection snapshots are detached;
only supported model setters edit the document. Protected base methods are
internal adapter hooks, not a supported external mutation API.

| Model | Supported mutations | Main limitations |
| --- | --- | --- |
| DOC | Text of any length in every story; character, paragraph, style, list, section, row and cell formatting; add/remove paragraphs, rows, notes, comments and bookmarks | Drawings, pictures, sections, fields, tables and columns cannot be created or deleted |
| XLS | Any cell in any row; formulas, rich text, styles, merges, layout, sheets, names, hyperlinks, comments, data validation and conditional formats | Formulas are not calculated; BIFF5/7 is read-only; charts, pivot tables and drawings are only preserved |
| PPT | Text of any length, character and paragraph formatting, geometry, fill, line, text boxes, picture replacement, slides, notes and master text styles | Shapes with an OOXML copy need an opt-in; pictures and hyperlinks cannot be inserted |
| VSD v11 | Text of any length, transforms, endpoints, geometry rows, line, fill, text formats and layer switches | Shapes and pages cannot be added or deleted; glued connectors refuse |
| CFB | Stream resizing in place; create, delete, rename and move entries by rebuilding | Irregular containers refuse until repaired |

[Limitations](limitations.md) has the complete list, and
[Format coverage](legacy-coverage.md) the native comparisons.

Replaced content can remain in the saved file: PPT keeps it in the earlier save
until `document.compact()`, DOC keeps old paragraphs as unreferenced bytes until
Word saves the file, and container resizing releases sectors without erasing them.
Do not treat an edit as redaction.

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
