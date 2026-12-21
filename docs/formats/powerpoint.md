# Legacy PowerPoint

*PPT · POWERPOINT 97–2003*

`parsePpt` returns a `PptDocument` with the active slides, masters, notes, shapes, text and pictures. Whatever the model reads it can also edit, apart from the [limits](#limits) below. Unknown records are preserved.

```ts
import { parsePpt } from '@christophervr/ole2';

const document = parsePpt(pptBytes, { ooxmlMirror: 'discard' });
const slide = document.slides[0]!;
const title = slide.shapes.find((shape) => shape.name === 'Title 1')!;

title.text = 'A title of any length';
title.texts[0]!.formatCharacters(0, 7, { bold: true, color: { rgb: 'C00000' }, fontName: 'Georgia' });
title.absoluteBounds = { x: 400, y: 200, width: 4800, height: 640 };
slide.createNotes('Remember to pause here');
slide.duplicate();
const saved = document.serialize();
```

## How edits are saved

An edit appends the changed objects and a new save record, as PowerPoint's own fast save does, so nothing else in the file moves. Repeated edits replace each other instead of piling up. Every edit is built, reparsed and checked before it is committed; a refused edit throws `UnsupportedOle2EditError` and leaves bytes, `dirty`, `revision` and model values unchanged.

Replaced and deleted content stays in the earlier save. Call `document.compact()` to keep only the live objects, for example before sharing a deck after removing a slide.

## Text

`slide.texts`, `shape.texts`, `notes.texts` and `master.texts` hold text wherever the file stores it: in the shape, or in the outline with the shape pointing at it.

- `text.text = value` and `text.replaceText(start, end, value)` accept any length. Paragraphs are separated by `\r`, line breaks are `\v`. Text is widened to UTF-16 when needed, and formatting, language runs, field positions and link ranges move along.
- Field markers cannot be replaced. Removing a hyperlink or bookmark range needs `{ removeAnchors: true }`.
- `shape.text` also works on a shape that has no text yet.

## Formatting

Each value is available as stored (`direct`) and with master and document defaults applied (`effective`). See [PPT formatting](../ppt-character-runs.md).

- `text.runs`, `text.characterFormatAt(position)` and `text.formatCharacters(start, end, change)`: size, bold, italic, underline, shadow, emboss, colour, font and baseline.
- `text.paragraphs` and `text.formatParagraphs(start, end, change)`: alignment, level, line and paragraph spacing, margins, bullets and numbering.
- `null` clears a direct value so it is inherited again.
- `master.textStyle(kind)` and `master.formatTextStyle(kind, level, change)` read and change what slides inherit.

## Shapes

Coordinates are master units, 576 per inch (eight per point).

- `bounds` uses the shape's own coordinate space; `absoluteBounds` and `absoluteRotation` are slide coordinates, also inside groups. Both bounds are writable, as are `rotation`, `flipHorizontal` and `flipVertical`.
- `fill`, `line`, `setFill` and `setLine` cover visibility, solid colour, opacity, width and dash.
- `slide.addTextBox({ bounds, text, name })` and `shape.delete()`. Deleting a shape also removes its connector rules and outline text.

### OOXML copies

PowerPoint 2007 and later can store an OOXML copy next to a shape's binary records (`shape.mirrored`). PowerPoint 16 falls back to the binary records when the copy is gone. By default such shapes refuse edits. With `ooxmlMirror: 'discard'`, or after `shape.discardOoxmlMirror()`, the copy of the edited shape is removed; effects that only OOXML can express are lost with it.

## Slides, masters and pictures

- `slide.moveTo(index)`, `slide.delete()`, `slide.duplicate(index?)`, `document.addSlide({ index, masterId })`, `slide.createNotes(text)`.
- `document.masters` lists main, title, notes and handout masters with their texts, shapes and colour scheme.
- `document.pictures` lists stored pictures with their format, bytes and number of uses. `picture.replace(bytes)` changes every use; `shape.replacePicture(bytes)` changes one. PNG, JPEG, BMP, EMF and placeable WMF are accepted.

## Limits

- Hyperlinks, pictures, tables and charts cannot be inserted. Only solid fills can be written.
- Animated shapes cannot be deleted, and slides with embedded, linked or media objects cannot be duplicated.
- `absoluteBounds` cannot be set inside a rotated or flipped group.
- Charts, embedded objects, animations, transitions and VBA are preserved but not modelled.
- Password-protected presentations need their password: see [Password-protected files](../password-protection.md). Saving one drops its save history.
- The separate `buildPptFile` exporter consumes a neutral WDeck model; source-to-WDeck conversion and rendering remain in the viewer.

## Lower-level functions

`readPptSlideTexts(bytes, limits)`, `editPptSlideText` and the record utilities remain available. Limits are the positive integers `maxRecords`, `maxTextBytes` and `maxSlides`, defaulting to 100,000 records, 16 MiB of text and 10,000 slides. `editPptSlideText` keeps its same-length contract; use the document model for anything else.
