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
document.addSlide().createNotes('Remember to pause here');
slide.duplicate();
const saved = document.serialize();
```

## How edits are saved

An edit appends the changed objects and a new save record, as PowerPoint's own fast save does, so nothing else in the file moves. Repeated edits replace each other instead of piling up. Every edit is built, reparsed and checked before it is committed; a refused edit throws `UnsupportedOle2EditError` and leaves bytes, `dirty`, `revision` and model values unchanged.

Replaced and deleted content stays in the earlier save. Call `document.compact()` to keep only the live objects, for example before sharing a deck after removing a slide.

## Text

`slide.texts`, `shape.texts`, `notes.texts` and `master.texts` hold text wherever the file stores it: in the shape, or in the outline with the shape pointing at it.

- `text.text = value` and `text.replaceText(start, end, value)` accept any length. Paragraphs are separated by `\r`, line breaks are `\v`. Text is widened to UTF-16 when needed, and formatting, language runs, field positions and link ranges move along.
- Replacing text that holds a field, or a whole hyperlink or bookmark range, needs `{ removeAnchors: true }`.
- `shape.text` also works on a shape that has no text yet.

### Links and fields

```ts
const box = slide.addTextBox({ bounds: { x: 320, y: 2400, width: 3200, height: 320 }, text: 'See the site. Page ' });
const text = box.texts[0]!;
text.setLink(8, 12, { type: 'url', url: 'https://example.com/#news', tooltip: 'Opens the news page' });
text.insertField(19, { kind: 'slideNumber' });
box.setLink({ type: 'action', action: 'nextSlide' }, 'hover');
slide.setHeaderFooter({ slideNumber: true, footer: 'Internal', date: { format: 2 } });
```

- `text.links` and `text.setLink(start, end, link, trigger?)` work on ranges; `shape.link`, `shape.hoverLink` and `shape.setLink(link, trigger?)` on whole shapes. Link types are `url`, `email`, `file`, `slide`, `action` (next, previous, first, last, last viewed, end show), `program`, `macro` and `customShow`. Pass `undefined` to remove a link.
- `text.fields`, `insertField`, `replaceField` and `removeField` handle slide numbers, dates, headers and footers. A field stands for the single character at its position. A `date` takes one of PowerPoint's formats (0 to 13), a `formattedDate` its own pattern.
- `slide.headerFooter` and `slide.setHeaderFooter(change)` turn the slide's date, number and footer on or off. If the master does not draw an item itself, its placeholder is copied to the slide, as newer PowerPoint versions do.

### Tables

```ts
const grid = slide.addTable({
  rows: 2, columns: 3, bounds: { x: 320, y: 2800, width: 3600, height: 640 },
  texts: [['Region', 'Q1', 'Q2'], ['North', '10', '12']],
}).table!;
grid.insertRow();
grid.cell(2, 0)!.text = 'South';
grid.cell(0, 0)!.shape.setFill({ color: { rgb: 'DDEEFF' } });
grid.cell(0, 0)!.setBorder('bottom', { widthPoints: 2 });
grid.mergeCells(2, 1, 2, 2);
```

`shape.table` is set for a group that PowerPoint shows as a table. It lists `cells`, `rowHeights` and `columnWidths`, and can insert, delete and resize rows and columns, merge and unmerge cells, and change borders. `cell.shape` is the cell's own shape, so all text, link and fill methods apply. Use `shape.delete()` to remove the table.

## Formatting

Each value is available as stored (`direct`) and with master and document defaults applied (`effective`). See [PPT formatting](../ppt-character-runs.md).

- `text.runs`, `text.characterFormatAt(position)` and `text.formatCharacters(start, end, change)`: size, bold, italic, underline, shadow, emboss, colour, font and baseline.
- `text.paragraphs` and `text.formatParagraphs(start, end, change)`: alignment, level, line and paragraph spacing, margins, bullets and numbering.
- `null` clears a direct value so it is inherited again.
- `master.textStyle(kind)` and `master.formatTextStyle(kind, level, change)` read and change what slides inherit.

## Shapes

Coordinates are master units, 576 per inch (eight per point).

- `bounds` uses the shape's own coordinate space; `absoluteBounds` and `absoluteRotation` are slide coordinates, also inside groups. Both bounds are writable, as are `rotation`, `flipHorizontal` and `flipVertical`.
- `fill`, `line`, `setFill` and `setLine` cover visibility, colour, opacity, width, dash and arrowheads. `setFill` also takes a `gradient` (linear or rectangular, 2 to 100 stops), one of PowerPoint's 48 `pattern` names, or a `picture`, stretched or tiled.
- `name`, `description` (alternative text) and `adjustments` are writable.
- `zOrder`, `bringToFront()` and `sendToBack()` restack a shape within its slide or group.
- `shape.delete()` also removes connector rules and outline text that belong to the shape.

New objects go in front of the others:

```ts
const slide = document.addSlide();
const start = slide.addShape({
  type: 'roundedRectangle',
  bounds: { x: 320, y: 480, width: 1200, height: 480 },
  text: 'Start',
  fill: { gradient: { angle: 45, stops: [{ position: 0, color: { rgb: 'DDEBF7' } }, { position: 1, color: { rgb: '2E75B6' } }] } },
});
const end = slide.addShape({ type: 'ellipse', bounds: { x: 2600, y: 480, width: 1200, height: 480 }, text: 'End' });
slide.addConnector({
  kind: 'straight',
  from: { shapeId: start.shapeId, site: 3 },
  to: { shapeId: end.shapeId, site: 2 },
  line: { widthPoints: 2, end: { type: 'triangle' } },
});
slide.addPicture({ data: pngBytes, bounds: { x: 320, y: 1400, width: 1280, height: 720 }, crop: { left: 0.1 }, description: 'Site photo' });
const pair = slide.group([start, end], 'Flow');
pair.rotation = 15;
```

- `slide.addTextBox`, `slide.addShape` (any name in `pptPresetShapes()` or an MSOSPT number), `slide.addPicture` (PNG, JPEG, BMP, EMF, placeable WMF) and `slide.addConnector`.
- Connection sites count counterclockwise from the top: four on rectangles, diamonds, text boxes and pictures, eight on ellipses. Give a position for other shapes.
- `slide.group(shapes, name)` and `group.ungroup()` keep every member where it is on the slide.
- `shape.crop` and `shape.setCrop(change)` give the fraction of the image cut from each side.

### OOXML copies

PowerPoint 2007 and later can store an OOXML copy next to a shape's binary records (`shape.mirrored`). PowerPoint 16 falls back to the binary records when the copy is gone. By default such shapes refuse edits. With `ooxmlMirror: 'discard'`, or after `shape.discardOoxmlMirror()`, the copy of the edited shape is removed; effects that only OOXML can express are lost with it.

## Slides, masters and pictures

- `slide.moveTo(index)`, `slide.delete()`, `slide.duplicate(index?)`, `document.addSlide({ index, masterId })`, `slide.createNotes(text)`.
- `document.masters` lists main, title, notes and handout masters with their texts, shapes and colour scheme.
- `document.pictures` lists stored pictures with their format, bytes and number of uses. `picture.replace(bytes)` changes every use; `shape.replacePicture(bytes)` changes one. PNG, JPEG, BMP, EMF and placeable WMF are accepted.

## Transitions and animations

```ts
const slide = document.addSlide();
const box = slide.addTextBox({ bounds: { x: 320, y: 480, width: 3200, height: 960 }, text: 'First\rSecond' });
const star = slide.addShape({ type: 'star5', bounds: { x: 3800, y: 480, width: 960, height: 960 } });
slide.setTransition({ effect: 'push', direction: 'down', speed: 'fast', advanceAfterMs: 5000 });
slide.addAnimation(box, { effect: 'wipe', direction: 'left', byParagraph: true });
slide.addAnimation(star, { effect: 'spin', amount: 180, trigger: 'afterPrevious', delayMs: 250 });
slide.addAnimation(star, { effect: 'fade', effectClass: 'exit' });
slide.setAnimationTiming(3, { durationMs: 1200 });
slide.moveAnimation(3, 2);
```

- `slide.transition` and `slide.setTransition(change)` cover the 97-2003 transition effects with direction, speed and automatic advance; `slide.hidden` skips the slide in a show. Newer effects are stored by PowerPoint as their nearest old one.
- `slide.animations` lists effects in playing order. Entrances and exits: `appear`, `fly`, `blinds`, `dissolve`, `fade`, `split`, `wipe`, `zoom`. Emphasis: `growShrink`, `spin`, `transparency`, `fillColor`, `boldFlash`, `teeter`. Other effects are listed by number; they can be moved, retimed and removed.
- `removeAnimation(index)`, `clearAnimations()`, and deleting a shape removes its effects. Paragraph effects follow text edits.

## Embedded objects, sounds and charts

```ts
import { createPpt, parsePpt } from '@christophervr/ole2';

const deck = createPpt();
const page = deck.addSlide();
page.addObject({
  data: new TextEncoder().encode('Meeting notes'), fileName: 'notes.txt',
  preview: pngBytes, bounds: { x: 320, y: 320, width: 960, height: 640 },
});
page.duplicate(); // the copy gets an object of its own
const [object] = page.objects;
object!.replace(new TextEncoder().encode('Final notes'), { name: 'final.txt' });
console.log(object!.progId, object!.file?.name); // Package final.txt
document.addSlide();
```

- `slide.objects` lists embedded and linked objects, controls, sounds and movies; `shape.object` gives the one a shape shows. `object.file` is the embedded file: an OOXML file, a binary Office file, a packaged file with its name, or WAV sound. Linked sounds and movies have an editable `path` instead.
- `object.replace(data, { name, preview })` needs a file of the same kind. PowerPoint shows the preview picture until someone opens the object, so pass a new `preview` when the look changes. `shape.replacePicture(data)` changes the preview alone.
- `slide.addObject(...)` embeds Excel, Word and PowerPoint files for their own application and anything else (or any file given a `fileName`) as a package. `shape.delete()` removes an object with its data once the file is compacted.
- PowerPoint 97-2003 has no chart records. PowerPoint 16 saves a chart to PPT as an embedded Excel workbook with `progId` `Excel.Chart.8`: open `object.file.data` with `parseXls`, change cells and pass the serialized workbook to `replace`. `addObject({ data, chart: true, ... })` embeds a binary workbook whose active sheet is a chart sheet. Series, axes and chart formatting are not modelled, and the preview is not redrawn.
- An object kept only in a shape's OOXML copy, such as SmartArt, appears as its fallback picture or group. It can be moved or deleted after dropping the copy, but its data is not exposed.

## New presentations

`createPpt({ width, height })` returns an empty presentation with one master (5760 x 4320 master units, 10 x 7.5 inches, by default) that takes every edit on this page. `document.slideSize` reads and changes the slide size; shapes stay where they are.

## Limits

- PowerPoint 16 shows a pattern fill correctly but lists it as a texture unless the shape has an OOXML copy. This is also true of its own files without the copy.
- Shapes inside a group cannot be animated, and motion paths cannot be added. Transition sounds are kept but not changed.
- Slides with linked OLE objects or ActiveX controls cannot be duplicated. Sounds and movies cannot be inserted.
- `absoluteBounds` is unavailable where a group stretches an already turned group unevenly, since that shape is sheared.
- Chart content is reachable only through its embedded workbook. VBA is preserved but not modelled.
- Password-protected presentations need their password: see [Password-protected files](../password-protection.md). Saving one drops its save history.
- The separate `buildPptFile` exporter consumes a neutral WDeck model; source-to-WDeck conversion and rendering remain in the viewer.

## Lower-level functions

`readPptSlideTexts(bytes, limits)`, `editPptSlideText` and the record utilities remain available. Limits are the positive integers `maxRecords`, `maxTextBytes` and `maxSlides`, defaulting to 100,000 records, 16 MiB of text and 10,000 slides. `editPptSlideText` keeps its same-length contract; use the document model for anything else.
