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
- Links, bookmarks and fields stay with the words that the old and the new text share. A link whose own text is replaced keeps the new text; text put at its beginning or inside it belongs to it, text at its end does not. Only a text that has no word left for one of them is refused, unless `replaceText` gets `{ removeAnchors: true }`.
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

`shape.table` is set for a group that PowerPoint shows as a table. It lists `cells`, `rowHeights` and `columnWidths`, and can insert, delete and resize rows and columns, merge and unmerge cells, and change borders. `cell.shape` is the cell's own shape, so all text, link and fill methods apply. Use `shape.delete()` to remove the table. Where the file leaves out a cell, `cell(row, column)` is undefined until an edit of the table adds it.

## Formatting

Each value is available as stored (`direct`) and with master and document defaults applied (`effective`). See [PPT formatting](../ppt-character-runs.md).

- `text.runs`, `text.characterFormatAt(position)` and `text.formatCharacters(start, end, change)`: size, bold, italic, underline, shadow, emboss, colour, font and baseline.
- `text.paragraphs` and `text.formatParagraphs(start, end, change)`: alignment, level, line and paragraph spacing, margins, bullets and numbering.
- `null` clears a direct value so it is inherited again.
- `master.textStyle(kind)` and `master.formatTextStyle(kind, level, change)` read and change what slides inherit.

## Shapes

Coordinates are master units, 576 per inch (eight per point).

- `bounds` uses the shape's own coordinate space; `absoluteBounds` and `absoluteRotation` are slide coordinates, also inside groups. Both bounds are writable, as are `rotation`, `flipHorizontal` and `flipVertical`.
- `fill`, `line`, `setFill` and `setLine` cover visibility, colour, opacity, width, dash and arrowheads. `setFill` also takes a `gradient` (linear, rectangular, along the outline with `shape: 'shape'`, or `title`, which PowerPoint 16 draws as rectangular; 2 to 100 stops), one of PowerPoint's 48 `pattern` names, or a `picture`, stretched or tiled.
- `name`, `description` (alternative text) and `adjustments` are writable, and `shape.setPresetType(type)` turns a preset into another one.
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
const flag = slide.addFreeform({ path: [
  { type: 'move', x: 3600, y: 1400 },
  { type: 'curve', x1: 4000, y1: 1200, x2: 4400, y2: 1600, x: 4800, y: 1400 },
  { type: 'line', x: 4800, y: 2100 },
  { type: 'close' },
] });
flag.setPath(flag.path!.map((command) => (command.type === 'line' ? { ...command, y: 2400 } : command)));
slide.addWordArt({ text: 'Summer', style: 'wave1', fontName: 'Impact', bounds: { x: 1800, y: 2800, width: 2400, height: 800 } });
```

- `slide.addTextBox`, `slide.addShape` (any name in `pptPresetShapes()` or an MSOSPT number), `slide.addPicture` (PNG, JPEG, GIF, TIFF, BMP, EMF, placeable WMF, SVG) and `slide.addConnector`.
- `slide.addFreeform({ path })` draws lines and curves in slide coordinates. `shape.path` reads the outline of a freeform in the coordinates of `bounds`, with arcs as curves, and `shape.setPath(path)` replaces it or turns a preset shape into a freeform. `shape.pathWithArcs` gives the arcs as `arc` commands instead: `{ type: 'arc', x, y, radiusX, radiusY, startAngle, sweepAngle }` with the centre, and degrees that grow clockwise from the right. `addFreeform` and `setPath` take the same command. A line joins an arc to the outline before it. PowerPoint draws stored arcs, and turns them into curves when it saves.
- `slide.addWordArt` takes a style from `pptWordArtStyles()`; `shape.wordArt` and `shape.setWordArt(change)` cover text, style, font, size, bold, italic, alignment and letter spacing. WordArt of PowerPoint 2007 and later is ordinary text with effects and is not listed here.
- `shape.connectionSites` lists where connectors can be attached, in the order of the `site` numbers. On most shapes they count counterclockwise from the top. They follow the adjustments of the shape, and the points of a freeform.
- `slide.group(shapes, name)` and `group.ungroup()` keep every member where it is on the slide.
- `shape.crop` and `shape.setCrop(change)` give the fraction of the image cut from each side.

### OOXML copies

PowerPoint 2007 and later can store an OOXML copy next to a shape's binary records (`shape.mirrored`). PowerPoint 16 falls back to the binary records when the copy is gone. The `ooxmlMirror` option says what an edit of such a shape does:

- `'refuse'`, the default, refuses it.
- `'update'` makes the edit in both copies, so that PowerPoint shows it and keeps effects such as glow and reflection. It covers position, size, rotation, flips, name, alternative text, text and its format, shape type and adjustments, fill, line, links, picture and crop, the text styles of masters, animations, the texts, nodes, layout, colours and style of SmartArt, and in tables also the text, fill, borders, sizes, merging, adding and removing of cells. New round gradients (`shape: 'circle'`), and patterns that PowerPoint lists as patterns or that are partly transparent, get a copy, because only OOXML can hold them.
- `'discard'`, or `shape.discardOoxmlMirror()`, removes the copy of the edited shape. Effects that only OOXML can express are lost with it.

```ts
const deck = parsePpt(pptBytes, { ooxmlMirror: 'update' });
const shape = deck.slides[0].shapes[0];
shape.setFill({ color: { rgb: '00AA00' } }); // the glow stays
shape.ooxmlCopy?.kind; // 'shape'
```

A shape with such effects is often only a picture, or a group of a picture and a text box, in its binary records. With `'update'`, `fill`, `line`, `adjustments` and `text` of that shape are read from the copy, and edits change the copy. The picture is drawn again after an edit, so that programs that ignore the copy show the new look, and the frame follows line width and effects as in PowerPoint. Resizing keeps the size of the soft effects. Inside a group, such a shape cannot be turned onto its side.

Arrowheads, compound lines, custom dashes and the ends of lines are drawn too. Some shapes are not drawn here: those with bevels or a 3-D rotation, text that is only in the picture, and a few presets (gears, funnel, tabs, `swooshArrow`, `leftRightCircularArrow`, chart symbols, and action buttons with a help, information, return, sound or movie sign). They keep the old picture unless you give one:

```ts
const deck = parsePpt(pptBytes, {
  ooxmlMirror: 'update',
  // `xml` is the shape as DrawingML and `reason` says why it is not drawn. Undefined keeps the old picture.
  fallbackPicture: ({ name, xml, width, height, reason }) => pngBytes,
});
for (const shape of deck.slides[0]!.shapes) if (shape.ooxmlCopy?.kind === 'shape') shape.setLine({ widthPoints: 3 });
```

A group with a 3-D rotation is one picture with a copy of the whole group. With `'update'`, `shape.ungroup()` puts its members in its place, each with the rotation of the group, as PowerPoint does. Other programs then see the members flat.

### SmartArt

```ts
const deck = parsePpt(pptBytes, { ooxmlMirror: 'update' });
for (const { smartArt: art } of deck.slides.flatMap((slide) => slide.shapes)) {
  if (!art) continue;
  console.log(art.layout, art.style, art.colors); // identifiers such as 'urn:microsoft.com/office/officeart/2005/8/layout/cycle4'
  for (const node of art.nodes) console.log(' '.repeat(node.level), node.text);
  const [first] = art.nodes;
  art.setText(first!.id, 'Start here');
  const added = art.addNode('A detail', { below: first!.id }); // or { before: id }, { after: id }
  art.moveNode(added, { after: first!.id });
  art.demoteNode(added); // and promoteNode, removeNode
}
```

SmartArt is only in the copy. `shape.smartArt` lists its nodes with `id`, `text`, `level`, `parentId`, `assistant` and `placeholder`. All changes need `'update'`. PowerPoint lays the graphic out again when it opens the file.

- `promoteNode`, `demoteNode` and `removeNode` treat the nodes around and below as PowerPoint does. A promoted node takes the ones after it on its old level below itself, a demoted one leaves the nodes below it on their level, and the first node below a removed one takes its place.
- `setLayout`, `setStyle` and `setColors` give the graphic another layout, quick style or other colours.
- `{ before: id }` and `{ after: id }` add on the level of that node, as in the text pane of PowerPoint. Its button **Add Shape** differs beside a text that is only a bullet: it adds a whole shape.
- `addNode(text)` without a place adds a last node on the first level. A graphic whose nodes are all gone gets new ones this way.

New SmartArt needs a layout and nodes:

```ts
import { parsePpt } from '@christophervr/ole2';
import { pptSmartArtColors, pptSmartArtLayouts, pptSmartArtStyles } from '@christophervr/ole2/ppt-document';

const deck = parsePpt(pptBytes, { ooxmlMirror: 'update' });
const idOf = (list: readonly { id: string; name: string }[], name: string) => list.find((item) => item.name === name)!.id;
const shape = deck.slides[0]!.addSmartArt({
  bounds: { x: 400, y: 800, width: 4800, height: 2400 },
  layout: idOf(pptSmartArtLayouts(), 'Basic Process'),
  style: idOf(pptSmartArtStyles(), 'Intense Effect'), // optional
  colors: pptSmartArtColors()[3]!.id, // optional
  nodes: [{ text: 'Plan' }, { text: 'Gather ideas', level: 2 }, { text: 'Build' }],
});
shape.smartArt!.setLayout(idOf(pptSmartArtLayouts(), 'Vertical Bullet List'));
```

- A built-in layout, quick style or colour set is given by its identifier. The file then holds only that name. PowerPoint 16 takes its own definition for it and stores the whole of it when it saves. The definitions belong to Microsoft and are not in this package. Versions of PowerPoint that do not know a layout show the default one; those from 2024 and later are only in new versions.
- `setLayout`, `setStyle`, `setColors` and the options also take the XML of a definition. `layoutDefinition`, `styleDefinition` and `colorDefinition` of another graphic give it, or it can be your own. An own definition needs a `uniqueId` of its own: PowerPoint ignores the content of one that has a built-in name.
- As in PowerPoint, another layout keeps the nodes, their texts and formats. Sizes, places and turns that a user gave single shapes are gone. When the old layout numbered its nodes, the numbers stay as texts where the new one shows them, such as in the arrows of Basic Process and Basic Cycle. In other layouts they are hidden and come back with a layout that shows them.
- Without nodes, PowerPoint puts empty ones of its own into the graphic.

#### Picture for other programs

Other programs show a metafile, and those that read the copy use its drawing part. Both are laid out here with the definition of the layout, also after a change of nodes, texts, layout, style, colours or size:

- 143 of the 176 built-in layouts are drawn when their definition is in the file, because PowerPoint has saved the graphic or because the caller gave the XML. With XML from the caller, most layouts also need the XML of the quick style and of the colours, because this package knows only the kinds of shapes of the layouts that it draws from an identifier. Organization charts can have assistants. In a set of 429 new random graphics of these layouts, 420 were equal to PowerPoint's, eight were not, and one was refused.
- Most differences are in frames that are very low or narrow for their nodes, or that hold many nodes. They were seen in Accent Process, Alternating Flow, Basic Timeline, Block Cycle, Converging Text, Detailed Process, Diverging Radial, Increasing Arrows Process, Meet The Team, Meet The Team Oval, Multidirectional Cycle, Picture Strips, Staggered Process, Step Down Process, Text Card Side Line Icon, Text Card Side Line Numbered, Text Cycle, Vertical Chevron List and Vertical Process. Organization charts were equal in all measured frames.
- Horizontal Bullet List, Basic Chevron Process and Accent Process are listed as plain nodes when the columns are too narrow for the words of a list, or too low for the text at 5 points. PowerPoint lets the parts cover each other then.
- For a graphic made here from identifiers alone the definition is not in the file yet. Then nineteen layouts are drawn: Basic Block List, Vertical Bullet List, Horizontal Bullet List, Basic Process, Vertical Process, Continuous Block Process, Basic Chevron Process, Closed Chevron Process, Chevron List, Equation, Basic Cycle, Text Cycle, Basic Radial, Organization Chart, Hierarchy, Horizontal Hierarchy, Basic Matrix, Basic Pyramid and Inverted Pyramid, with the quick styles Simple Fill, White Outline, Subtle Effect, Moderate Effect and Intense Effect and all colours. Closed Chevron Process and the pyramids are drawn only when all nodes are on the first level.
- Layouts from your own XML are drawn too, unless they use something that is not known here.
- In all other cases the picture is a plain list of the nodes. This is so for the built-in layouts below and for graphics with shapes that were moved or sized by hand. PowerPoint itself always shows the right graphic, because it lays it out again.

Built-in layouts that are not drawn, because at least one of about twenty measured graphics of each came out otherwise:

| What differs | Layouts |
|---|---|
| Heights or widths of boxes that grow with their texts | Vertical Bracket List, Varying Width List, Vertical Circle List, Continuous Arrow Process, Titled Picture Blocks |
| How much the shapes shrink when they and the room between them do not fit | Circle Process, Labeled Hierarchy, Horizontal Labeled Hierarchy, Name and Title Organization Chart, Horizontal Action List, Circle Picture Hierarchy |
| Which shape stands in front of which | Descending Block List, Snapshot Picture List, Picture Frame, Descending Process, Bullet Timeline, Bullet Timeline Inverted |
| Places on circles and curves | Radial Cluster, Radial List, Spiral Picture, Circular Picture Callout, Ascending Picture Accent Process |
| Number of columns, or places of cells | Vertical Bending Process, Bending Picture Blocks, Accented Picture, Meet The Team Card, Numbered Dots Vertical, Sub-Step Process, Random to Result Process |
| Text frames or fonts | Vertical Curved List, Text Card Short Line Number |
| No sizes are found that satisfy the layout | Vertical Accent List, Numbered Linear Arrow Process |

The picture has shadows, glow, bevels, transparency and picture fills. Reflections and turned cameras are left out.

`fallbackPicture` is asked for a picture whenever the drawn one can differ from PowerPoint. Its `reason` says why:

| `reason` | What the package draws |
|---|---|
| `SmartArt has to be laid out again: ...`, with what is missing | A list of the nodes |
| `Layout of the SmartArt was not compared with PowerPoint` | The graphic, from your own layout |
| `SmartArt has looks that are not drawn here` | The graphic without them |
| `SmartArt has other colours or another style` | Nothing; the old picture stays |

The colour of a text is the one that the colour set names. PowerPoint shows that one as well, but writes the colour of the quick style in its own drawing part, which can be white on white.

`shape.ooxmlCopy` works under every policy. It gives the kind (`shape`, `connector`, `picture`, `group`, `table`, `smartArt`, `chart` and others), the names of the parts, and the bytes of the package, which is a ZIP file.

## Slides, masters and pictures

```ts
const agenda = document.addSlide({ layout: 'twoTexts' });
const [heading, left, right] = agenda.shapes;
heading!.text = 'Agenda';
left!.text = 'Results\rPlans';
right!.text = 'Questions';
document.setCustomShow('Short version', [document.slides[0]!, agenda]);
agenda.addComment({ author: 'Ann Example', text: 'Add the date', x: 320, y: 160 });
```

- `document.addSlide` makes a blank slide, or one with the empty placeholders of a `layout` from `pptSlideLayouts()`. They take their place and look from the master. `slide.layout` reads the stored name; PowerPoint 2007 and later store every slide as `blank`.
- `document.customShows`, `setCustomShow(name, slides)` and `removeCustomShow(name)` cover custom shows.
- `slide.comments`, `addComment`, `setComment` and `removeComment` cover the review comments of PowerPoint 2002 and 2003. PowerPoint 365 shows them, but leaves out its own newer comments when it saves a PPT file.
- `master.duplicate()` adds a copy of a main master, `slide.masterId = master.masterId` moves a slide to it, and `master.delete()` removes one that no slide follows, with the layouts newer PowerPoint versions store beside it.
- `slide.moveTo(index)`, `slide.delete()`, `slide.duplicate(index?)`, `document.addSlide({ index, masterId, layout })`, `slide.createNotes(text)`.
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
slide.addAnimation(star, { effect: 'pathHeart', onClickOf: box });
slide.addAnimation(star, { effect: 'customPath', path: 'M 0 0 L 0.25 0 E', trigger: 'withPrevious', onClickOf: box });
slide.setAnimationTiming(3, { durationMs: 1200 });
slide.moveAnimation(3, 2);
```

- `slide.transition` and `slide.setTransition(change)` cover the 97-2003 transition effects with direction, speed and automatic advance; `slide.hidden` skips the slide in a show. Newer effects are stored by PowerPoint as their nearest old one.
- `setTransition({ sound: { data, name, loop } })` adds a WAV sound, `sound: 'stop'` ends the one that is playing and `sound: null` removes either. `slide.transitionSound` returns the stored sound.
- `slide.animations` lists effects in playing order. `pptAnimationEffects` names the effects that can be added: every entrance, exit, emphasis and motion path preset of PowerPoint, with their directions. Colour effects take `color`, and `customPath` takes a `path` of `M`, `L` and `C` commands in fractions of the slide, ended by `Z` or `E`. The named paths are the ones that PowerPoint 16 writes.
- `onClickOf` starts an effect by a click on that shape instead of in the main order. The shape can be a member of a group. The animated shape cannot: PowerPoint drops effects on members, so use the group.
- Slides with newer effects carry an OOXML copy of their animations. `animations` then also lists the effects that only the copy has. Edits of these slides are refused by default; `ooxmlMirror: 'update'` makes them in both.
- `removeAnimation(index)`, `clearAnimations()`, and deleting a shape removes its effects. Paragraph effects follow text edits.

## Sounds and movies

```ts
const show = document.addSlide();
const wav = new Uint8Array(844).fill(128, 44);
wav.set([0x52, 0x49, 0x46, 0x46, 0x44, 3, 0, 0, 0x57, 0x41, 0x56, 0x45, 0x66, 0x6d, 0x74, 0x20, 16, 0, 0, 0, 1, 0, 1, 0,
  0x40, 0x1f, 0, 0, 0x40, 0x1f, 0, 0, 1, 0, 8, 0, 0x64, 0x61, 0x74, 0x61, 0x20, 3, 0, 0]);
show.addSound({ data: wav, fileName: 'ping.wav', bounds: { x: 400, y: 400, width: 480, height: 480 } });
const film = show.addMovie({ path: 'C:\\media\\film.avi', bounds: { x: 1200, y: 400, width: 2560, height: 1920 } });
film.object!.setPlayback({ start: 'automatically', loop: true, volume: 0.5 });
```

- `slide.addSound` keeps a WAV file in the presentation, or links to a sound file with `path`. The format has no way to embed a movie, so `slide.addMovie` always links. Pass `preview` to show a picture instead of the plain icon.
- `object.playback` and `object.setPlayback(change)` cover the start (`whenClicked`, `inSequence` or `automatically`), looping, rewinding, hiding while stopped, `stopAfterSlides`, `volume`, `muted` and `fullScreen`.

## Embedded objects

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
- `object.replace(data, { name, preview })` needs a file of the same kind. PowerPoint shows the preview picture until someone opens the object, so pass a new `preview` when the look changes. `slide.addObject` without a `preview` draws one: the cells or chart of a workbook, the picture an Office file carries of itself, or an icon with its name. `drawObjectPicture` gives such a picture for `replace`. `shape.replacePicture(data)` changes the preview alone.
- `slide.addObject(...)` embeds Excel, Word and PowerPoint files for their own application and anything else (or any file given a `fileName`) as a package. `shape.delete()` removes an object with its data once the file is compacted.
- `slide.addObject({ path, preview, bounds })` links to a file instead. `object.path` reads and changes where a linked object, sound or movie points; a link to part of a file, such as a cell range, cannot be moved. With `autoUpdate: true` PowerPoint refreshes the picture when it opens the presentation, and may resize the shape.
- `slide.addControl({ type: 'checkBox', caption: 'Done', checked: true, bounds })` adds an ActiveX control of Microsoft Forms; `pptControlTypes()` lists the types. `object.control` reads what a control holds (caption, text, state, limits, colours, `font`, `textAlign`, `picture`, `mouseIcon`) and `object.setControl(change)` changes it; `null` removes a font or picture. PNG files become bitmaps, as controls have no PNG pictures. A control of another library is added with `classId`, `progId`, `state` and `preview`, where `state` holds the bytes that such a control wrote; `object.controlState` reads the class and streams of any control, and `object.setControlState(state)` replaces them. When PowerPoint saves a file with new controls it adds a macro project and may add a digit to their names.
- An object kept only in a shape's OOXML copy appears as its fallback picture or group. `shape.ooxmlCopy` says what it is and gives its package. With `ooxmlMirror: 'update'` it can be moved, resized, named and deleted. [SmartArt](#smartart) has a model of its own.

## Charts

```ts
const board = document.addSlide();
const { chart } = board.addChart({
  type: 'column', title: 'Sales', legend: 'bottom',
  categories: ['North', 'South'],
  series: [{ name: '2023', values: [12, 8] }, { name: '2024', values: [15, null] }],
  bounds: { x: 400, y: 600, width: 4600, height: 3000 },
});
chart!.setData({ categories: ['Q1', 'Q2', 'Q3'], series: [{ name: 'Units', values: [4, 9, 7] }] });
chart!.edit((node, workbook) => {
  node.setTitle('Units sold');
  node.setAxis('value', { title: 'Units', max: 10 });
  node.setSeries(0, { fill: { rgb: '336699' } });
  workbook.sheets.find((sheet) => sheet.name === 'Sheet1')!.setCell(1, 1, 5);
});
console.log(chart!.type, chart!.title, chart!.series[0]!.values.cache); // column Units sold [ 5, 9, 7 ]
board.addChart({
  type: 'column', categories: ['Q1', 'Q2', 'Q3'],
  series: [{ name: 'Units', values: [4, 9, 7] }, { name: 'Price', values: [120, 95, 110] }],
  formats: [{ labels: { value: true }, trendlines: [{ type: 'linear' }] }, { type: 'line', secondary: true }],
  bounds: { x: 400, y: 600, width: 4600, height: 3000 },
});
```

- PowerPoint 97-2003 has no chart records: a chart is an embedded Excel workbook or a Microsoft Graph object. `slide.charts` and `shape.chart` read both; `chart.program` tells them apart. PowerPoint 16 saves its own charts to PPT as Excel workbooks.
- `chart.edit(change)` hands over the chart and its workbook with the API of the [Excel documents](./excel.md): types, titles, axes, legend, series, points and cells. All changes are stored in one step, formulas are recalculated first, and nothing changes if `change` throws. `chart.setData(data)` replaces the table and keeps the formatting of the series.
- A Graph chart appears as a workbook with one sheet, `Datasheet`. Its series are whole rows or whole columns of that sheet, and categories or X values are always in the first one, as Graph shows no others; other references, extra sheets, titles linked to cells and custom lengths of error bars are refused.
- `slide.addChart` creates every chart type of Excel 97-2003 in an Excel workbook: column, bar, line, area, pie, doughnut, scatter, bubble, radar, filled radar, surface, pie of pie, bar of pie and stock. `options` holds the settings of the type, such as `{ view3d: {} }` for a 3-D chart, and `dataTable` adds a data table. `formats` holds, for each series, colours, `labels`, `trendlines` and `errorBars`, and `type` or `secondary` for a combined chart. `sizes` next to the `values` of a series are the bubble sizes.
- After every edit the picture on the slide is drawn again as a metafile. It shows the current data with everything the chart model describes, in the layout of Excel 16: perspective and rotation of 3-D charts, gradient, pattern and picture fills, moved titles, legends and labels, trend lines, error bars, data tables and secondary axes. See [what it leaves out](../limitations.md#pictures-of-charts-and-embedded-files). Pass `{ preview }` to use a picture of your own. `chart.redraw()` draws it for a changed shape size.

## New presentations

`createPpt({ width, height })` returns an empty presentation with one master (5760 x 4320 master units, 10 x 7.5 inches, by default) that takes every edit on this page. `document.slideSize` reads and changes the slide size; shapes stay where they are.

## Limits

- PowerPoint 16 shows a pattern fill correctly but lists it as a texture unless the shape has an OOXML copy. This is also true of its own files without the copy. `ooxmlMirror: 'update'` adds the copy.
- Shapes inside a group cannot be animated; PowerPoint drops such effects. Movies can only be linked.
- Pictures of charts are simplified until the chart is opened. Macros and their forms are in `presentation.vba`: see [VBA projects](./vba.md).
- Password-protected presentations need their password: see [Password-protected files](../password-protection.md). Saving one drops its save history.
- The separate `buildPptFile` exporter consumes a neutral WDeck model; source-to-WDeck conversion and rendering remain in the viewer.

## Lower-level functions

`readPptSlideTexts(bytes, limits)`, `editPptSlideText` and the record utilities remain available. Limits are the positive integers `maxRecords`, `maxTextBytes` and `maxSlides`, defaulting to 100,000 records, 16 MiB of text and 10,000 slides. `editPptSlideText` keeps its same-length contract. `replacePptSlideText(bytes, { slideIndex, textIndex, expectedText, text }, options)` takes a text of any length; it saves like the document model and has the same options.

`recoverPpt(bytes)` repairs a presentation that neither `parsePpt` nor PowerPoint opens because its save history is damaged: see [PowerPoint recovery](../cfb-compatibility.md#powerpoint-text-recovery).
