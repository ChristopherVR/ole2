# Legacy Publisher

*PUB · PUBLISHER*

`parsePub` opens a publication in the format of Publisher 2002 and later as an editable `PubDocument`: pages, shapes, text, tables and pictures. `createPub` makes a new one. `upgradePublisher98` converts a file saved as Publisher 98 or 2000, `readPublisher98` reads such a file as plain data, and `replacePublisher98Text` changes its text.

## Read a publication

Positions and sizes are in points from the top left corner of the page, before rotation. Page and shape numbers count from 0; an `id` stays the same until the object is deleted.

```ts
import { createPub, inspectLegacyPublisher, parsePub, readPublisher98, replacePublisher98Text, UnsupportedOle2EditError, upgradePublisher98 } from '@christophervr/ole2';

const publication = parsePub(pubBytes);
const { width, height } = publication.pageSize;
const outline = publication.pages.map((page) => ({
  name: page.name,
  shapes: page.shapes.map((shape) => ({ type: shape.type, frame: shape.frame, text: shape.text?.text })),
}));
const tables = publication.pages.flatMap((page) => page.shapes).filter((shape) => shape.type === 'table');
const firstCell = tables[0].table.cell(0, 0).text.text;
```

- `shape.type` is `textBox`, `shape`, `picture`, `line`, `group`, `table`, `wordArt`, `object` (an embedded or linked file), `formControl`, `mergeArea` (the part of a page that a catalogue merge repeats), `htmlFragment` (code for a web page) or `other`, for objects this library keeps but does not interpret. A group lists its members in `shape.children`.
- `publication.masterPages` are the master pages. `page.masterId` names the one a page uses, and `page.ignoreMaster` hides it.
- `publication.stories` lists every text once. Frames that continue one another share a story, and `shape.linkedShapeIds` lists them in order. The text of a table is one story.
- Paragraphs are separated by `\r` when read. Text you write may use `\n`.
- `publication.unsupportedObjects` lists records whose fields cannot be read, such as notes of Publisher's wizards. Shapes and texts are never among them, and all of them are kept.

## Edit text

```ts
const box = publication.pages[0].shapes.find((shape) => shape.type === 'textBox');
box.text.text = 'Summer sale\nStarts Monday';
box.text.format({ bold: true, fontSizePoints: 24, color: { rgb: 'C00000' } }, { start: 0, end: 11 });
box.text.formatParagraphs({ alignment: 'center', spaceAfterPoints: 6 });
box.text.addLink({ start: 19, end: 25 }, { url: 'https://example.com/' });
```

`text.runs` and `text.paragraphs` give `direct` formatting, stored in the text itself, and `effective` formatting, which includes the text style and defaults. Setting a property to `null` removes it, so that the style decides again.

A text can have several links, which do not overlap: a link that covers others replaces them. A link leads to a `url`, also with `mailto:`, to a page by its `pageId`, or to a `page` by its place: `first`, `last`, `next` or `previous`.

```ts
const story = createPub();
const words = story.pages[0].addTextBox({ x: 72, y: 72, width: 300, height: 60 }, 'See the map: ');
const map = story.pages[0].addShape('star5', { x: 400, y: 72, width: 20, height: 20 });
words.text.insertShape(13, map);
words.text.insertField(0, { kind: 'phonetic', guide: { text: 'dong jing', base: '\u6771\u4eac' } });
map.setInlineAlignment('right');
```

- `text.insertShape(position, shape)` lets a shape, picture, text box or table stand in a text like a character. A group is refused, because Publisher allows none there. `text.text` has U+FFFC in its place; when that character goes, the shape goes too. `shape.inlineShapes` lists the shapes in a text or table, `shape.inline` says where a shape stands, and `shape.moveOutOfText()` puts it back on the page.
- The fields `phonetic` and `horizontalInVertical` are a small guide above a text and letters that stay side by side in vertical text. Their characters are in `text.text` between the marks U+FEFF, U+FFFE and U+FFFF, and a change replaces such a field as a whole or stays within one part.

## Edit pages and shapes

```ts
box.setFrame({ x: 72, y: 72, width: 300 });
box.rotationDegrees = 10;
box.setFill({ color: { rgb: 'FFF2CC' } });
box.setLine({ visible: true, color: { rgb: '7F6000' }, widthPoints: 1.5 });

const page = publication.addPage();
page.addTextBox({ x: 72, y: 72, width: 200, height: 40 }, 'New page');
page.addShape('star5', { x: 72, y: 150, width: 80, height: 80 }).name = 'Star';
page.addPicture(pngBytes, { x: 200, y: 150, width: 80, height: 80 });
const grid = page.addTable({ x: 72, y: 260, width: 300, height: 90, rows: 2, columns: 2, texts: [['Item', 'Price']] });
grid.table.cell(1, 0).text.text = 'Tent';
grid.table.insertRow(2);

publication.documentProperties.setBuiltIn('title', 'Summer sale');
const result = publication.serialize();
```

- `shape.delete()` and `page.delete()` remove an object. Deleting one of several linked frames keeps the text.
- `shape.replacePicture(bytes)` keeps the frame of a picture.
- `page.group([first, second])`, `shape.ungroup()` and `shape.zOrder` arrange shapes.

An edit is checked by reading the result back before it takes effect. A change the format cannot hold throws `UnsupportedOle2EditError` and leaves the document as it was:

```ts
let reason;
try {
  box.setFrame({ width: -1 });
} catch (error) {
  if (error instanceof UnsupportedOle2EditError) reason = error.message;
}
```
- Every edit writes the publication without the text and pictures it no longer has. `publication.compact()` does so for a file as it was opened, which removes what Publisher itself left in it.

## Page setup and master pages

```ts
publication.setPageSize({ width: 595, height: 842 });
publication.orientation = 'landscape';

const master = publication.addMasterPage({ abbreviation: 'Z', name: 'Chapter' });
master.setBackground({ color: { scheme: 1 } });
const footer = master.addTextBox({ x: 40, y: 540, width: 200, height: 24 }, 'Page ');
footer.text.insertField(5, { kind: 'pageNumber' });
page.setMaster(master);

const copy = page.duplicate();
copy.move(0);
```

- Changing the page size keeps the distance of every shape from the centre of the page, as Publisher does.
- `insertField` adds a page number (of the current, next or previous page) or a date. Publisher writes the current date when it opens the file. `text.fields` lists the fields.
- A master page made with `twoPages: true` has a left and a right half. Deleting a master page gives its pages another one.
- `master.setLayoutGuides({ margins: { left: 36 }, columns: 3, columnGapPoints: 12 })` sets the margin, column and row guides of a master page, and `page.layoutGuides` reads them.
- `page.removeBackground()` and `page.ignoreMaster` undo what a page or its master shows.

## Linked frames, styles and colours

```ts
const next = page.addTextBox({ x: 300, y: 72, width: 200, height: 40 });
const start = page.shapes[0];
start.linkTo(next);

const quote = publication.addTextStyle('Quote', {
  basedOn: 'Normal',
  character: { italic: true, color: { scheme: 1 } },
  paragraph: { alignment: 'center' },
});
quote.change({ character: { fontSizePoints: 14 } });
start.text.formatParagraphs({ styleName: 'Quote' });

publication.setColorScheme([undefined, '1F4E79'], 'Sea');
```

- `linkTo` lets the text continue in an empty frame, and `unlink()` ends the chain at a frame.
- `publication.textStyles` lists the names, and `publication.textStyle(name)` returns a style to read, change, rename or delete. Built-in styles keep their names.
- A colour is `{ rgb }` or `{ scheme }` with a slot from 0 to 7. Slots given as `undefined` keep their colour, and everything that uses a slot follows it.

## Merged cells and groups

```ts
grid.table.mergeCells({ row: 0, column: 0, rowSpan: 1, columnSpan: 2 });
grid.table.cell(1, 1).diagonal = 'down';
grid.table.insertColumn(1);

const pair = page.group([page.shapes[1], page.shapes[2]]);
pair.rotationDegrees = 30;
const parts = pair.ungroup();
```

- Merging joins the texts with a space. `cell.unmerge()` divides a merged cell again. A cell with a diagonal has a second text in `cell.secondText`, and can be merged and divided like any other.
- Rows and columns can be added and deleted anywhere, also through merged cells.
- Ungrouping keeps what is seen: the members take over the rotation and flips of the group.
- Tables can be grouped, turned and flipped, and `page.group` also takes shapes that are inside the same group.
- `shape.designObject` tells which Design Gallery object a group is and which options it was made with, and `shape.designPart` which part of it a shape is. `shape.setDesignObject` and `shape.setDesignPart` write these records. Ungrouping such an object makes its parts plain shapes, and its parts can be deleted.

## Objects of the Design Gallery

```ts
import { createPub, parsePub, pubDesignPictureNames } from '@christophervr/ole2';

const gallery = createPub();
const wall = gallery.pages[0];
const advert = wall.addDesignObject(68, { x: 40, y: 40, width: 300, height: 200 }, 2);
advert.setDesign(3);
advert.setDesignOptions([{ id: 8, value: 1 }]); // without a logo

wall.addDesignObject(77, { x: 40, y: 260, width: 220, height: 160 }, 12, {
	month: { year: 2027, month: 2 },
	firstWeekday: 1,
	locale: 'de',
});

// Pictures of the gallery come from a publication of yours that has the design,
// or you give your own picture under the same name.
const stored = parsePub(pubBytes).designPictures();
const [bullet] = pubDesignPictureNames(103, 2).needed; // 'WB01843_.GIF'
wall.addDesignObject(103, { x: 40, y: 440, width: 200, height: 120 }, 2, {
	pictures: { [bullet]: pngBytes, ...stored },
});
```

- The numbers of the wizards: logo (4), large calendar (35), dots (49), boxes (50), barbell (52), checkerboard (53), coupon (60), attention getter (61), slips to tear off (66), advertisement (68), small calendar (77), form for answers (79), masthead (105, for the web 102), pull quote (108, for the web 103), sidebar (107, for the web 104), table of contents (106), picture caption (109), e-mail button (133), marquee (150), accent box (151), punctuation (152), linear accent (153), accessory bar (154) and border (155). 134 and 136 are more buttons for the web, with designs 11 to 20 and 21 to 30.
- `shape.setDesign(design, options)` draws such an object again in another design. Texts keep their words, pictures and shapes that you added stay, and tints follow the colour scheme.
- `pictures` holds files by the names of the gallery. The refusal of a design names what is missing. You can give your own pictures under these names.
- `measure` fits the texts, as in `shape.fitText`. Without it they get a size in proportion.
- A calendar needs `month`. `title` replaces the name of the month. `shape.setCalendarMonth({ year, month })` lets a calendar show another month.
- `shape.setDesignOptions(choices, options)` changes choices beside the design: 8 with 1 is an advertisement without a logo, and 24 and 902 are the picture and the border of the first coupon. Other choices are refused.

## Navigation bars

```ts
const site = createPub();
site.publicationType = 'web';
const contact = site.addPage();
site.pages[0].addNavigationBar({
  name: 'main', x: 20, y: 20, design: 9, horizontal: true, buttonsInRow: 3,
  links: [{ text: 'Home', pageId: site.pages[0].id }, { text: 'Contact', pageId: contact.id }, { text: 'Shop', url: 'https://example.com/' }],
});
contact.addNavigationBar({ name: 'main', x: 20, y: 20 });
map.setLink({ url: 'https://example.com/map' });
```

- There are 26 designs with `small` or `large` buttons, or a bar of `text`. A name without links shows a bar again on another page. Publisher takes all bars of a name for one set and changes them together.
- `publication.navigationSets` lists the bars, and `shape.navigationBar` names the one that a group belongs to.
- `shape.setLink(link)` makes a whole shape a link; `null` removes it.

## Text that fits its frame

A frame can shrink its text, or fill itself with it. Publisher works out the size when it opens the file. To know it here, pass a function that returns the width of a piece of text and the height of a line in points:

```ts
const flyer = page.addTextBox({ x: 40, y: 560, width: 120, height: 40 }, 'Everything for a weekend outdoors');
flyer.text.format({ fontSizePoints: 24 });
flyer.textFit = 'shrink';
flyer.hyphenation = false;
const measure = (text, format) => ({ width: text.length * format.fontSizePoints * 0.5, lineHeight: format.fontSizePoints * 1.15 });
const shown = flyer.fitText(measure);
const rowHeights = tables[0].table.measureRows(measure);
```

- `shape.textFit` is `none`, `shrink` (smaller when the text runs over) or `bestFit` (smaller or larger).
- `shape.measureText(measure)` returns `fontSizePoints`, `lineCount`, `heightPoints`, `overflows` and the `lines` in this frame without a change. It follows columns, linked frames, vertical text, shapes, phonetic guides and horizontal text in the text, and shapes in front of the frame, also when the frame is turned or the text changes its size. `shape.fitText(measure)` also stores the size, as Publisher does.
- `lineHeight` is ascender + descender + line gap of the font. Fonts that Publisher shows take these from the typographic values of the OS/2 table. For text with shapes or phonetic guides in it, also return `descent`: the descender alone, for Arial `format.fontSizePoints * 431 / 2048`.
- `table.measureRows(measure)` returns the height each row needs, at least its stored one. Pass them to `table.setRowHeight` to store them.
- Pass `{ hyphenate: (word) => [3, 6] }` as a second argument to divide words after those characters where `shape.hyphenation` is on.

## WordArt, embedded files and freeforms

```ts
const banner = page.addWordArt({ x: 40, y: 400, width: 200, height: 50, text: 'Sale', style: 'wave1', fontName: 'Georgia' });
banner.setWordArt({ text: 'Big sale', bold: true });
banner.setFill({ color: { rgb: 'C00000' } });

const note = page.addObject({ x: 260, y: 400, width: 80, height: 50, data: fileBytes, fileName: 'prices.txt', preview: pngBytes });
const embedded = note.object.file.data;
note.replaceObjectFile(fileBytes, { fileName: 'new prices.txt' });

const roof = page.addFreeform([
  { type: 'move', x: 360, y: 450 },
  { type: 'line', x: 400, y: 400 },
  { type: 'line', x: 440, y: 450 },
  { type: 'close' },
]);
```

- `pptWordArtStyles()` lists the outlines WordArt can follow.
- `addObject` embeds a file with `data` or links to one with `path`. Without a `preview` its picture is drawn: the cells or chart of a workbook, the picture an Office file carries of itself, or an icon with its name. `shape.object` gives its kind, program, path and file, `shape.setObjectPath(path)` changes a link, and `shape.replacePicture(bytes)` changes the preview. Publisher shows a security notice when it opens some files with embedded or linked objects.
- `shape.path` is the outline of a freeform, and `shape.setPath(commands)` replaces it.
- `page.addFormControl(type, frame, settings)` adds a check box, option button, list box, text box, text area or button of a web form. `shape.formControl` reads the settings and `shape.setFormControl(change)` changes them.

## HTML fragments and form settings

```ts
const fragment = page.addHtmlFragment('<b>Open today</b>', { x: 300, y: 540, width: 120, height: 40 });
fragment.setHtml('<b>Closed today</b>');

page.addFormControl('button', { x: 300, y: 600, width: 80, height: 24 });
page.setFormSettings({ delivery: 'email', email: 'orders@example.com', subject: 'Order' });
```

- `shape.html` is the code of a fragment.
- `page.formSettings` says where the data of a web form goes: `delivery` is a file on the server, an e-mail or a program at a web `address`. The buttons of a page share these settings.

## Mail merge and catalogues

```ts
const letter = createPub();
letter.setMailMerge({ path: 'C:\\lists\\guests.csv', columns: ['Name', 'City', { name: 'Photo', type: 'picture' }] });
const greeting = letter.pages[0].addTextBox({ x: 72, y: 72, width: 300, height: 40 }, 'Dear ,');
greeting.text.insertField(5, { kind: 'merge', name: 'Name' });
letter.pages[0].addMergePicture('Photo', { x: 72, y: 130, width: 80, height: 80 });
const letters = letter.merge([{ Name: 'Ann', Photo: pngBytes }, { Name: 'Bo', Photo: pngBytes }]);

const catalog = createPub();
catalog.setMailMerge({ kind: 'catalog', path: 'C:\\lists\\goods.csv', columns: ['Item'] });
const area = catalog.pages[0].addMergeArea({ x: 72, y: 72, width: 200, height: 100 });
const item = catalog.pages[0].addTextBox({ x: 80, y: 80, width: 150, height: 30 });
item.text.insertField(0, { kind: 'merge', name: 'Item' });
area.addToMergeArea(item);
const goods = catalog.merge([{ Item: 'Tent' }, { Item: 'Stove' }, { Item: 'Lamp' }]);
```

- `publication.mailMerge` describes the list a publication names: its `path`, `table`, `connection`, `columns`, `filters` and `sort`. This library never opens that list; `publication.merge(records)` takes the records from you and returns a new publication.
- `readMergeList(bytes)` reads such records from a text file with commas, semicolons, tabs or bars between the values.
- `publication.merge(records, { applyFilters: true, types: { Age: 'number' } })` takes only the records that the stored filters let through, in the stored order, and `publication.selectMergeRecords(records)` returns them. `types` names the columns that hold numbers or dates; the publication does not say it. With `picture: (path) => bytes` the records can hold paths of pictures.
- `text.removeField` and `text.replaceField` change fields. A field that the text shows keeps its column in the list, so remove it first.
- `shape.mergeArea` gives the repeated shapes and how many fit on a page. `shape.removeFromMergeArea` and `shape.removeMergeArea` take them out again.
- `publication.setMailMerge(null)` removes the description when no field uses it.

## Shape effects

```ts
const badge = page.addShape('roundedRectangle', { x: 40, y: 470, width: 100, height: 60 });
badge.setShadow({ color: { rgb: '7F7F7F' }, offsetX: 4, offsetY: 4, opacity: 0.5 });
badge.setAdjustments([8000]);
badge.setFill({ gradient: { shape: 'linear', angle: 90, stops: [{ position: 0, color: { rgb: 'FFFFFF' } }, { position: 1, color: { rgb: '9DC3E6' } }] } });
badge.wrap = 'square';
badge.wrapDistances = { left: 6, top: 6, right: 6, bottom: 6 };

const photo = page.addPicture(pngBytes, { x: 160, y: 470, width: 60, height: 60 });
photo.setPictureFormat({ brightness: 0.6, colorMode: 'grayscale' });
photo.setCrop({ left: 0.1 });
photo.setPictureFormat({ recolor: { color: { rgb: '1F4E79' } } });

const glowing = page.addShape('ellipse', { x: 240, y: 470, width: 60, height: 60 });
glowing.setGlow({ color: { rgb: 'FFC000' }, radiusPoints: 8 });
glowing.softEdgePoints = 2;
glowing.setReflection({ distancePoints: 3 });
glowing.setThreeD({ depthPoints: 12, bevelTop: { type: 'circle', widthPoints: 6, heightPoints: 6 } });
```

- Fills can be solid, gradients, patterns or pictures, and fills and lines have an `opacity`.
- `shape.wrap`, `shape.wrapSide` and `shape.wrapDistances` control the text around a shape.
- `publication.addBorderArt(name, bytes)` stores art that repeats a WMF, EMF, PNG, JPEG, GIF, TIFF or BMP picture, or has an own one for each corner and side when you pass `{ topLeft, top, topRight, right, bottomRight, bottom, bottomLeft, left }`, and `shape.setBorderArt({ name, widthPoints })` draws it around a rectangle, text box or picture. `publication.borderArts` lists what the file has; the art that comes with Publisher is only there when a shape already uses it.
- `shape.setShadow` also makes inner, scaled, leaning, perspective, double and embossed shadows, with a `blurPoints`; `{ preset: 14 }` takes one from Publisher's menu.
- `shape.setGlow`, `shape.setReflection` and `shape.setThreeD` change only what you name and start from Publisher's usual values. `shape.glow`, `shape.softEdgePoints`, `shape.reflection` and `shape.threeD` read the effects.
- `shape.setSideLines({ left, top, right, bottom })` gives the sides of a rectangle or text box lines of their own, and `cell.setFill` fills a table cell with a pattern, gradient or picture.
- `null` removes an effect: `shape.setShadow(null)`, `shape.setGlow(null)`, `shape.setBorderArt(null)`.

## Create a publication

```ts
const created = createPub({ width: 500, height: 300, margin: 36, fontName: 'Georgia', fontSizePoints: 12 });
created.pages[0].addTextBox({ x: 36, y: 36, width: 200, height: 40 }, 'Hello');
const createdBytes = created.serialize();
```

Without options the page is US Letter with margins of one inch. The new file has one page, one master page, the styles Normal, Heading 1 to 3, Title and Body Text, and a colour scheme.

## Publisher 98 and 2000 files

`upgradePublisher98` writes the content into a new publication that can be edited like any other. The old bytes do not change, and `lost` names what the new file does not have or shows differently.

```ts
const upgrade = upgradePublisher98(pub98Bytes);
upgrade.document.pages[0].shapes[0].text.text = 'Edited';
const upgradedBytes = upgrade.document.serialize();
const lost = upgrade.lost;
```

Because of these losses `parsePub` does not convert on its own: it refuses the file and names this function, and `parseOle2` opens it as a `CfbDocument` with a diagnostic.

`readPublisher98` returns plain, read-only data, or `undefined` when the file has another format. A damaged file throws `PubFormatError`.

```ts
const older = readPublisher98(pub98Bytes);
const olderText = older?.stories.map((story) => story.text);
const olderFrames = older?.pages.flatMap((item) => item.shapes).map((shape) => shape.frame);
const changed = replacePublisher98Text(pub98Bytes, { storyId: older.stories[0].id, text: 'New footer' });
```

It covers pages and their masters, the colour scheme, shapes with form, frame, rotation, fill, lines and line ends, border art, pictures, embedded files, form controls, tables with cell formatting, linked frames, and text with character and paragraph formatting. `older.notRead` names what the file may hold beyond that. `replacePublisher98Text` takes a story id and an optional `start` and `end`, returns a new file, and changes nothing but that text; the new text looks like the text it replaces.

## Identify a file

`inspectLegacyPublisher` reports the container version, also for Publisher 98 and 2000 files, without decoding pages.

```ts
const inspection = inspectLegacyPublisher(pubBytes);
```

## Known limits

The Contents and Quill streams have no public specification. Their layout was learned by comparing files that Publisher saved before and after single changes, and values were checked against what Publisher reports. See [limitations](../limitations.md#publisher-pub).
