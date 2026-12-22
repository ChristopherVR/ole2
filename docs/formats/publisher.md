# Legacy Publisher

*PUB · PUBLISHER*

`parsePub` opens a publication in the format of Publisher 2002 and later as an editable `PubDocument`: pages, shapes, text, tables and pictures. `readPublisher98` reads files saved as Publisher 98 or 2000, and `replacePublisher98Text` changes their text.

## Read a publication

Positions and sizes are in points from the top left corner of the page, before rotation. Page and shape numbers count from 0; an `id` stays the same until the object is deleted.

```ts
import { inspectLegacyPublisher, parsePub, readPublisher98, replacePublisher98Text, UnsupportedOle2EditError } from '@christophervr/ole2';

const publication = parsePub(pubBytes);
const { width, height } = publication.pageSize;
const outline = publication.pages.map((page) => ({
  name: page.name,
  shapes: page.shapes.map((shape) => ({ type: shape.type, frame: shape.frame, text: shape.text?.text })),
}));
const tables = publication.pages.flatMap((page) => page.shapes).filter((shape) => shape.type === 'table');
const firstCell = tables[0].table.cell(0, 0).text.text;
```

- `shape.type` is `textBox`, `shape`, `picture`, `line`, `group`, `table`, `wordArt` or `other`. A group lists its members in `shape.children`.
- `publication.masterPages` are the master pages. `page.masterId` names the one a page uses, and `page.ignoreMaster` hides it.
- `publication.stories` lists every text once. Frames that continue one another share a story, and `shape.linkedShapeIds` lists them in order. The text of a table is one story.
- Paragraphs are separated by `\r` when read. Text you write may use `\n`.
- `publication.unsupportedObjects` lists stored objects that are kept but cannot be read.

## Edit text

```ts
const box = publication.pages[0].shapes.find((shape) => shape.type === 'textBox');
box.text.text = 'Summer sale\nStarts Monday';
box.text.format({ bold: true, fontSizePoints: 24, color: { rgb: 'C00000' } }, { start: 0, end: 11 });
box.text.formatParagraphs({ alignment: 'center', spaceAfterPoints: 6 });
box.text.addLink({ start: 19, end: 25 }, { url: 'https://example.com/' });
```

`text.runs` and `text.paragraphs` give `direct` formatting, stored in the text itself, and `effective` formatting, which includes the text style and defaults. Setting a property to `null` removes it, so that the style decides again.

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

## Publisher 98 and 2000 files

`readPublisher98` returns plain, read-only data, or `undefined` when the file has another format. A damaged file throws `PubFormatError`.

```ts
const older = readPublisher98(pub98Bytes);
const olderText = older?.stories.map((story) => story.text);
const olderFrames = older?.pages.flatMap((item) => item.shapes).map((shape) => shape.frame);
const changed = replacePublisher98Text(pub98Bytes, { storyId: older.stories[0].id, text: 'New footer' });
```

It covers pages, shape frames and rotation, solid fills, line width and colour, table grids and cell text, linked frames, and text with character and paragraph formatting. `older.notRead` names what the file may hold beyond that. `replacePublisher98Text` takes a story id and an optional `start` and `end`, returns a new file, and changes nothing but that text; the new text looks like the text it replaces. `parseOle2` opens these files as a `CfbDocument`.

## Identify a file

`inspectLegacyPublisher` reports the container version, also for Publisher 98 and 2000 files, without decoding pages.

```ts
const inspection = inspectLegacyPublisher(pubBytes);
```

## Known limits

The Contents and Quill streams have no public specification. Their layout was learned by comparing files that Publisher saved before and after single changes, and values were checked against what Publisher reports. See [limitations](../limitations.md#publisher-pub).
