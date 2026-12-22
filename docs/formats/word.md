# Legacy Word

*DOC · WORD 97–2003*

`parseDoc` returns a `DocDocument`, and `createDoc` makes a new, empty document to fill. Everything `readDocModel` reports as text or as character and paragraph formatting can be edited through it: the main text, table cells, headers and footers, footnotes, endnotes, comments, text boxes, field codes and results, bookmarks and styles, as well as section page setup, lists, tables, pictures and drawing objects. Parts of the file the edit does not concern are kept byte for byte.

## Text

`document.paragraphs` holds the main text. It splits only at paragraph marks, so the cells of a table are part of the entry after it; `document.stories[0].paragraphs` lists every cell paragraph on its own. Every other part has a container with `text` and `paragraphs`.

| Collection | Item |
| --- | --- |
| `stories` | Whole stories: main text, footnotes, headers, comments, endnotes, text boxes |
| `tables` | `rows`, their `cells`, and `tables` nested in a cell |
| `headersFooters` | Six slots per section with `section`, `kind`, `variant`, `inherited` |
| `footnotes`, `endnotes`, `comments`, `textBoxes` | One container each, with reference position, author or shape id. Notes and comments have `remove()`; notes have the typed `mark`; comments have the commented `scope`, `replies` and `reply(text)` |
| `lists` | List definitions; `levels[n].setFormat(change)` sets start, number format, text, alignment, indents and number formatting |
| `listInstances` | What paragraphs select with `ilfo`; `overrideLevel(level, change)` changes one instance only |
| `pictures`, `shapes` | Inline pictures; floating shapes, pictures and text boxes |
| `sections`, `facingPages` | Page setup per section with `properties` and `setFormat(change)`; separate odd and even headers |
| `fields` | `instruction` and `result`, `unlink()`, `remove()` |
| `bookmarks` | `name`, `text`, `remove()` |

- Text can have any length. `\r` or `\n` in it starts a new paragraph with the formatting of the edited one.
- Only the part that differs is replaced, so formatting and bookmarks in the unchanged part stay. New text takes the formatting of the text it replaces, or else of the character before it.
- `text` contains placeholders for things that are not text: pictures (`\u0001`), automatic note numbers (`\u0002`), comment marks (`\u0005`), drawing anchors (`\u0008`) and field marks (`\u0013` to `\u0015`). Keep them in the new text in the same order, or leave all of them out to replace the whole paragraph. The mark at the start of a note or comment is kept if you leave it out.
- `paragraph.insertBefore(text, options)`, `insertAfter(text, options)` and `remove()` work in every container. The last paragraph of a cell, note or section can be removed as long as another one remains.
- `replaceRange(cpStart, cpEnd, text)` replaces any character positions inside one story.
- Setting `text` of an empty header or footer slot creates it.

Fields, sections, notes, comments, bookmarks, text boxes, drawing anchors, content controls and proofing ranges after an edit are moved with their text.

## Character formatting

`run.setFormat(change)`, `paragraph.setCharacterFormat(change)` and `document.formatRange(cpStart, cpEnd, change)` accept bold, italic, underline style and colour, strike, caps, hidden, relief, super- and subscript, size, colour, highlight, fonts, spacing, position, scale, kerning and a character style. `null` removes the direct setting, so the style applies again. Runs are split where the range starts and ends. A font the document does not know is added to its font table.

`run.format` is the resolved formatting after defaults, styles and direct settings. The older `directBold`, `directItalic`, `directUnderline` and `directFontSizePoints` report and set direct values only.

## Paragraph formatting

`paragraph.setFormat(change)` and `document.formatParagraphs(cpStart, cpEnd, change)` accept alignment, indents, spacing, line spacing, keep and break rules, outline level, list instance and level, tab stops, borders, shading and a paragraph style (`styleId`). `null` removes the direct setting. `paragraph.format` is resolved, `paragraph.directFormat` is not.

`document.styles` lists the stylesheet. `style.setFormat({ character, paragraph })` changes a paragraph, character or table style for all its uses. `document.addStyle({ name, type, basedOn, character, paragraph })` adds one; its `istd` is the `styleId`.

## Tables

- `paragraph.insertTableBefore(options)` and `insertTableAfter(options)` add a table in any story that can hold one, also inside a cell. `table.remove()` deletes it.
- `row.insertBefore(texts)` and `row.insertAfter(texts)` add a row with the same cells, widths and borders; `row.remove()` deletes one. A vertical merge the row belongs to stays intact.
- `table.insertColumn(index, { texts })`, `deleteColumn(index)`, `setColumnWidths(widths)` and `cell.setWidth(twips)` change the columns.
- `cell.mergeRight(count)`, `mergeDown(count)`, `unmerge()` and `split({ columns })` or `split({ rows })` merge and split cells. The text of merged cells is kept.
- `table.setStyle(styleId)` names the table style. Word stores the look of a style in the cells as well, and that part is not recalculated.

```ts
import { createDoc, parseDoc } from '@christophervr/ole2';

const report = parseDoc(createDoc({ font: 'Arial', fontSizePt: 10, pageWidthTwips: 11906, pageHeightTwips: 16838 }));
const [heading] = report.paragraphs;
heading.text = 'Quarterly report\nSales by region';
heading.setFormat({ styleId: report.styles.find((s) => s.name === 'Heading 1').istd });
const table = report.paragraphs[1].insertTableAfter({
	rows: 3,
	columns: 2,
	texts: [['Region', 'Sales'], ['North', '120'], ['South', '95']],
	widthsTwips: [3000, 1500],
});
table.insertColumn(2, { texts: ['Change', '+4%', '-1%'] });
table.rows[0].setFormat({ isHeader: true });
table.rows[2].cells[1].mergeRight(1);
```

## Fields and links

`document.addField(cp, instruction, result)` stores a field such as `PAGE`, `REF name` or `DATE` with the result you give. `document.addHyperlink(cpStart, cpEnd, { url, anchor, text })` links existing text, or adds `text` when the range is empty. `field.unlink()` keeps the result as text and `field.remove()` deletes both.

## Pictures, shapes and text boxes

- `document.addPicture(cp, bytes, { widthTwips, heightTwips, alt })` adds a PNG, JPEG, EMF or WMF picture in the text. `picture.resize(size)`, `replace(bytes)` and `remove()` change it.
- `document.addTextBox(cp, text, options)`, `addShape(cp, options)` and `addFloatingPicture(cp, bytes, options)` add floating objects anchored in the main text or in a header or footer. Options are position, size, `relativeX`, `relativeY`, wrapping, rotation, fill, line and name.
- `shape.setFormat(change)` changes the same properties of an existing object, `shape.replacePicture(bytes)` its picture, and `shape.remove()` deletes it with its text. `shape.textBox` holds the text.

```ts
const at = report.paragraphs[0].cpStart;
report.addHyperlink(at, at + 9, { url: 'https://example.com/' });
report.addPicture(report.paragraphs[0].cpEnd - 1, pngBytes, { widthTwips: 1440, alt: 'Logo' });
const box = report.addTextBox(at, 'Draft', { leftTwips: 6000, topTwips: 0, relativeX: 'page', widthTwips: 2000, heightTwips: 600, fillColor: 'FFF2CC' });
box.setFormat({ lineColor: null });
box.textBox.text = 'Final';
```

## Lists and sections

```ts
const steps = report.addList({ levels: [{ text: '%1)' }] });
const last = report.paragraphs.at(-1);
last.insertAfter('First step\nSecond step');
for (const step of report.paragraphs.slice(-2)) step.setFormat({ ilfo: steps.ilfo, ilvl: 0 });
const landscape = report.addSectionBreak(report.paragraphs.at(-2).cpStart, { orientation: 'landscape', pageWidthTwips: 16838, pageHeightTwips: 11906 });
report.sections[0].headersFooters.find((h) => h.kind === 'header' && h.variant === 'default').text = 'Quarterly report';
const reportBytes = report.serialize();
```

`addListInstance(list)` gives paragraphs numbers of their own: `overrideLevel(0, { startAt: 1 })` starts them again. `section.removeBreak()` joins a section with the next one, whose page setup then applies. Headers can be added to a file that has none.

## How edits are written

Edits are transactional: a candidate file is built, read again and compared with the expected text and structure, and only then committed. Otherwise an `UnsupportedOle2EditError` with a `reason` is thrown, and bytes, `revision` and `dirty` stay as they were.

- Text of the same length that fits its place is patched in place.
- All other edits append the changed paragraphs with their own formatting pages, then rebuild the piece table and page tables. Existing pages are not touched, so formatting shared with other text cannot change.
- Handles stay valid while their item exists. After an item is deleted its handle throws `stale-…`. Run handles expire after every edit.

See [Limitations](../limitations.md#word-doc) for what is refused.

## Notes, comments, sections and table properties

- `document.addFootnote(cp, text)`, `addEndnote(cp, text)` and `addComment(cpStart, cpEnd, text, { author, initials, date })` add an item at main-text character positions and return its handle. A third argument to `addFootnote` or `addEndnote` is a typed mark such as `*` in place of a number. `remove()` deletes the mark, the text and, for a comment, its range and replies. `comment.reply(text, options)` answers a comment.
- `document.sections[0].setFormat({ pageWidthTwips, orientation, columnCount, titlePage, pageNumberStart })` changes page setup. Turning a page does not swap its width and height; set both.
- `row.setFormat({ isHeader, cantSplit, heightTwips, heightRule, alignment })` and `cell.setFormat({ verticalAlign, shading, borders })` update both row records Word keeps: the one for Word 2002 and later, and the one for older versions.

## Compatibility APIs

`readOleDocParagraphs` and `tryWriteOleDocParagraphEdit` remain available with their narrower rules. New code should use the document model.

## Example

```ts
import { parseDoc } from '@christophervr/ole2';

const document = parseDoc(docBytes);
const [title] = document.paragraphs;
title.text = 'A longer title';
title.setFormat({ alignment: 'center', spaceAfterTwips: 240 });
title.setCharacterFormat({ bold: true, sizePt: 18, color: '1F4E79', font: 'Georgia' });
title.insertAfter('A new paragraph');

document.tables[0].rows[1].cells[0].text = 'Total';
document.footnotes[0].text = 'Corrected source';
document.bookmarks.find((b) => b.name === 'Customer').text = 'Example Ltd';
const saved = document.serialize();
```
