# Legacy Word

*DOC · WORD 97–2003*

`parseDoc` returns a `DocDocument`, and `createDoc` makes a new, empty document to fill. Everything `readDocModel` reports as text or as character and paragraph formatting can be edited through it: the main text, table cells, headers and footers, footnotes, endnotes, comments, text boxes, field codes and results, bookmarks and styles, as well as section page setup, lists, tables, pictures, drawing objects, form fields, embedded objects, tracked changes and the AutoText entries of a template. Parts of the file the edit does not concern are kept byte for byte.

## Text

`document.paragraphs` holds the main text. It splits only at paragraph marks, so the cells of a table are part of the entry after it; `document.stories[0].paragraphs` lists every cell paragraph on its own. Every other part has a container with `text` and `paragraphs`.

| Collection | Item |
| --- | --- |
| `stories` | Whole stories: main text, footnotes, headers, comments, endnotes, text boxes |
| `tables` | `rows`, their `cells`, and `tables` nested in a cell |
| `headersFooters` | Six slots per section with `section`, `kind`, `variant`, `inherited` |
| `footnotes`, `endnotes`, `comments`, `textBoxes` | One container each, with reference position, author or shape id. `textBoxes` leaves out the free entries that Word keeps for later boxes (`free` in the parsed structure). Notes and comments have `remove()`; notes have the typed `mark`; comments have the commented `scope`, `replies` and `reply(text)` |
| `lists` | List definitions; `levels[n].setFormat(change)` sets start, number format, text, alignment, indents and number formatting |
| `listInstances` | What paragraphs select with `ilfo`; `overrideLevel(level, change)` changes one instance only |
| `pictures`, `shapes` | Inline pictures; floating shapes, pictures, text boxes, WordArt and groups |
| `sections`, `facingPages` | Page setup per section with `properties` and `setFormat(change)`; separate odd and even headers |
| `fields`, `entryFields` | `instruction` and `result`, `update()`, `unlink()`, `remove()`; entries for indexes and tables of contents (XE, TC, RD) |
| `formFields`, `objects` | Form fields; embedded and linked OLE objects and charts |
| `revisions`, `autoText`, `variables` | Tracked changes; AutoText entries of a template; document variables |
| `bookmarks` | `name`, `text`, `remove()` |
| `smartTags`, `xmlTags` | Smart tags and custom XML tags with `namespace`, `name`, `attributes`, position and `remove()` |

- Edits append to the file, so replaced and deleted content stays in it as unused bytes. Call `document.compact()` to rewrite the document with only what it still uses, for example before sharing it after removing text. `compact({ dropUnused: true })` also drops styles and fonts that nothing uses, names of authors who have no comment or tracked change left, and the list of who saved the file where. `serialize({ compact: true })` compacts each time you save. When a damaged file refuses, `compact({ dropDamaged: true })` leaves out the damaged tables and pictures that the text does not need and returns what they were.
- Text can have any length. `\r` or `\n` in it starts a new paragraph with the formatting of the edited one.
- Only the part that differs is replaced, so formatting and bookmarks in the unchanged part stay. New text takes the formatting of the text it replaces, or else of the character before it.
- `text` contains placeholders for things that are not text: pictures (`\u0001`), automatic note numbers (`\u0002`), comment marks (`\u0005`), drawing anchors (`\u0008`) and field marks (`\u0013` to `\u0015`). Keep them in the new text in the same order, or leave all of them out to replace the whole paragraph. The mark at the start of a note or comment is kept if you leave it out.
- `paragraph.insertBefore(text, options)`, `insertAfter(text, options)` and `remove()` work in every container. The last paragraph of a cell, note or section can be removed as long as another one remains.
- `replaceRange(cpStart, cpEnd, text)` replaces any character positions inside one story. Drawings anchored at the ends of the range stay, and so do comments on text before it. With `{ removeAnchors: true }` it also deletes the notes, comments, drawings, fields and XML tags in the range, as Word does with a selection. A comment on text goes when all of its text does; if a part stays, the comment stays on that part and the new text stands beside it. With `{ tidy: true }` it tidies up as Word does when its user deletes or types over a selection: a space is added between words that would run together or a superfluous one goes, a paragraph mark stays where Word keeps one, and the paragraph in which the range begins keeps its format. With `{ removeTables: true }` tables that lie wholly in the range go too; without it a range with a table is refused (`table-mark`).
- `document.addSmartTag(cpStart, cpEnd, { namespace, name, attributes })` marks text with a smart tag, and `addXmlTag(cpStart, cpEnd, { namespace, name, attributes, placeholder })` with a custom XML tag of Word 2003.
- Setting `text` of an empty header or footer slot creates it.
- Setting the `text` of a cell, header, footer or text box replaces everything in it, tables included. While changes are recorded, and with drawings, notes or comments inside, it is refused (`table-mark`, `drawing-anchor`, …).
- `field.unlink()` turns the fields in the result into text as well, and a link loses the look of one; `{ keepNested: true }` leaves both alone. A MACROBUTTON leaves its button text; SET and a hidden SEQ leave nothing. A check box, a drop-down list and other fields without a result are refused (`field-without-result`). `field.remove()` takes the bookmarks inside with it, and with `{ removeAnchors: true }` also notes, comments and drawings.
- `paragraph.remove()` takes the bookmarks that lie wholly in the paragraph with it, unless `recordChanges` is set.
- A DOC whose root entry has a damaged name opens, as in Word, and gets a valid name with the first edit. Other formats still refuse such a file.

Fields, sections, notes, comments, bookmarks, text boxes, drawing anchors, content controls and proofing ranges after an edit are moved with their text.

## Character formatting

`run.setFormat(change)`, `paragraph.setCharacterFormat(change)` and `document.formatRange(cpStart, cpEnd, change)` accept bold, italic, underline style and colour, strike, caps, hidden, relief, super- and subscript, size, colour, highlight, fonts, spacing, position, scale, kerning and a character style. `null` removes the direct setting, so the style applies again. Runs are split where the range starts and ends. A font the document does not know is added to its font table.

`run.format` is the resolved formatting after defaults, the table style, paragraph and character styles and direct settings. The older `directBold`, `directItalic`, `directUnderline` and `directFontSizePoints` report and set direct values only.

## Paragraph formatting

`paragraph.setFormat(change)` and `document.formatParagraphs(cpStart, cpEnd, change)` accept alignment, indents, spacing, line spacing, keep and break rules, outline level, list instance and level, tab stops, borders, shading and a paragraph style (`styleId`). `null` removes the direct setting. `paragraph.format` is resolved, `paragraph.directFormat` is not.

`document.styles` lists the stylesheet. `style.setFormat({ character, paragraph })` changes a paragraph, character or table style for all its uses. `document.addStyle({ name, type, basedOn, character, paragraph })` adds one; its `istd` is the `styleId`. With the name of a built-in style, such as `Title`, `List Bullet` or `Table Grid`, it becomes that style and has a look to start from. `document.addBuiltInStyles()`, or `createDoc({ builtInStyles: true })`, adds the usual ones. Built-in styles that the file has under a name in another language count as present; adding one of them again is refused (`style-exists`). `addBuiltInStyles({ all: true })`, or `builtInStyles: 'all'`, also adds the other 245 table styles, from Table Classic 1 to List Table 7 Colorful - Accent 6, and the list styles `1 / a / i`, `1 / 1.1 / 1.1.1` and `Article / Section`, with the definitions Word writes. That takes about 120 KB, so naming the ones you need in `addStyle` is often better. `addStyle({ name, type: 'list', list })` makes a list style of your own.

## Tables

- `paragraph.insertTableBefore(options)` and `insertTableAfter(options)` add a table in any story that can hold one, also inside a cell. `table.remove()` deletes it.
- `row.insertBefore(texts)` and `row.insertAfter(texts)` add a row with the same cells, widths and borders; each new cell looks like the first paragraph and the first character of its neighbour. `row.remove()` deletes one. A vertical merge the row belongs to stays intact.
- `table.insertColumn(index, { texts })`, `deleteColumn(index)`, `setColumnWidths(widths)` and `cell.setWidth(twips)` change the columns. A new column has the width and look of the column that moves to the right, or of the last one.
- `row.remove()`, `table.deleteColumn(index)` and `table.remove()` take the bookmarks inside with them, as Word does. They refuse to remove notes, comments and drawings unless you pass `{ removeAnchors: true }`.
- `cell.mergeRight(count)`, `mergeDown(count)`, `unmerge()` and `split({ columns })` or `split({ rows })` merge and split cells. The text of merged cells is kept, without an empty last paragraph. Columns of a divided cell share its paragraphs in order.
- `table.setStyle(styleId)` only names the table style. Word stores the look of a style in the cells as well: `table.applyStyle({ styleId, firstRow, lastRow, firstColumn, lastColumn, rowBands, columnBands })` works it out again. `replaceText: true` also removes direct text formatting that hides the style.
- `style.setFormat({ table })` and `addStyle({ type: 'table', table })` take `borders`, `shading`, `verticalAlign`, `rowsPerBand`, `columnsPerBand` and `parts`, such as `firstRow`, `oddRows` or `topLeft`, each with its own look and text formatting.

```ts
import { createDoc } from '@christophervr/ole2';

const report = createDoc({ font: 'Arial', fontSizePt: 10, pageWidthTwips: 11906, pageHeightTwips: 16838 });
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

`document.addField(cp, instruction, result)` stores a field such as `PAGE`, `REF name` or `DATE` with the result you give. `document.updateFields(options)` or `field.update(options)` works results out. `document.addHyperlink(cpStart, cpEnd, { url, anchor, text })` links existing text, or adds `text` when the range is empty. `field.unlink()` keeps the result as text and `field.remove()` deletes both.

`updateFields` handles REF, DATE, TIME, SEQ, IF, COMPARE, QUOTE, `=` formulas with bookmarks and table cells, document properties, DOCVARIABLE, and FILENAME when you give `fileName`, with the `\*`, `\#` and `\@` formats. REF also gives paragraph numbers (`\n`, `\r`, `\w`, with `\t` and `\p`). `now`, `datePicture`, `timePicture` and `locale` set what Word takes from the system, and `kinds` limits the update. It returns one entry per field with its `status`; a field that needs something you did not give, or a value that does not exist, keeps its result, and `reason` says why. NUMWORDS, NUMCHARS and similar counts are counted as Word does.

Page numbers come from your layout. `layout.pageNumber(cp)` returns the page of a character; PAGE, NUMPAGES, SECTIONPAGES and PAGEREF, tables of contents and of figures (TOC) and indexes (INDEX) are then built anew. `document.addEntryField(cp, 'XE "apple"')` adds an index entry. `include(request)` gives the text or picture for INCLUDETEXT, INCLUDEPICTURE and LINK, or `{ document }`, the bytes of a DOC whose content INCLUDETEXT takes in with its styles, lists, tables, pictures, notes, comments, drawings, embedded objects, controls and sections, and `answer(question)` the answer for ASK and FILLIN. A REF to a table, picture or note takes a copy of it; `referenceFormatting: true` gives referenced text its own formatting too.

```ts
const book = createDoc({ builtInStyles: true });
book.paragraphs[0].text = 'Contents\n\nFirst chapter\nSome text';
book.paragraphs[2].setFormat({ styleId: book.styles.find((s) => s.name === 'Heading 1').istd });
book.addField(book.paragraphs[1].cpStart, 'TOC \\o "1-3"');
const updates = book.updateFields({ layout: { pageNumber: (cp) => (cp < 10 ? 1 : 2), pageCount: 2 } });
```

 `document.setVariable(name, value)` changes the variables that DOCVARIABLE fields show.

`document.addFormField(cp, options)` adds a `text`, `checkbox` or `dropdown` form field with its bookmark. Its handle in `formFields` reads and changes the settings and the value, and `document.formsOnly` lets a reader fill in form fields only.

```ts
const form = createDoc();
form.paragraphs[0].text = 'Name: \nMember: \nCosts 12 and 30: ';
form.addField(form.paragraphs[2].cpEnd - 1, '= 12 + 30 \\# "0.00"');
form.addFormField(form.paragraphs[1].cpEnd - 1, { type: 'checkbox', name: 'Member', checked: true });
form.addFormField(form.paragraphs[0].cpEnd - 1, { type: 'text', name: 'Name', text: 'Ada' });
form.updateFields({ now: new Date(2026, 0, 31) });
form.formsOnly = true;
const formBytes = form.serialize();
```

## Pictures, shapes and text boxes

- `document.addPicture(cp, bytes, { widthTwips, heightTwips, alt })` adds a PNG, JPEG, GIF, TIFF, BMP, EMF, WMF or SVG picture in the text; GIF and TIFF are stored as PNG, as Word does, and SVG as EMF. `picture.resize(size)`, `replace(bytes)` and `remove()` change it.
- `document.addTextBox(cp, text, options)`, `addShape(cp, options)` and `addFloatingPicture(cp, bytes, options)` add floating objects anchored in the main text or in a header or footer. Options are position, size, `relativeX`, `relativeY`, wrapping, rotation, fill, line and name.
- `shape.setFormat(change)` changes the same properties of an existing object, `shape.replacePicture(bytes)` its picture, and `shape.remove()` deletes it with its text. `shape.textBox` holds the text.
- `document.groupShapes(shapes)` makes a group and `group.ungroup()` takes it apart. `group.members` lists the shapes in a group; each has `setFormat`, `replacePicture`, `textBox` and `remove()`, and `group.addMember(options)` adds one.
- `addShape(cp, { wordArt: { text } })` makes WordArt, and `setFormat({ wordArt })` changes it. `box.linkTo(next)` lets text run on into another, empty text box; `unlink()` ends that.

```ts
const at = report.paragraphs[0].cpStart;
report.addHyperlink(at, at + 9, { url: 'https://example.com/' });
report.addPicture(report.paragraphs[0].cpEnd - 1, pngBytes, { widthTwips: 1440, alt: 'Logo' });
const box = report.addTextBox(at, 'Draft', { leftTwips: 6000, topTwips: 0, relativeX: 'page', widthTwips: 2000, heightTwips: 600, fillColor: 'FFF2CC' });
box.setFormat({ lineColor: null });
box.textBox.text = 'Final';
```

## Embedded objects and charts

`document.objects` lists embedded and linked OLE objects with `progId`, `linked`, `showAsIcon`, `preview` and `file`, the bytes of the object. `document.addObject(cp, options)` embeds a file. Without a `preview` its picture is drawn: the cells or chart of a workbook, the picture an Office file carries of itself, or an icon with its name. `object.replace(options)`, `setPreview(picture)` and `remove()` change it. `document.addChart(cp, options)` embeds a Microsoft Graph chart with its data sheet, and `object.setChart(change)` edits one. Series can be added and removed also in charts with trend lines, error bars or a second axis; each of them stays with its series, and the last series left moves to the primary axis. Both draw the picture of the chart that stands in the text, as a metafile; `preview` or `setPreview` puts your own in its place.

`document.addControl(cp, { type: 'checkBox', caption: 'Agree', checked: true })` adds an ActiveX control of Microsoft Forms, with the size of `widthTwips` and `heightTwips`, `font`, `picture` and `mouseIcon` as in [Excel](./excel.md). `object.control` reads what a control holds, `object.controlName` its name, and `object.setControl(change)` changes it and draws its picture again. For a control of another library pass `{ classId, progId, state, preview }`: the state is what that library saves, `object.controlState` reads it and `object.setControlState(state, { preview })` changes it.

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

`addListInstance(list)` gives paragraphs numbers of their own: `overrideLevel(0, { startAt: 1 })` starts them again. `paragraph.listNumber` gives the number a paragraph shows, with its `text`, `value` and `level`. `section.removeBreak()` joins a section with the next one, whose page setup then applies. With `{ join: true }` text before the break runs on into the next paragraph, as in Word. As in Word, the headers and footers of the section stay only if the next one has none of its own; otherwise they go, with the drawings in them. In 58 random documents with 151 removed breaks Word 16 left the same headers and footers. Headers can be added to a file that has none.

## Tracked changes

`document.revisions` lists insertions, deletions and formatting changes with `author`, `date` and `text`. A list number that came or went in a file of Word 97 or 2000 is a `paragraphFormat` change with `numbering` set to `added` or `removed`. `accept()` and `reject()` settle one, `acceptAllRevisions()` and `rejectAllRevisions()` all of them. While `document.recordChanges` is set, edits of text, character and paragraph formatting, whole table rows, row and cell formatting and page setup, and new and removed drawings, are stored as tracked changes; as in Word, merged cells, comments, bookmarks and styles are not tracked, and of a new or deleted column only the new width of the table is. `document.trackChanges` is the switch Word itself follows.

```ts
const draft = createDoc();
draft.paragraphs[0].text = 'Delivery in May';
draft.recordChanges = { author: 'Reviewer', date: '2026-01-31T09:30' };
draft.paragraphs[0].text = 'Delivery in June';
draft.recordChanges = undefined;
const changes = draft.revisions.map((r) => [r.type, r.text]);
draft.acceptAllRevisions();
```

## Templates and AutoText

`document.isTemplate` turns a document into a template and back. A template can hold AutoText: `document.autoText` lists the entries, `addAutoText(name, { text, format })` adds one, `entry.remove()` deletes it, and `editAutoText((content) => …)` gives the text of all entries as a document that can be edited with everything on this page.

```ts
const template = createDoc();
template.isTemplate = true;
template.addAutoText('greeting', { text: 'Dear customer,', format: { italic: true } });
template.editAutoText((content) => content.replaceRange(5, 13, 'reader'));
const entries = template.autoText.map((entry) => entry.text);
```

## How edits are written

Edits are transactional: a candidate file is built, read again and compared with the expected text and structure, and only then committed. Otherwise an `UnsupportedOle2EditError` with a `reason` is thrown, and bytes, `revision` and `dirty` stay as they were.

- Text of the same length that fits its place is patched in place.
- All other edits append the changed paragraphs with their own formatting pages, then rebuild the piece table and page tables. Existing pages are not touched, so formatting shared with other text cannot change.
- Handles stay valid while their item exists. After an item is deleted its handle throws `stale-…`. Run handles expire after every edit.

See [Limitations](../limitations.md#word-doc) for what is refused.

## Notes, comments, sections and table properties

- `document.addFootnote(cp, text)`, `addEndnote(cp, text)` and `addComment(cpStart, cpEnd, text, { author, initials, date })` add an item at main-text character positions and return its handle. A third argument to `addFootnote` or `addEndnote` is a typed mark such as `*` in place of a number. `remove()` deletes the mark, the text and, for a comment, its range and replies. `comment.reply(text, options)` answers a comment. The built-in styles of the note and its mark are added when the document lacks them.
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
