# Legacy Word

*DOC · WORD 97–2003*

`parseDoc` returns a `DocDocument`. Everything `readDocModel` reports as text or as character and paragraph formatting can be edited through it: the main text, table cells, headers and footers, footnotes, endnotes, comments, text boxes, field codes and results, bookmarks and styles, as well as section page setup, list levels and table row and cell properties. Parts of the file the edit does not concern are kept byte for byte.

## Text

`document.paragraphs` holds the main text. Every other part has a container with `text` and `paragraphs`.

| Collection | Item |
| --- | --- |
| `stories` | Whole stories: main text, footnotes, headers, comments, endnotes, text boxes |
| `tables` | `rows`, their `cells`, and `tables` nested in a cell |
| `headersFooters` | Six slots per section with `section`, `kind`, `variant`, `inherited` |
| `footnotes`, `endnotes`, `comments`, `textBoxes` | One container each, with reference position, author or shape id. Notes and comments have `remove()`; comments have the commented `scope` |
| `lists` | List definitions; `levels[n].setFormat(change)` sets start, number format, text, alignment, indents and number formatting |
| `sections`, `facingPages` | Page setup per section with `properties` and `setFormat(change)`; separate odd and even headers |
| `fields` | `instruction` and `result` |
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

`document.styles` lists the stylesheet. `style.setFormat({ character, paragraph })` changes a paragraph or character style for all its uses.

## Table rows

`row.insertBefore(texts)` and `row.insertAfter(texts)` add a row with the same cells, widths and borders; `row.remove()` deletes one.

## How edits are written

Edits are transactional: a candidate file is built, read again and compared with the expected text and structure, and only then committed. Otherwise an `UnsupportedOle2EditError` with a `reason` is thrown, and bytes, `revision` and `dirty` stay as they were.

- Text of the same length that fits its place is patched in place.
- All other edits append the changed paragraphs with their own formatting pages, then rebuild the piece table and page tables. Existing pages are not touched, so formatting shared with other text cannot change.
- Handles stay valid while their item exists. After an item is deleted its handle throws `stale-…`. Run handles expire after every edit.

See [Limitations](../limitations.md#word-doc) for what is refused.

## Notes, comments, sections and table properties

- `document.addFootnote(cp, text)`, `addEndnote(cp, text)` and `addComment(cpStart, cpEnd, text, { author, initials, date })` add an item at main-text character positions and return its handle. `remove()` on a note or comment deletes its mark, its text and, for a comment, its range.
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
