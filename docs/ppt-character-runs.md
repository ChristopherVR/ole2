# PPT character and paragraph formatting

```ts
const document = parsePpt(bytes);
const text = document.slides[0]!.texts[0]!;

for (const run of text.runs) console.log(run.text, run.direct, run.effective);

text.formatCharacters(0, 5, { bold: true, fontSizePoints: 32, color: { scheme: 5 } });
text.formatParagraphs(0, text.text.length, {
	alignment: 'center',
	bullet: { character: '–', color: { rgb: '00B050' } },
});
text.runs[0]!.format({ bold: null }); // inherit again
```

## Reading

`text.runs` returns `PptCharacterRun` handles with UTF-16 `start`, `end`, `text`, `direct` and `effective`. `text.paragraphs` does the same for paragraphs. `direct` holds only what the text states itself. `effective` adds, in order, the main master's style for the kind of text and level, and the document defaults. Colours keep their scheme index next to the resolved `rgb`.

`runsStatus` is `decoded`, `absent` (no style record, so everything is inherited) or `unsupported` with a `runsDiagnostic`. `characterFormatAt(position)` works for text without a style record as well.

## Writing

| Character | Values |
| --- | --- |
| `fontSizePoints` | integer 1 to 4000 |
| `bold`, `italic`, `underline`, `shadow`, `emboss` | boolean |
| `color` | `{ rgb: 'RRGGBB' }` or `{ scheme: 0..7 }` |
| `fontName` | added to the font collection when new |
| `baselinePercent` | integer -100 to 100 |

| Paragraph | Values |
| --- | --- |
| `alignment` | `left`, `center`, `right`, `justify`, `distributed` |
| `level` | 0 to 4 |
| `lineSpacing`, `spaceBefore`, `spaceAfter` | `{ percent }` or `{ points }` |
| `leftMarginPoints`, `firstLinePoints` | 0 to 500, stored per level in the text's ruler |
| `bullet` | `visible`, `character`, `fontName`, `color`, `size`, `numbering: { scheme, startAt }` |

Runs are split at the edges of the range and merged again when equal. A missing style record is created. `null` removes a direct value. Margins apply to every paragraph of the same level in that text, because the format stores them per level. Handles stay valid across edits unless the run or paragraph they describe no longer exists.

`run.directFontSizePoints` remains available; it now also accepts a size where none was stored, and `undefined` to clear it.

## Checked against PowerPoint

PowerPoint 16 opened, saved and reopened decks with each kind of edit above, in slide, outline and notes text. The fonts, sizes, colours, alignment, levels, spacing and bullets it reported equalled the model's `effective` values before and after its own save. Rendering is not covered by these checks.
