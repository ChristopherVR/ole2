# Legacy Excel

*XLS · BIFF8, reading BIFF2 to BIFF7*

`parseXls` returns an `XlsDocument` with tab-order sheets and stable cell handles. Read-only snapshots come from `document.workbook`; every edit goes through the document, its sheets or its cells, and commits one revision.

## Creating

```ts
import { createXls } from '@christophervr/ole2';

const workbook = createXls(); // one empty sheet, `Sheet1`
const book = createXls({ sheets: ['Orders', 'Settings'], date1904: false });
const large = createXls({ defaultFont: { name: 'Calibri', size: 11 } });
book.sheets[0].setCell(0, 0, 'Item');
const bytes = book.serialize();
```

`createXls` returns an `XlsDocument` with empty worksheets, Arial 10 as the default font unless `defaultFont` names another, and the standard palette unless `palette` lists colours such as `['1F4E79', undefined, 'C00000']` for entries 8 to 63. Everything below works on it as on an opened file.

## Reading

`document.workbook` (also `readXlsWorkbook(bytes)`) holds sheets, cells, formula text, cached results, formats with fonts, fills and borders, merges, row and column layout, views, comments, hyperlinks, data validation, conditional formats, lists (tables), query tables, sheet filters, phonetic guides, protection, drawing objects and defined names. `cell.richText` splits a string at its formatting runs.

## Editing cells

Coordinates are zero-based. Ranges are `{ firstRow, lastRow, firstCol, lastCol }`, inclusive.

```ts
import { parseXls } from '@christophervr/ole2';

const document = parseXls(xlsBytes);
const sheet = document.sheets[0];

sheet.cell(1, 0).value = 'Unicode Ω 日本'; // existing cell, including one with a formula
sheet.cell(1, 1).value = null; // blank, format kept
sheet.cell(1, 2).remove(); // no record left
sheet.setCell(500, 3, 12.5); // any row and column, created when missing
sheet.setFormula(500, 4, 'SUM(D1:D501)*TaxRate', 99); // 99 is the optional cached result
sheet.cell(1, 0).formula = "=IF('My sheet'!A1>1,\"yes\",\"no\")";
sheet.setCells([
  { row: 0, col: 9, value: true },
  { row: 1, col: 9, formula: 'J1' },
]); // one revision, all or nothing

const saved = document.serialize();
```

- `sheet.cell(row, col)` still throws for a missing cell. `setCell`, `setFormula` and `setCells` create one, with the format of its row or column unless `xf` is given.
- `createCell` and `createNumericCell` refuse to overwrite an existing cell.
- `sheet.clearRange(range)` blanks a range and keeps its formats.
- Changing one cell of a shared formula leaves the other cells' formulas as they were.
- `sheet.setArrayFormula(range, formula, values?)` enters an array formula. Cells of an existing array formula or data table can only be cleared together.
- Merged ranges hide all cells but the first. Those followers accept only `null`.

Edits first try the smallest possible change to the stored bytes. Where that is not possible, the sheet's cell table is written again (`ROW`, cell records, `DBCELL`, `INDEX`, `DIMENSIONS`) and every absolute position in the workbook stream (`BOUNDSHEET`, `INDEX`, `EXTSST`) is updated. All other records are copied unchanged and in order. The result is read back and compared with the previous model before it is committed.

Changed and deleted text and pictures can stay in the file as unused bytes. Call `document.compact()` to rewrite the workbook without them, for example before sharing it after removing text. `compact({ changeHistory: true })` also drops the change history of a shared workbook, which is then no longer shared, and `compact({ externalValues: true })` the values kept for links to other workbooks, also in a workbook of Excel 5.0/95. Excel writes the name of the last user over the one before, so the end of a longer name can stay in a file; `compact()` clears it in every version. Refresh pivot tables first: they store a copy of their source rows.

## Formulas

Formula text uses English function names, commas and A1 references, as Excel's `Formula` property does. The leading `=` is optional. Supported are all operators, unions and intersections, references to other sheets of the workbook, defined names, array constants, all built-in BIFF8 functions, the Analysis ToolPak functions, and later functions such as `IFERROR` or `NORM.DIST` through hidden `_xlfn.` names.

Setting a formula does not calculate it. A formula without a supplied value stores 0. `document.recalculationRequired` reports that saved results may be stale. Files whose cells were written by the general path are marked so that Excel recalculates them on opening. The byte-minimal path leaves that mark alone; call `document.requestRecalculation()` to set it.

A formula can refer to another workbook as `[Book.xls]Sheet1!A1`, with a folder or URL in front of the bracket if it is not in the same folder: `'C:\data\[Book.xls]My sheet'!A1`. The file keeps the values that Excel last read from there. `workbook.externalBooks` lists them, and `setExternalCells` replaces them:

```ts
sheet.setFormula(0, 0, "'[Prices.xls]List'!B2*2");
document.setExternalCells('Prices.xls', 'List', [{ row: 1, col: 1, value: 2.5 }]);
document.setExternalName('Prices.xls', 'Rate', 'List!$B$2');
sheet.setFormula(6, 0, 'Prices.xls!Rate*2');
```

Without stored values, Excel shows `#REF!` until the user updates the links. This package never opens the other workbook.

`setExternalName` adds a name of the other workbook: `Prices.xls!Rate`, or `[Prices.xls]List!Rate` for a name that belongs to one sheet (`{ sheet: 'List' }`).

In R1C1 notation, a relative reference is an offset from the cell, so the same text fits every cell of a row or column:

```ts
for (const col of [1, 2, 3]) sheet.setFormulaR1C1(9, col, 'SUM(R1C:R[-1]C)');
sheet.cell(9, 1).formulaR1C1; // 'SUM(R1C:R[-1]C)', with formula 'SUM(B$1:B9)'
```

References to a list, such as `SUM(Goods[Price])`, `Goods[[#Totals],[Price]]` or `[@Price]*2` in a row of the list, are accepted. As in Excel, a `.xls` file stores the cells they mean, so `formula` reads `SUM(Sheet1!$B$2:$B$6)` afterwards.

Refused with a `formula` reason: unknown functions, names or sheets, rows or columns outside 65,536 × 256.

## Calculation

`document.recalculate()` calculates every formula and stores the results, so that readers that do not calculate show current values:

```ts
const sheet = document.sheets[0];
sheet.setCells([
  { row: 0, col: 0, value: 1200 },
  { row: 0, col: 1, formula: 'ROUND(A1*1.21,2)' },
  { row: 1, col: 1, formula: 'TEXT(TODAY(),"d mmm yyyy")' },
]);
const { calculated, changed, uncalculated } = document.recalculate({ now: new Date(2026, 0, 5) });
sheet.cell(0, 1).value; // 1452
sheet.cell(1, 1).value; // '5 Jan 2026'
```

It knows about 500 functions: the built-in functions, the Analysis ToolPak and the later functions that a `.xls` file can hold. Array formulas, shared formulas, data tables, defined names, 3-D references, both date systems and "precision as displayed" are followed.

Functions such as `UNIQUE`, `SORT`, `FILTER` and `TEXTSPLIT` need an array formula of a fixed size, set with `setArrayFormula`: a `.xls` file has no formulas that spill. In an ordinary formula, Excel takes one value of their result. `C1#` stands for the array formula that starts in C1. `LET` and `LAMBDA` cannot be stored; Excel itself writes `#VALUE!` in their place.

A formula that cannot be calculated keeps its stored result, and so does every formula that depends on it. `uncalculated` lists each of them with its `sheet`, `row`, `col` and a `reason` such as `function-not-supported: CUBEVALUE`, `circular-reference` or `depends-on-uncalculated-cell`. `document.recalculationRequired` becomes false only when the list is empty.

Options, all optional:

- `now`: the time that `NOW` and `TODAY` return.
- `random`: the source of `RAND` and `RANDBETWEEN`.
- `dateOrder`: `'mdy'`, `'dmy'` or `'ymd'`, for dates written as text, such as `"1/2/2020"`. Excel takes the order from the system's regional settings. Without the option, formulas that need it are not calculated.
- `currency`: the currency symbol in text and `DOLLAR` (default `$`, or that of `locale`).
- `locale`: the regional settings to calculate with, as a region such as `'de-DE'` or as an object with the settings that differ from English (United States). It decides the separators, month and day names, date order, currency, code page and the letters of formats in `TEXT`. `XLS_LOCALES` lists the regions, and `xlsLocale(region)` returns the settings of one.
- `externalWorkbook`: a function that gets the path of a link and returns that workbook, such as `parseXls(bytes).workbook`, or `undefined`. The values the file keeps of it are updated first, as by "Update Values" in Excel.
- `path`: where the workbook is, such as `'C:\\data\\Book.xls'` or a URL, for `CELL("filename")`, `CELL("address")` of another sheet and links that are stored relative to this workbook. A name without a folder stands for a workbook that was not saved yet.
- `resolver`: returns results of functions that need something outside the workbook: VBA and add-in functions, `WEBSERVICE`, `RTD`, `CUBEVALUE` and the like, `STOCKHISTORY`, and what `INFO` and `CELL` tell of the computer and the file. It gets `{ name, args, sheet, row, col }` and returns a value, rows of values, or `undefined` to leave the result to the file or, where that does not say, as stored. The calculation never loads anything itself, so get the data first. It is also asked for `FORECAST.ETS` and its relatives where the season that Excel finds, or its view of an uneven timeline, is not known.

```ts
const prices = parseXls(await load('Prices.xls')).workbook;
document.recalculate({
	locale: 'de-DE', // TEXT(1234.5,"#.##0,00") gives 1.234,50
	externalWorkbook: (path) => (path.endsWith('Prices.xls') ? prices : undefined),
});
```

`calculateAutomatically(options)` calculates at once and then after every edit that can change a result, always with the same options. `lastCalculation` holds the latest result, and `calculateAutomatically(false)` turns it off. When a calculation throws, for example in the `resolver`, its edit is undone too. Every edit takes the time of a whole calculation, so write many cells with one `setCells`. Values stored in charts still need `refreshCharts()`.

```ts
document.calculateAutomatically();
sheet.setCell(0, 0, 1500);
sheet.cell(0, 1).value; // 1815
```

Formula text names another workbook without its folder: `[Prices.xls]List!A1`. `parseXls(bytes, { externalPaths: true })` shows the folder as Excel does while that workbook is closed, `'C:\data\[Prices.xls]List'!A1`; a string instead of `true` is the folder of this workbook, for links that are stored relative to it. Names stand in quotes only where Excel needs them, so `Über!A1` has none.

To `CELL`, `ISFORMULA` and `FORMULATEXT` a workbook that `externalWorkbook` returns is open, and any other one is closed, which gives `#N/A` as in Excel. `CELL` without a reference tells about the selected cell of the sheet in front.

Circular references are errors until the workbook allows them, as in Excel. `setIteration` changes that, and `workbook.calculation` shows the settings:

```ts
document.setIteration({ iterate: true, maxIterations: 100, maxChange: 0.001 });
const { uncalculated: left } = document.recalculate({
  resolver: ({ name, args }) => (name === 'WEBSERVICE' ? pages.get(String(args[0])) : undefined),
});
```

The functions were compared with Excel 16 on more than 30,000 generated formulas. See [limitations](../limitations.md#excel-xls) for the functions left out and for differences in the last digits.

## Formatting and layout

```ts
sheet.cell(0, 0).setStyle({
  font: { bold: true, color: { rgb: '1F4E79' }, size: 14 },
  fill: { pattern: 'solid', fg: { rgb: 'FFF2CC' } },
  border: { bottom: { style: 'thin' } },
  alignment: { horizontal: 'center', wrap: true },
  numFmt: '#,##0.00',
});
sheet.cell(0, 0).setRichText([{ text: 'Plain ' }, { text: 'bold', font: { bold: true } }]);
sheet.mergeCells({ firstRow: 4, lastRow: 5, firstCol: 0, lastCol: 3 }, { discardValues: true });
sheet.unmergeCells(4, 0);
sheet.setRow(0, { height: 24 }); // points; null lets Excel fit the row to its content
sheet.setColumns(1, 3, { width: 18, hidden: false }); // characters
```

- `setStyle` changes only what the patch names. Equal formats are reused. BIFF8 limits apply: 4,000 cell formats, 512 fonts and 250 number formats.
- `cell.xf` can be set to another cell format of `document.workbook.xfs`.
- Assigning a string removes rich text runs from that cell. Other cells that share the string keep theirs.
- `mergeCells` refuses to hide values unless `discardValues` is set.

### Row heights

Excel fits rows without a height of their own when it opens the file. `measureRows` works out these heights, and `fitRows` stores them for programs that only read them; the rows still have no height of their own.

```ts
for (const { row, height, reason } of sheet.measureRows({ dpi: 96 })) {
  if (height === undefined) console.log(row, reason); // 'font', 'wrapped-text', 'turned-text' or 'text-effect'
}
sheet.fitRows({
  measureText: (text, font, pixels) => measure(text, font.name, pixels), // width in pixels, for fonts whose widths are not known here
  fontHeights: (font, pixels) => ({ ascent: 12, descent: 3, externalLeading: 0 }), // for fonts that are not known here
});
```

Heights depend on the resolution of the screen, as in Excel. They were compared with Excel at 96 and 144 dpi.

- Single lines are known in 94 fonts: those that come with Windows and Office, and the bitmap fonts MS Sans Serif, MS Serif, Courier, System, Fixedsys and Small Fonts. Text of up to 7.5 points at 96 dpi, or 5.5 at 144 dpi, has the same height in every font, because Excel shows it in Small Fonts.
- Wrapped and turned text needs the widths of the letters. They are known for the characters of code page 1252 in Aptos, Aptos Narrow, Arial, Arial Narrow, Calibri, Cambria, Courier New, Georgia, MS Sans Serif, MS Serif, Segoe UI, Tahoma, Times New Roman, Trebuchet MS and Verdana. For another font, or another character, pass `measureText`.
- A `reason` beside a height says that it can differ a little. Without a height, something that is needed is not known.

### Phonetic guides

```ts
sheet.cell(0, 0).value = '東京都';
sheet.cell(0, 0).setPhonetic({ runs: [{ text: 'トウキョウ', start: 0, length: 2 }], type: 'hiragana', visible: true });
sheet.cell(0, 0).phonetic?.runs;
sheet.cell(0, 0).setPhonetic(null);
```

What a call leaves out stays. The guide is dropped when the cell gets another text.

## Comments, links, validation and conditional formats

```ts
const b2 = { firstRow: 1, lastRow: 1, firstCol: 1, lastCol: 1 };
sheet.setHyperlink(b2, { target: 'https://example.com/', tooltip: 'Open' });
sheet.setHyperlink(b2, { location: "'My sheet'!A1" }); // replaces the first link
sheet.removeHyperlink(1, 1);

sheet.setComment(1, 1, { text: 'Check this', author: 'Reviewer', visible: false }); // adds or changes
sheet.setComment(1, 1, {
  richText: [{ text: 'Check ', font: { bold: true } }, { text: 'this' }],
  box: { width: 160, height: 60, fill: { rgb: 'FFF2CC' }, horizontal: 'center' },
});
sheet.setComment(1, 1, {
  box: {
    shape: 'cloudCallout',
    line: { color: { rgb: 'C00000' }, width: 1.5, dash: 'dash' },
    pattern: 'trellis',
    backColor: { rgb: 'FFFFFF' },
    opacity: 0.8,
  },
});
sheet.removeComment(1, 1);

sheet.addDataValidation([b2], { type: 'list', formula1: '"yes,no"', error: 'Pick one' });
sheet.replaceDataValidation(0, [b2], {
  type: 'whole',
  operator: 'between',
  formula1: '1',
  formula2: '$A$1',
});
sheet.removeDataValidation(0); // position in sheet.dataValidations

sheet.addConditionalFormat([b2], [
  {
    type: 'cellIs',
    operator: 'greaterThan',
    formula1: '100',
    style: { font: { bold: true }, fill: { pattern: 'solid', fg: { rgb: 'FFC7CE' } } },
  },
]);
sheet.addConditionalFormat([{ firstRow: 0, lastRow: 9, firstCol: 2, lastCol: 2 }], [
  {
    type: 'colorScale',
    colorScale: [
      { at: { type: 'min' }, color: { rgb: 'F8696B' } },
      { at: { type: 'percentile', value: 50 }, color: { rgb: 'FFEB84' } },
      { at: { type: 'max' }, color: { rgb: '63BE7B' } },
    ],
  },
  { type: 'dataBar', dataBar: { color: { rgb: '638EC6' }, max: { type: 'number', value: 100 } } },
  { type: 'iconSet', iconSet: { icons: '3TrafficLights1', reverse: true } },
]);
sheet.addConditionalFormat([{ firstRow: 0, lastRow: 9, firstCol: 3, lastCol: 3 }], [
  { type: 'expression', preset: 'aboveAverage', standardDeviations: 1, style: { font: { bold: true } } },
  { type: 'expression', preset: 'containsText', text: 'late', textMatch: 'beginsWith', style: { font: { strike: true } } },
  { type: 'expression', preset: 'lastMonth', style: { font: { italic: true } } },
]);
sheet.removeConditionalFormat(0); // position in sheet.conditionalFormats
```

- Relative references in rule formulas read from the first cell of the first range. BIFF8 does not allow references to other sheets here: give the cells a name with `document.defineName` and use the name. Unions, intersections and array constants are refused, as in Excel; add-in and VBA functions work.
- A cell has at most one validation rule. Overlapping rules are refused.
- A conditional format group holds up to three rules. `cellIs`, `expression` and `top10` rules have a style with font style and colour, borders, fill and number format. `colorScale`, `dataBar` and `iconSet` rules take their settings in the property of the same name.
- Colour scales, data bars, icon sets, top-10 rules and number formats exist in Excel 2007 and later. Excel 2003 ignores groups that hold them.
- `preset` makes an `expression` rule that Excel shows under a name, such as `aboveAverage`, `duplicateValues`, `containsText` or `lastWeek`. Its formula is made from the ranges, and a `formula1` passed with it is ignored. `aboveAverage` and `belowAverage` take `standardDeviations` (1 to 3); `containsText` takes `text` and `textMatch` (`contains`, `notContains`, `beginsWith`, `endsWith`). Excel stores `#VALUE!` as the formula of `lastMonth` and `nextMonth` in this format; the package writes a working formula instead, which has not been confirmed in Excel.
- References in the values of colour scales, data bars and icon sets must be absolute.
- A `between` rule in a group with number formats needs an absolute `formula2`, because Excel drops the rule otherwise.
- A changed comment keeps everything that the call leaves out. Changing `text` drops the runs inside it; `richText` sets them. A new comment gets Excel's default box beside the cell.
- `box` takes a position (`row`, `col`, `offsetX`, `offsetY`), a size (`width` and `height` in points, or the corner cell `to`), `placement`, `fill`, `opacity`, `pattern` with `backColor`, `gradient`, `picture`, `line`, `shape`, `horizontal`, `vertical` and `autoSize`. `shape` is the name of a preset outline, or `textBox`; `line` takes `visible`, `color`, `width` in points, `dash` and `opacity`; `gradient` takes `shape` (`linear` or `rectangular`), `angle`, `center` and `stops`, and `picture` an image file as `data`, repeated with `tile: true`; neither goes with `fill`. `null` for any of the three goes back to one colour, and so does `fill` on a box with a gradient or picture. With `autoSize`, Excel fits the box to its text when it opens the file. `sheet.comments` reports the same settings, with the position as `anchor`.
- A hyperlink does not change the text or style of its cell.

## Pictures

```ts
const logo = sheet.insertPicture(pngBytes, { row: 1, col: 6 }); // the image's own size
sheet.insertPicture(emfBytes, {
  row: 10,
  col: 6,
  width: 144, // points
  height: 72,
  name: 'Drawing',
  description: 'Alternative text',
  placement: 'moveAndSize', // or 'move' (default), 'free'
});
logo.place({ row: 2, offsetX: 6, width: 120 }); // whatever is left out stays
logo.place({ to: { row: 8, col: 9 } }); // stretch to the corner of a cell
logo.adjust({
  crop: { left: 0.1, right: 0.1 }, // fractions of the image
  rotation: 15,
  brightness: 0.2, // -1 to 1, like contrast
  colorMode: 'grayscale', // 'automatic', 'blackAndWhite' or 'watermark'
  line: { color: { rgb: '336699' }, width: 1.5 },
});
logo.replace(jpegBytes); // same position and size
logo.name = 'Logo';
sheet.insertPicture({ link: 'https://example.com/plan.png', data: pngBytes }, { row: 20, col: 6 });

for (const picture of sheet.pictures) {
  picture.format; // 'png', 'jpeg', 'bmp', 'emf', 'wmf', 'pict' or 'tiff'
  picture.data; // the image file
  picture.anchor; // the cells it reaches from and to
  picture.bounds; // points from the corner of the sheet
}
logo.remove();
```

- PNG, JPEG, BMP, EMF and placeable WMF files can be stored. SVG files are converted to EMF. GIF and TIFF files are converted to PNG, as Excel does; of an animation only the first image is kept. The same image is stored once, and dropped when no picture uses it any more.
- XLS stores the cells an object reaches from and to, not its size. Points are converted with the column widths Excel has at 96 dpi; on other screens Excel rounds columns differently, so its size can deviate by a few percent. Set `document.screenDpi`, such as 144 for a display scale of 150%, to get exact sizes there. Pictures of charts that Excel 2007 or later never saved, and the place of shapes in them, follow it too. Changing column widths or row heights through the document stretches the pictures above them.
- `insertPicture` also takes what `adjust` takes, with `flipH`, `flipV`, `contrast` and `transparentColor`. `replace` shows the whole new image, so it drops the cropping.
- With `link`, Excel loads the image from a file or address when it opens the workbook. `data` stores a copy as well; without it the picture needs a size, and nothing shows where the link cannot be followed. This package never follows the link.
- A picture inside a group can be moved, resized and removed; the group then reaches around its other members. `groupId` in its snapshot names the group.
- The previews of embedded objects and ActiveX controls are not listed here, but with their object.

## Shapes

```ts
const box = sheet.insertShape('roundedRectangle', {
  row: 2,
  col: 1,
  width: 120, // points
  height: 40,
  fill: { color: { rgb: 'DDEBF7' } },
  line: { color: { rgb: '1F4E79' }, width: 1.5, dash: 'dash' },
  text: { text: 'Start', font: { bold: true, size: 12 } },
});
const note = sheet.insertShape('textBox', { row: 2, col: 6, width: 100, height: 40, text: { formula: 'Data!$A$1' } });
const arrow = sheet.insertConnector('elbow', { shapeId: box.id, site: 3 }, { shapeId: note.id, site: 1 }, { line: { end: { type: 'triangle' } } });
sheet.insertConnector('line', { row: 8, col: 1 }, { row: 8, col: 6, offsetX: 20 });
sheet.insertFreeform({ steps: [{ move: [0, 0] }, { line: [60, 20] }, { curve: [70, 30, 40, 50, 0, 40] }, { close: true }] }, { row: 14, col: 1 });
sheet.insertWordArt('Draft', { row: 10, col: 1, type: 'textWave1', size: 48, fill: { color: { rgb: 'C00000' } } });

box.text = 'Begin';
box.format({ rotation: 15, fill: { gradient: { angle: 90, stops: [{ position: 0, rgb: 'FFFFFF' }, { position: 1, rgb: '9DC3E6' }] } } });
note.place({ row: 6 }); // the connector follows
arrow.connect({ to: { row: 4, col: 8 } });

const group = sheet.groupShapes([box.id, note.id], 'Pair'); // ids of shapes, pictures or charts
box.place({ width: 90 }); // members stay editable, and the group follows
group.order('back');
group.ungroup();

for (const shape of sheet.shapes) {
  shape.kind; // 'shape', 'freeform', 'line', 'connector', 'textBox', 'wordArt' or 'group'
  shape.type; // preset, such as 'rectangle'
  shape.text;
  shape.bounds; // points from the corner of the sheet, before rotation
  shape.connectionSites; // points where connectors can hold on, by site number
  shape.snapshot; // fill, line, text, adjustments, connections, members, ...
}
note.remove();
```

- `xlsShapeTypes()` lists the presets of `insertShape`, `xlsWordArtTypes()` those of `insertWordArt`. `insertFreeform` draws an outline of moves, lines, cubic Bezier curves and closed parts in points, or in a space of `width` by `height` that is stretched over the shape. `shape.snapshot.path` reads it and `shape.setPath` replaces it. Arcs and points from formulas are read as curves and points.
- A `fill` is a `color`, a `gradient`, a `pattern` with `color` and `backColor`, or a `picture`; `opacity` and `visible` apply to each. Colours are `rgb`, or `index` for an entry of the workbook's palette.
- `shape.connectionSites` lists where connectors can hold on; the index is the `site`. Rectangles, text boxes, pictures and diamonds have four, counterclockwise from the top, and every preset has its own. Presets with moved handles have their sites where the handles put them, freeforms one at every end of a line or curve, and WordArt four. Excel gives groups none (`group-has-no-connection-sites`): connect to a member. Connectors in a group, or turned ones, do not follow a moved shape.
- Text that comes from a cell shows the value the cell has when the link is set, until Excel updates it. The link is a formula: it follows renamed sheets.
- Excel 2007 and later store a second copy of a shape beside the records and prefer it. It holds effects that only those versions know, such as a glow. Changes to the look, text, outline, place and group of a shape go into that copy too, so the effects stay. Where the copy cannot follow, or no longer fits the records, it is removed and Excel shows the records: a type that Excel draws as a freeform (heart, arc, trapezoid and others), WordArt of Excel 2003, a shape in a group that has its own copy, and a file that Excel 2003 or older saved last.
- Excel 16 shows WordArt as a shape with a text effect of the same form.

## Form controls

```ts
const check = sheet.insertControl('checkBox', { row: 2, col: 5, text: 'Paid', checked: true, linkedCell: 'H1' });
const list = sheet.insertControl('dropDown', { row: 4, col: 5, listRange: 'Data!$A$2:$A$5', value: 2, linkedCell: 'H2' });
sheet.insertControl('listBox', { row: 6, col: 5, items: ['Red', 'Green'], selection: 'multiple', selected: [1] });
sheet.insertControl('scrollBar', { row: 2, col: 8, min: 0, max: 200, step: 5, page: 20, horizontal: true });
sheet.insertControl('button', { row: 12, col: 5, text: 'Update', macro: 'Module1.Update' });
sheet.insertControl('groupBox', { row: 14, col: 5, width: 120, height: 60, text: 'Size' });
sheet.insertControl('optionButton', { row: 15, col: 5, text: 'Small', width: 80 });

check.set({ checked: false }); // H1 becomes FALSE
list.set({ value: 3, dropDownLines: 4 });
list.place({ row: 5, width: 120 });
for (const control of sheet.controls) {
  control.kind; // 'button', 'checkBox', 'optionButton', 'label', 'spinner', 'scrollBar', 'listBox', 'dropDown', 'groupBox', ...
  control.snapshot; // value, checked, linkedCell, listRange, items, macro, ...
}
check.remove();
```

- The value of a control is also written to its linked cell, as Excel does. When Excel opens a file, the cell decides, so after changing such a cell set the control too.
- Option buttons work together when they are in the same group box, or in none, and then share one linked cell with the position of the checked one. Moving a button to another box changes its group.
- `macro` names a macro of the VBA project, also in `format()` of a shape. The name is not checked and the macro never runs here.
- Items in `selected` and `value` count from 1. A `null` removes `linkedCell`, `listRange` or `macro`.
- The arrows of filters, pivot tables, lists and validation belong to those features and are not listed. Edit boxes and dialog frames of Excel 5 dialog sheets are read and changed, but not created.

## Embedded objects

Embedded files, links to files, pictures of cells and ActiveX controls are all in `sheet.oleObjects`.

```ts
const preview = pngBytes; // the picture that shows the object
const file = createXls({ sheets: ['Inner'] }).serialize();
const book = sheet.insertOleObject({ data: file, preview, row: 2, col: 1 });
const note = sheet.insertOleObject({ data: new TextEncoder().encode('Text'), fileName: 'note.txt', preview, icon: true, row: 8, col: 1 });

for (const object of sheet.oleObjects) {
  object.kind; // 'embedded', 'linked', 'activeX' or 'camera' (a picture of cells)
  object.progId; // such as 'Excel.Sheet.8' or 'Package'
  object.file?.data; // the embedded file, with `type` and, for packages, `name`
}
note.replace({ data: new TextEncoder().encode('More text') });
book.place({ width: 200, height: 100 });
book.remove(); // with its file and preview

const link = sheet.insertOleObject({ path: 'C:\\data\\Prices.xlsx', preview, row: 14, col: 1 });
link.path; // 'C:\\data\\Prices.xlsx'
link.replace({ path: 'C:\\data\\Prices 2.xlsx', autoUpdate: true });

const done = sheet.insertActiveX('checkBox', { row: 20, col: 1, caption: 'Done', checked: true, linkedCell: 'H1' });
done.control?.checked; // true
done.setControl({ caption: 'Finished', checked: false }); // and H1 becomes FALSE
done.setControl({ font: { name: 'Arial', size: 9, bold: true }, picture: pngBytes, picturePosition: 'leftCenter' });
```

- Word, Excel and PowerPoint files, binary or OOXML, open in their application. Other files need a `fileName` and become a package that opens like the file itself.
- `preview` is optional. Without it the picture is drawn: the cells or chart of a workbook, the picture an Office file carries of itself, or an icon with the name of the file and a sign for its kind. The cells are shown with their conditional formats, shapes with shadows and picture fills, WordArt, and pictures with their brightness, contrast and colours; rules such as "today" are decided on the day the picture is drawn. `icon: true` always draws the icon. The picture does not follow the file; Excel draws a new one when the object is edited there.
- `replace` takes a file of the same kind.
- `insertOleObject({ range: 'Data!$A$1:$B$3', preview, … })` adds a live picture of cells (the camera of Excel), and `replace({ range })` shows other cells. Excel draws it again when it opens the file.
- Copying a sheet copies its embedded files. A linked object and its copy share a link until one of them gets another path.
- A linked file is not opened and need not exist. Excel draws a new preview when the link is updated, on request or with `autoUpdate`. `part` links to a part of the file, such as `Sheet1!R1C1:R3C2` of a workbook, or a bookmark of a document: `insertOleObject({ path, part, preview, … })`. To move such a link, name the part in the new file too: `replace({ path, part })`, or `part: null` for the whole file.
- `insertActiveX` adds the controls of Microsoft Forms: `commandButton`, `label`, `textBox`, `checkBox`, `optionButton`, `toggleButton`, `comboBox`, `listBox`, `spinButton`, `scrollBar` and `image`. Lists take their items from `listRange`. `control` reads what a control holds and `setControl` changes it, with the preview and the linked cell. `font`, `textAlign`, `picture`, `picturePosition`, `mouseIcon` and, for images, `pictureSizeMode` set the looks; `null` removes a font or picture. The drawn preview shows bitmaps and PNG files, and only frames other pictures until Excel draws the control. Controls of other libraries keep their data as it is.
- `insertCustomActiveX` adds a control of another library from its class id and the state that the control itself has saved. This package does not check the state. `activeXState` reads it, also of controls in the file, and `setActiveXState` replaces it:

```ts
const slider = sheet.insertCustomActiveX({
  progId: 'MSComctlLib.Slider.2',
  classId: '{F08DF954-8592-11D1-B16A-00C0F0283628}',
  state, // what the control wrote; `kind: 'storage'` for controls that save a compound file
  preview,
  row: 24,
  col: 1,
});
slider.setActiveXState(otherState);
```

## Charts

```ts
const chart = sheet.insertChart(
  {
    type: 'column', // or 'bar', 'line', 'area', 'pie', 'scatter', 'bubble', 'radar', …
    grouping: 'stacked', // or 'standard' (default), 'percent'
    title: 'Sales by month', // or { formula: 'Data!$A$1' }
    legend: 'bottom', // 'right' by default, null for none
    series: [
      { name: { formula: 'Data!$B$1' }, values: 'Data!$B$2:$B$5', categories: 'Data!$A$2:$A$5' },
      { name: 'Target', values: 'Data!$C$2:$C$5', categories: 'Data!$A$2:$A$5', fill: { rgb: 'FF9900' } },
    ],
    axes: { value: { title: 'Pieces', min: 0, numFmt: '0' } },
  },
  { row: 6, col: 0, width: 360, height: 216 },
);

chart.setTitle('Sales');
chart.setLegend('right');
chart.setAxis('value', { max: 50, majorUnit: 10, minorGridlines: true }); // null means automatic
chart.setSeries(0, { values: 'Data!$B$2:$B$4', line: { rgb: '333333', weight: 'medium' } });
chart.setGroup(0, { type: 'line', grouping: 'standard' });
chart.setSeries(0, { marker: { type: 'circle', size: 7, rgb: '336699' }, smooth: true });
chart.addSeries({ name: 'Third', values: 'Data!$C$2:$C$5' });
chart.removeSeries(2);
chart.setArea('plot', { fill: { type: 'none' } });
chart.addTrendline(0, { type: 'linear', forward: 1, showEquation: true });
chart.setErrorBars(0, 'y', { type: 'percent', amount: 5 }); // null removes them
chart.setSeries(1, { labels: { value: true, position: 'above' } });
chart.setPoint(1, 0, { labels: { text: 'First' } });
chart.setSeries(1, { type: 'column', secondary: true }); // a combined chart
chart.setDataTable({ legendKeys: false });
document.refreshCharts(); // read changed cells again
chart.place({ row: 8 });

const callout = chart.insertShape('textBox', { left: 200, top: 10, width: 90, height: 24, text: 'Peak' });
const spot = chart.insertShape('ellipse', { left: 150, top: 60, width: 20, height: 20, fill: { visible: false } });
chart.insertConnector('straight', { shapeId: callout.id, site: 2 }, { shapeId: spot.id, site: 0 });
const stamp = chart.insertPicture(pngBytes, { left: 10, top: 10, width: 40, height: 30 });
stamp.replace(pngBytes);
callout.place({ left: 220 });
chart.shapes.map((shape) => shape.text);

for (const item of sheet.charts) {
  item.type;
  item.title?.text;
  item.series.map((series) => series.values.formula);
  item.axes.value?.max; // undefined when automatic
}

const pie = document.addChartSheet('Share', {
  type: 'pie',
  series: [{ values: 'Data!$B$2:$B$5', categories: 'Data!$A$2:$A$5' }],
});
pie.charts[0].setPoint(0, 1, { fill: { rgb: 'CC0000' }, explosion: 15 }); // one slice
chart.remove();
```

- References name their sheet and are stored as absolute. A defined name or a union such as `(Data!$B$2:$B$3,Data!$B$7)` works too. In a scatter chart `categories` are the horizontal values.
- `series[].values.cache` holds the values stored with the chart. They do not follow later cell edits until `chart.refresh()` or `document.refreshCharts()`; Excel also updates them when it opens the file. Instead of a reference, `values`, `categories` and `bubbleSizes` take an array of literal values.
- Every type of Excel 97-2003 can be created and turned into the others: also `bubble`, `radar`, `filledRadar`, `surface`, `pieOfPie`, `barOfPie`, and `stock` for three or four series (high, low, close, with the opening price first). A stock chart is stored, and read back, as a line chart with `highLowLines` and `upDownBars`. `options: { view3d: {} }` makes a 3-D chart.
- A series with a `type` or `secondary: true` of its own makes a combined chart. Column, line and area share axes; a type that cannot share them moves to the free axes. Bars combine with the other types only on the other axes, and bubbles only with bubbles on the other axes. As in Excel, surface and 3-D charts cannot be combined (`chart-types-cannot-be-combined`).
- Series can be added to and removed from every chart, also with trend lines, error bars or a second axis. When only series on the second axis are left, they move to the first one, as in Excel.
- As in Excel, trend lines and error bars are lost when a chart gets a type that cannot show them. 3-D charts take neither, and stacked series take no trend lines; `setGroup(0, { view3d: null })` makes a 3-D chart flat.
- The series of a pivot chart can be formatted, given another type or the secondary axes, labels, trend lines and error bars. As in Excel their names and data come from the pivot table, so those, new series, and scatter and bubble types are refused (`pivot-chart`). Refreshing or changing the table gives the chart the new results, with a last point for the total row as in the files Excel saves; removing the table leaves a plain chart with the last ones, without the point for the total row.
- `chart.shapes` lists the shapes, text boxes, lines, WordArt and groups drawn inside a chart or chart sheet. They have the same methods as those of a sheet, but `left` and `top` in points from the corner of the chart instead of a cell, and keep their place when the chart changes size. `chart.pictures` and `chart.controls` list the others.
- Excel keeps shapes in place relative to the plot area. A chart that Excel has not saved yet stores the place that Excel is expected to give it, so such a shape can show a point or so off.
- `setAxis('value', { line: false })` hides the line of an axis and keeps its labels. `hidden: true` takes the whole axis away, as deleting it does in Excel; its gridlines stay.
- `fill` also reports what Excel 2007 and later store: `gradient`, `pattern` with `backRgb`, and `picture`. `titlePlace`, `legend.place`, `plotArea.place` and the `place` of labels tell where someone moved a part. These are read only.
- The colours of lines and texts are those that Excel 2007 and later store, not the nearest one of the palette. A line whose width is not one of the four named weights has its `width` in points, and one with a dash of Excel 2007 or later its name in `dash`, such as `sysDash`. `titleOverlay` and `legend.overlay` tell that the part lies over the plot area, and `placeholderTitle` that the chart has a title without a text, which Excel shows as “Chart Title”. These are read only too.
- Fills, marker interiors and the lines of line and scatter charts keep any colour. Marker borders, and borders around a filled area, get the nearest palette colour. Formatting that only Excel 2007 and later know, such as a gradient or shadow, is replaced by the plain formatting of an element once that element is formatted here.
- `chart.pictures` and `insertPicture` work in every chart. Form controls (`chart.controls`, `insertControl`) stand only on chart sheets, as in Excel, and name cells with their sheet; ActiveX controls and embedded objects cannot be in a chart.

## Sheets and names

```ts
document.sheets[0].name = 'Budget 2025';
document.sheets[2].state = 'hidden'; // 'visible', 'hidden' or 'veryHidden'
const added = document.addSheet('Notes', 0); // position is optional
added.move(2);
added.remove();
const copy = document.sheets[0].copy(); // `Budget 2025 (2)`, next to the original
document.sheets[0].copy('Archive', 0); // name and position are optional
document.defineName('Rate', "'Budget 2025'!$B$2");
document.defineName('Local', '1+1', { sheet: 1 });
document.removeName('Rate');
```

Formulas, charts and names follow a renamed sheet. Text does not: `INDIRECT` arguments and the location of internal hyperlinks keep the old name, as in Excel. A name that a formula uses cannot be removed.

A copy holds the cells, formats, layout, merges, comments, links, rules, pictures, shapes, controls, embedded files, charts and pivot tables of its sheet. References to the copied sheet, in formulas, rules, charts and names, point at the copy. As in Excel, names that belong to the sheet or refer to it get a copy that is local to the new sheet. In the copy, a reference over several sheets, such as `SUM(Jan:Mar!A1)`, keeps its range when the sheet lies between the two, and becomes `#REF!` when it is one of them. Lists get a new name, such as `Items4`. Query tables keep their connection, and pivot tables their source data. Custom views do not include the copy. Chart sheets can be copied too. Refused are sheets with a list of a SharePoint server (`sheet-has-sharepoint-list`).

In a workbook with a VBA project, the copy gets a copy of the sheet's document module, named like `Sheet3`, and removing a sheet removes its module. Macros are not run or checked: code that names the removed module no longer compiles, and a digital signature of the project is removed, because it no longer fits. See [VBA projects](./vba.md) for the macros themselves.

Sheet handles stay on their sheet when tabs move. After `remove()`, a handle has index -1 and references to the sheet read as `#REF!A1`. Refused are removing the last visible sheet and a sheet whose local name another sheet uses.

## Lists and filters

```ts
// Headers in the first row: Item, Price, Quantity, Sum
const area = { firstRow: 0, lastRow: 5, firstCol: 0, lastCol: 3 };
sheet.addList({ range: area, name: 'Goods', style: 'TableStyleMedium2', totalRow: true, columns: { Price: { total: 'average' } } });
sheet.setFormula(0, 5, 'SUM(Goods[Price])');
sheet.updateList('Goods', {
  range: { ...area, lastRow: 9 }, // all its cells, with header and total rows
  columns: {
    Price: { filter: { type: 'custom', criteria: [{ operator: '>', value: 4 }] } },
    Sum: { formula: '[@Price]*[@Pieces]', total: 'sum' }, // with the new names
    Quantity: { name: 'Pieces' },
  },
});
sheet.lists[0].fields; // columns with total, filter and button
sheet.removeList('Goods'); // cells and formats stay; `{ clear: true }` empties them

sheet.setAutoFilter(area, { filters: { 1: { type: 'top', count: 10 } } }); // by column of the sheet
sheet.setAutoFilter(null); // shows all rows again
```

- Header cells give the names of the columns, or `columnNames` sets them. Totals are `sum`, `average`, `count`, `countNumbers`, `max`, `min`, `stdDev`, `var`, `{ formula }` or `{ text }`; new columns are called `Column5` until they get a name. The total row gets the formula Excel would write.
- Filters are `values`, `custom`, `top`, `dynamic` (such as `aboveAverage` or `lastMonth`), `color` and `icon` (`{ type: 'icon', icons: '3Arrows', icon: 0 }` for the first icon of the set). `values` also takes `dates`, such as `{ year: 2020, month: 2 }` for a whole month. The rows are hidden at once, from the values in the cells; `now` sets the day for filters by date.
- A list can get its data from an XML map or a SharePoint server (`source`). New columns of a list of an XML map are not mapped. A server decides about the rows, the columns and the header of its lists, so only their name, looks, totals, filters and captions change. `updateList(name, { source: 'range' })` makes either an ordinary list.
- Icons are worked out from the conditional formats of the column, also when they start at the result of a formula or a rule above them stops the others. The filter is refused with `filter-not-supported` when such a formula cannot be calculated.
- A list cannot overlap another list, a pivot table, a merged range or an array formula. A new total row or a larger range needs empty cells. `Goods` cannot be the name of anything else in the workbook.

## Query tables

A query table shows rows from a text file, a web page or a database. This package makes no connections: it takes the rows from you and stores the settings with which Excel refreshes them.

```ts
sheet.addQueryTable({
  row: 0,
  col: 0,
  name: 'Prices',
  source: { type: 'text', path: 'C:\\data\\prices.csv', delimiters: { comma: true } }, // or 'web', 'odbc', 'oledb'
  columns: ['Item', 'Price'],
  rows: [['Tea', 4], ['Milk', 5]],
});
sheet.refreshQueryTable('Prices', { columns: ['Item', 'Price'], rows: newRows });
sheet.removeQueryTable('Prices'); // the cells stay
```

A refresh moves other cells as Excel 16 does with that query table. By default the cells below it, in its columns only, move down for more rows and up for fewer, and more columns push the cells beside it to the right. Formulas, names, merged ranges, rules, comments, links, shapes and charts follow. New rows get the usual format of the first rows, calculated columns of a list are filled, and links on the rows of the query are removed. `overwrite: true` leaves all other cells in place and writes over those in the way. What Excel refuses to divide is refused here too, and nothing changes then: a part of an array formula (`array-formula-range`), of a list (`list-overlap`) or of a filter (`filter-overlap`). With `list`, a query of a database shows its rows in a list.

## Protection

```ts
sheet.protect({
  password: 'secret',
  allow: ['selectUnlockedCells', 'formatCells', 'filter'],
  ranges: [{ name: 'Input', ranges: [{ firstRow: 1, lastRow: 9, firstCol: 1, lastCol: 1 }], password: 'input' }],
});
sheet.protection?.allowed;
sheet.unprotect();
document.protectStructure(); // order, names and visibility of the sheets
document.unprotectStructure();
```

Protection is stored for Excel and does not bind this package. With `document.enforceProtection = true`, edits that Excel does not let its user make throw `sheet-is-protected` or `structure-is-protected`. Then `unprotect`, `unprotectStructure` and `protect(input, { password })` need the right password (`wrong-password`), and `unlockRange('Input', 'input')` opens a range. Cells are locked unless `setStyle({ locked: false })` says otherwise. The option belongs to the opened document and is not stored.

## Pivot tables

`pivotTables` of a sheet model describes each pivot table: its name, cells, source, fields, the fields on each axis and the summarized values. `updatePivotTable` changes the source to a range with a header row or to a defined name:

```ts
const sheet = document.sheets[1];
for (const table of document.workbook.sheets[1].pivotTables ?? []) {
	if (table.source.type !== 'range') continue;
	const { sheet: name, range } = table.source;
	sheet.updatePivotTable(table.name, {
		source: { sheet: name, range: { ...range, lastRow: range.lastRow + 2 } },
	});
}
```

The cells of the table keep their old results. Excel rebuilds the table when it opens the file, because a new source also sets `refreshOnLoad`; pass `refreshOnLoad` alone to turn this on or off, for example after changing the source cells. Excel 16 follows this setting but does not write it to `.xls` files that it saves itself. Tables that share a cache change together.

The new source needs a text or value in every header cell (`pivot-header-missing`) and a column for each field in use (`pivot-field-not-in-source`). With only `source` and `refreshOnLoad`, the cells keep their old results until Excel opens the file.

The other settings rebuild the table from its source cells, as a refresh does:

```ts
const document = createXls();
const data = document.sheets[0];
const rows = [['Region', 'Item', 'Units'], ['North', 'Tea', 10], ['South', 'Tea', 20], ['North', 'Milk', 5]];
data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
const report = document.addSheet('Report');
report.addPivotTable({
	name: 'Units',
	row: 3,
	col: 0,
	source: { sheet: data.name, range: { firstRow: 0, lastRow: 3, firstCol: 0, lastCol: 2 } },
	rows: ['Region'],
	columns: ['Item'],
	values: [{ field: 'Units', function: 'sum', numFmt: '#,##0' }],
});
data.setCell(3, 2, 7);
report.refreshPivotTable('Units');
report.updatePivotTable('Units', { fields: { Region: { sort: 'descending' } } });
report.removePivotTable('Units');
```

| Setting | Meaning |
| --- | --- |
| `rows`, `columns`, `pages` | Field names from the outside in. Page fields go above the table and can name the one `item` to show. |
| `values`, `valuesAxis` | Summaries with `function`, `name`, `numFmt` and `showAs` (difference, share, running total, index), and the axis that lists them. |
| `grandTotals` | `rows` for the last column, `columns` for the last row. |
| `fields` | Per field: `caption`, `sort`, `order`, `hidden`, `collapsed`, `top`, `subtotals`, `showAll`, `group`, `layout` (`tabular` or `outline`), `subtotalsAtTop`, `blankLines` and `calculatedItems`. `sort` is a direction, or `{ order, by, at }` to sort by the value `by`, in the row or column of the items in `at`: `{ order: 'descending', by: 'Units', at: { Year: 2020 } }`. |
| `calculatedFields` | Formulas over the sums of other fields, by the name of the new field. |
| `classic` | `true` turns a table of Excel 2007 or later into one of Excel 97-2003, without its style, compact layout and newer filters. Without it they are kept. |
| `locale` | Region for the captions of date groups, such as `'pl-PL'`. |
| `data`, `externalWorkbook` | Rows, or the other workbook, for a table whose data is outside this one; see below. |
| `source` | For a new table: a range, a name, a query, another workbook, or an OLAP cube; see below. |
| `cube` | Results for a table on an OLAP cube; see below. |

`group` puts the values of a source field together:

```ts
report.updatePivotTable('Sales', {
	fields: { Day: { group: { periods: ['years', 'months'] } } }, // new fields `Years (Day)` and `Months (Day)`
	calculatedFields: { Margin: "=Units*'Unit price'-Cost" },
	rows: ['Years (Day)', 'Months (Day)'],
	values: [{ field: 'Margin' }],
});
report.updatePivotTable('Sales', {
	fields: {
		Units: { group: { every: 10, start: 0, end: 100 } }, // the field shows `0-9`, `10-19` and so on
		Item: { group: { groups: { Drinks: ['Tea', 'Milk'] } } }, // new field `Item2`
		Day: { group: null }, // removes the groups
	},
	calculatedFields: { Margin: null },
	rows: ['Item2', 'Item'],
	values: [{ field: 'Cost' }],
});
```

Periods need a source column with nothing but dates, intervals one with nothing but numbers. Limits follow the data unless `start` and `end` set them. As in Excel, a calculated field is worked out for every combination that is shown, with zeros where there is no data. Groups and calculated fields belong to the shared data, so every table on it gets the fields. A formula works on the sums of the fields for each cell; it cannot refer to cells or names. Names with spaces go in single quotes.

`calculatedItems` adds items with a formula over the other items of a field, and `null` removes one:

```ts
report.updatePivotTable('Sales', {
	fields: { Units: { group: null }, Item: { group: null, calculatedItems: { Hot: "=Tea*2+Item[Milk]" } } },
	rows: ['Item'],
});
```

As in Excel, such an item is calculated for every combination of the items beside it, counts in the grand totals, and excludes averages, deviations and variances, a second summary of the same field, page fields, and groups anywhere in the table. Several fields can have such items; where two of them meet, the formula that was added last applies.

A table can also combine several ranges that have labels in their first row and first column. Its fields are then `Row`, `Column` and `Value`, and `Page1` to `Page4` for the texts in `items`:

```ts
const range = { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 2 };
report.addPivotTable({
	name: 'Year',
	row: 3,
	col: 0,
	source: {
		ranges: [
			{ sheet: 'Q1', range, items: ['First quarter'] },
			{ sheet: 'Q2', range, items: ['Second quarter'] },
		],
	},
	rows: ['Row'],
	columns: ['Column'],
	pages: ['Page1'],
	values: [{ field: 'Value' }],
});
```

A range can be a defined name instead (`{ name: 'Sales' }`). Without `items`, `Page1` numbers the ranges as `Item1`, `Item2` and so on. An `updatePivotTable` with other `ranges` rebuilds the table at once.

The data of a table can also be in another workbook or come from a query. This package opens no files and makes no connections, so supply the data:

```ts
const database = { query: 'SELECT Item, Units FROM Sales', connection: 'ODBC;DSN=Shop;' };
const data = [['Item', 'Units'], ['Tea', 4], ['Milk', 9]]; // the first row has the names
report.addPivotTable({ name: 'Shop', row: 3, col: 0, source: database, data, rows: ['Item'], values: [{ field: 'Units' }] });
report.refreshPivotTable('Shop', { data: [['Item', 'Units'], ['Tea', 5]] });

const range = { firstRow: 0, lastRow: 9, firstCol: 0, lastCol: 2 };
const source = { workbook: 'C:\\data\\Prices.xls', sheet: 'List', range }; // or `name` for a defined name
report.addPivotTable({ name: 'Prices', row: 20, col: 0, source, externalWorkbook: () => prices, rows: ['Item'], values: [{ field: 'Price' }] });
```

The file keeps the query or the path, and Excel uses it for its own refresh.

A table on an OLAP cube has `cube` in its model, with the hierarchies and measures of the cube and the members it showed last. The workbook holds no data for it. A refresh, or an update that moves hierarchies, takes the results of a query on the cube, with a cell for every total that the table shows:

```ts
report.updatePivotTable('Sales', {
	rows: ['[Place].[Geo]'], // unique names, or captions
	columns: ['[Time].[Yr]'],
	values: [{ field: '[Measures].[Units]' }],
	cube: {
		cells: [
			{ values: { '[Measures].[Units]': 30 } }, // the grand total
			{ at: { '[Time].[Yr]': '2020' }, values: { '[Measures].[Units]': 30 } },
			{ at: { '[Place].[Geo]': 'North' }, values: { '[Measures].[Units]': 30 } },
			{ at: { '[Place].[Geo]': 'North', '[Time].[Yr]': '2020' }, values: { '[Measures].[Units]': 30 } },
		],
	},
});
```

A member that the table did not have before needs its unique name and caption, `{ name: '[Time].[Yr].&[2021]', caption: '2021' }`, and one inside another level is a list from the outside in: `['North', 'Oslo']`. Members appear in the order of the cells. `levels` names the levels of a hierarchy that was not in use, `pages` the member a hierarchy above the table filters by, and `formats` the number formats of measures. Without it the number formats of the table so far stay, which an empty table does not have.

A new table on a cube takes the cube as its `source`. This package connects to nothing, so give what the cube says about itself, which are the rows that `MDSCHEMA_HIERARCHIES`, `MDSCHEMA_LEVELS`, `MDSCHEMA_MEASURES`, `MDSCHEMA_SETS` and `MDSCHEMA_KPIS` return, and the results as above:

```ts
report.addPivotTable({
	name: 'Sales',
	row: 7,
	col: 1,
	source: {
		cube: 'Sales',
		connection: 'Provider=MSOLAP;Data Source=server;Initial Catalog=Shop',
		hierarchies: [
			{
				name: '[Place].[Geo]',
				caption: 'Geo',
				kind: 'hierarchy',
				all: '[Place].[Geo].[All]', // `null` for one without a member for all
				levels: [
					{ name: '[Place].[Geo].[Country]', caption: 'Country' },
					{ name: '[Place].[Geo].[City]', caption: 'City', properties: [{ name: '[Place].[Geo].[City].[Mayor]', caption: 'Mayor' }] },
				],
			},
			{ name: '[Time].[Yr]', caption: 'Yr', kind: 'attribute', all: '[Time].[Yr].[All]' },
			{ name: '[Big Towns]', caption: 'Big Towns', kind: 'set', of: '[Place].[Geo]' },
			{ name: '[Measures].[Units]', caption: 'Units', kind: 'measure' },
		],
	},
	rows: ['[Place].[Geo]'],
	columns: ['[Time].[Yr]'],
	values: [{ field: '[Measures].[Units]' }],
	cube: { cells, formats: { '[Measures].[Units]': '#,##0' } },
});
```

Name everything that the field list of Excel should offer, also what the table does not show. The `cube` of another table can be the source too: `source: { ...table.cube, cube: 'Sales' }`; it has the levels only of hierarchies that this table shows. Every table on a cube has stored data of its own, as in Excel, also on a copied sheet.

- `kind: 'set'` is a named set. `of` names its hierarchy; without it the set lists combinations and needs `levels`. Its members go into `at` under the name of the set. A set cannot filter the table from above.
- `kind: 'kpi'` is a key indicator. Its goal, status and trend are measures, which `indicator` names and which go into `values`. The indicator itself has no place in a table.
- Several hierarchies of one dimension can stand in one table.
- Properties of members go into the members of the cells: `{ name, caption, properties: { Mayor: 'Ada' } }`. Excel shows them in tips. `shown: true` in `levels` gives a property a column of its own, see below.
- `calculatedMembers: true` asks for calculated members of hierarchies as well.
- `members` in `levels` gives the order of the members. Without it the package takes the order from the cells, which is not enough where no part of the table shows two members beside each other.
- Levels of a new table have no subtotals, as in Excel; `fields: { '[Place].[Geo].[Country]': { subtotals: true } }` adds them. Excel offers no other functions for subtotals of tables on cubes, so they are refused with `pivot-cube-subtotal-function`.
- There are no grand totals on an axis with a named set or with a hierarchy without a member for all, as in Excel.

A property with `shown: true` stands in a column of its own behind the levels of its hierarchy, or in a row where the hierarchy is on the columns. New tables take this from the `levels` of their `source`, and other tables from the `levels` of `cube`:

```ts
sheet.updatePivotTable('Sales', {
	cube: {
		cells, // each city with its mayor: { name, caption, properties: { '[Place].[City].[City].[Mayor]': 'Ada' } }
		levels: {
			'[Place].[City]': [
				{ name: '[Place].[City].[City]', caption: 'City', properties: [{ name: '[Place].[City].[City].[Mayor]', caption: 'Mayor', shown: true }] },
			],
		},
	},
});
```

- `shown: false` takes the column away. Without `shown` it stays as it is, also when the hierarchy moves to another axis. A table forgets it when the hierarchy leaves the table.
- Members need a value for every property with a column, and an empty text when they have none. Only values that the table shows already can be left out. Otherwise the edit throws `pivot-cube-needs-properties`.
- Properties stand in the order in which the table lists them, not in the order asked for, as in Excel.
- Outside outline form, a property of an outer level is only shown while no deeper level is, as in Excel.
- `pivotTables` of a sheet model marks such properties with `shown: true`.

The cube applies filters by label, by value and for the largest members, so give the results that they leave, and `cells: []` when they leave nothing. A field that is sorted by results is sorted anew from the cells. This may need results that the table does not show, such as the total of a column that is not there; without them the members keep the order of the cells. When members come or go, Excel goes on to sort by the row or column at the same place in the list of members, and forgets the sort when there is none; so does this package.

A refresh reads calculated cells as they are, so call `recalculate()` first when the source has formulas. It rebuilds every pivot table that shares the data. The cells the tables need must be free, otherwise the edit throws `pivot-overlaps-cells`, `pivot-table-overlap` or `merged-cell`. Formatting that was applied by hand to cells of the table is replaced.

## Excel 5.0/95 workbooks

Edits to an Excel 5.0/95 workbook throw `biff5-read-only`. `upgradeToBiff8` first rewrites it as an Excel 97-2003 workbook:

```ts
if (document.workbook.biffVersion === 5) {
	const lost = document.upgradeToBiff8();
	if (lost.length) console.warn('Not in the new file:', lost);
}
document.sheets[0].setCell(0, 0, 'edited');
```

Kept are cells, formulas, cached results, styles, layout, page and printer settings, names, notes, sheet protection, links to other workbooks and the document properties, as well as charts and chart sheets with the shapes in them, shapes, pictures, embedded and linked files with their previews, form controls with their linked cells, macros and selected lines, VBA macros, filters, sort and consolidation settings, scenarios, pivot tables with their groups, dialog sheets and Excel 4 macro sheets. Pivot tables can be refreshed and changed afterwards. The result lists what the file had and the new one does not, for example `macros, which a password protects` or `drawings`, `controls` or `charts` when one of them is damaged. A module sheet becomes a module of the VBA project and is no longer a tab, so later sheets move up; see [VBA projects](./vba.md#macros-of-excel-5095-and-visio-5-and-6). A formula that cannot be decoded becomes its last value, and a name `#REF!`. The upgrade is refused with `formula-not-convertible` when a shared or array formula cannot be decoded. Pivot tables with calculated fields or items are listed as `pivot tables`.

A file can hold the workbook twice, for Excel 97 and for Excel 5.0/95. The newer one is opened. The other one and its macros are dropped with the first edit, as Excel does when it saves; an unchanged document is returned as it was.

### Save as Excel 5.0/95

`toBiff5` returns an Excel 97-2003 workbook in the older format, as "Microsoft Excel 5.0/95 Workbook" does in Excel. The document itself does not change:

```ts
const { bytes, lost } = document.toBiff5();
for (const { part, count, sheet } of lost) console.warn(part, count, sheet ?? 'workbook');
```

Kept are cells with their formulas and cached results, styles, layout, page and printer settings, names, notes, protection, links to other workbooks, charts, shapes, pictures, embedded and linked files, form controls, filters, scenarios and pivot tables. The format has these limits:

- Rows after 16,384 are left out, and references to them become `#REF!`.
- A cell holds 255 characters. Longer text is cut.
- Text is stored in one code page, by default 1252 (Western European). Other characters become `?`, or `_` in the names of sheets. Pass another one with `codePage`, for example `toBiff5({ codePage: 1251 })` for Russian text.
- Colours become the nearest of the 56 in the palette.
- A formula with a function that came later becomes `#N/A` and keeps its last value until it is calculated again.
- Merged cells become separate cells again.
- Conditional formats, data validation, hyperlinks, tables, custom views, VBA macros, and permissions and editable ranges of protected sheets do not exist in it. Filters by more than two values, by dates, colours or icons lose their condition; their rows stay hidden. Pivot tables with calculated fields or items are left out, but their cells stay.
- Shapes that came later become polygons with the same outline, and WordArt becomes a text box.
- A text box that shows a cell keeps its link, on a sheet and in a chart, unless its text has more than about 1,950 characters (`links of texts to cells`).

Pictures are stored as bitmaps. PNG and BMP pictures are converted here. For JPEG, EMF and other formats, and for the pictures of ActiveX controls, pass `convertPicture`, which gets the picture file and returns a PNG or BMP file. Without it these are left out and listed as `pictures` or `ActiveX controls`.

```ts
const { bytes, lost } = document.toBiff5({ convertPicture: (picture) => toPng(picture) });
```

## Workbooks of Excel 2, 3 and 4

These files are usually a workbook stream without a compound file around it. `parseXls`, `parseOle2` and `readXlsWorkbook` accept them that way, and also inside a compound file. `biffVersion` is 2, 3 or 4. Edits throw `biff2-read-only`, `biff3-read-only` or `biff4-read-only` until `upgradeToBiff8` has rewritten the workbook:

```ts
if (document.workbook.biffVersion < 8) console.log(document.upgradeToBiff8());
```

A file is one sheet, named `Sheet1` or `Macro1` here because it does not store a name. Only Excel 4 can bind several sheets into a workbook (`.xlw`). Read and kept are cells, formulas with their results, array formulas, data tables, names, notes, fonts, number and cell formats, colours, row and column settings, frozen panes, page settings, protection, links to other files, consolidation settings, macro sheets, charts, and the drawings of Excel 3 and 4 with their macros. A file with a password opens with `{ password }`.

The list from `upgradeToBiff8` can have these entries besides those of an Excel 5.0/95 workbook:

- `charts`: a damaged chart. In a workbook it becomes an empty sheet, and a file that is only such a chart is refused with `chart-not-convertible`.
- `macros assigned to drawings`, `drawings` for damaged or unknown ones, `sounds in notes`, and `names of cell styles on later sheets`.
- `values of linked workbooks`: Excel 2 does not store them, so such formulas show `#REF!` in Excel until the links are updated.

Without a compound file there are no document properties, and no new password can be set before the upgrade: both throw `excel-4-and-earlier-need-an-upgrade`. A damaged file is refused with `unsupported-model` by `parseXls` and with `corrupt` by `readXlsWorkbook`. A workspace (`.xlw`) that only lists other files is refused too; `readXlsWorkspace` returns the files:

```ts
readXlsWorkspace(bytes)?.files; // [{ path: 'ANNUAL.XLS', kind: 'worksheet' }, { path: 'TOTAL.XLC', kind: 'chart' }]
```

### Save as Excel 2, 3 or 4

Excel itself no longer saves these formats. `toBiff` writes them, and Excel 16 opens the result when its File Block settings allow it:

```ts
const { bytes, lost } = document.toBiff(4); // a workbook (.xlw) with all worksheets and chart sheets
const one = document.toBiff(3, { sheet: 1 }); // one worksheet (.xls)
```

Files of Excel 2 and 3 hold one worksheet, by default the active one. With `sheet`, Excel 4 gets a single worksheet too. The options of `toBiff5` apply as well, and so do its limits. Kept besides are cells, formulas, array formulas, data tables, names, notes, formats, row and column settings, page settings, frozen panes, protection, consolidation settings and links to other files. In these formats:

- A formula becomes its last result when it needs a function or an argument of a later version, or cells of a sheet that is not in the file.
- Names belong to the sheet whose cells they stand for. A name without cells is repeated on each sheet that uses it.
- There are 16 colours instead of 56, and the standard ones in an Excel 4 workbook with several sheets. Excel 2 has eight colours for text, four fonts, one pattern and one kind of border, and no wrapped or turned text. Excel 3 has no vertical alignment.
- Excel 3 and 4 have charts, lines, rectangles, ovals, arcs, text boxes, buttons, groups and pictures, and Excel 4 also polygons, radar and surface charts and chart sheets. Embedded files keep their picture only. A chart has at most two types, the second with axes of its own, and texts and arrows as its only drawings. Titles, legends and plot areas stand at their usual places. References of a chart to a sheet that the file does not have leave the values. Trend lines, error bars, the holes of doughnut charts, number formats of axes, links of text boxes on sheets to cells, and macros of drawings are left out.
- Macro sheets, other controls, scenarios, filters, rich text in cells, and in Excel 2 outlines, charts, drawings and pictures are left out. Like all of these losses, they are listed in `lost`.
- Excel 16 does not open these files unless its File Block settings allow it. Whether the older versions show the drawings and charts as intended was therefore checked only by reading the files back and by opening them after `upgradeToBiff8()`.

## Limits

- Excel 5.0/95 (BIFF5/7) workbooks are read into the same model, with `biffVersion` 5. They have to be [upgraded](#excel-5-0-95-workbooks) before an edit. Text is decoded with the workbook's code page. The same holds for [Excel 2, 3 and 4](#workbooks-of-excel-2-3-and-4).
- Password-protected workbooks need their password: see [Password-protected files](../password-protection.md).
- Sheet protection is not enforced unless `enforceProtection` is set. It guards against mistakes, not against readers of the file.
- Workbooks with record types outside MS-XLS refuse edits that move records when such a record could hold a stream position.
- Pivot tables on external queries, other workbooks or OLAP cubes are refreshed with data that the caller supplies.

## Compatibility APIs

`readXlsWorkbook`, previews and the operation functions (`editXlsNumericCell`, `editXlsStringCell`, `createXlsCell` and others) remain available with their original, narrower scope and refusals. `createXlsCell` and `createXlsCellWorkbookStream` return `edited` or `unchanged` results and the original input object on refusal. New code should use the document model.

## Validation

The edits above are covered by Excel-generated fixtures. Edited copies of every fixture were opened in Excel 16 through COM and compared cell by cell with the originals: values, formula text, recalculated results, formats, rich text, merges, row and column sizes, names, comments, hyperlinks, validation rules, conditional formats and their displayed result, with charts and pivot tables counted. Workbooks with added, moved and removed sheets were checked the same way. They were then saved and reopened with the same result.
