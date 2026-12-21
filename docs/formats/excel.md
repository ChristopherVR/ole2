# Legacy Excel

*XLS · BIFF8, reading BIFF5/7*

`parseXls` returns an `XlsDocument` with tab-order sheets and stable cell handles. Read-only snapshots come from `document.workbook`; every edit goes through the document, its sheets or its cells, and commits one revision.

## Creating

```ts
import { createXls } from '@christophervr/ole2';

const workbook = createXls(); // one empty sheet, `Sheet1`
const book = createXls({ sheets: ['Orders', 'Settings'], date1904: false });
book.sheets[0].setCell(0, 0, 'Item');
const bytes = book.serialize();
```

`createXls` returns an `XlsDocument` with empty worksheets, Arial 10 as the default font and the standard palette. Everything below works on it as on an opened file.

## Reading

`document.workbook` (also `readXlsWorkbook(bytes)`) holds sheets, cells, formula text, cached results, formats with fonts, fills and borders, merges, row and column layout, views, comments, hyperlinks, data validation, conditional formats and defined names. `cell.richText` splits a string at its formatting runs.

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

## Formulas

Formula text uses English function names, commas and A1 references, as Excel's `Formula` property does. The leading `=` is optional. Supported are all operators, unions and intersections, references to other sheets of the workbook, defined names, array constants, all built-in BIFF8 functions, the Analysis ToolPak functions, and later functions such as `IFERROR` or `NORM.DIST` through hidden `_xlfn.` names.

Formulas are never evaluated. A formula without a supplied value stores 0. `document.recalculationRequired` reports that saved results may be stale. Files whose cells were written by the general path are marked so that Excel recalculates them on opening. The byte-minimal path leaves that mark alone; call `document.requestRecalculation()` to set it.

Refused with a `formula` reason: unknown functions, names or sheets, external workbook references, R1C1 and structured references, rows or columns outside 65,536 × 256.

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
sheet.setRow(0, { height: 24 }); // points; null for the default height
sheet.setColumns(1, 3, { width: 18, hidden: false }); // characters
```

- `setStyle` changes only what the patch names. Equal formats are reused. BIFF8 limits apply: 4,000 cell formats, 512 fonts and 250 number formats.
- `cell.xf` can be set to another cell format of `document.workbook.xfs`.
- Assigning a string removes rich text runs from that cell. Other cells that share the string keep theirs.
- `mergeCells` refuses to hide values unless `discardValues` is set.

## Comments, links, validation and conditional formats

```ts
const b2 = { firstRow: 1, lastRow: 1, firstCol: 1, lastCol: 1 };
sheet.setHyperlink(b2, { target: 'https://example.com/', tooltip: 'Open' });
sheet.setHyperlink(b2, { location: "'My sheet'!A1" }); // replaces the first link
sheet.removeHyperlink(1, 1);

sheet.setComment(1, 1, { text: 'Check this', author: 'Reviewer', visible: false }); // adds or changes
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
sheet.removeConditionalFormat(0); // position in sheet.conditionalFormats
```

- Relative references in rule formulas read from the first cell of the first range. BIFF8 does not allow references to other sheets here; use a defined name.
- A cell has at most one validation rule. Overlapping rules are refused.
- A conditional format group holds up to three `cellIs` or `expression` rules. Their styles can set font style and colour, borders and fill.
- Colour scales, data bars, icon sets and top-10 rules are identified in `rule.type` and can be removed, but their settings are neither decoded nor written.
- A changed comment keeps its box and font; formatting runs inside the text are dropped. A new one gets Excel's default box beside the cell.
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
logo.replace(jpegBytes); // same position and size
logo.name = 'Logo';

for (const picture of sheet.pictures) {
  picture.format; // 'png', 'jpeg', 'bmp', 'emf', 'wmf', 'pict' or 'tiff'
  picture.data; // the image file
  picture.anchor; // the cells it reaches from and to
  picture.bounds; // points from the corner of the sheet
}
logo.remove();
```

- PNG, JPEG, BMP, EMF and placeable WMF files can be stored. The same image is stored once, and dropped when no picture uses it any more.
- XLS stores the cells an object reaches from and to, not its size. Points are converted with the column widths Excel has at 96 dpi; on other screens Excel rounds columns differently, so its size can deviate by a few percent. Changing column widths or row heights through the document stretches the pictures above them.
- A picture inside a group can be read and replaced, but not moved or removed on its own.
- Pictures belonging to embedded objects and controls are not listed.

## Charts

```ts
const chart = sheet.insertChart(
  {
    type: 'column', // or 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'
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
chart.place({ row: 8 });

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
- `series[].values.cache` holds the values stored with the chart. They are written when a series is set and do not follow later cell edits; Excel updates them when it opens the file.
- Charts made of several groups, with or without secondary axes, can be read and edited (`groups`, `secondaryValue`). New charts have one group.
- Column, bar, line and area can be turned into each other, and so can pie and doughnut. Bubble, radar, surface and pie-of-pie charts can be read, and their titles, series, axes and formatting changed, but not created. A bubble chart cannot get more series, since bubble sizes are read-only.
- Trend lines, error bars, data labels, data tables, drop lines, up and down bars, 3-D settings and shapes inside a chart are named in `chart.unsupported` and kept. Series of a pivot chart are refused (`pivot-chart`), because its pivot table defines them.
- Fills, marker interiors and the lines of line and scatter charts keep any colour. Marker borders, and borders around a filled area, get the nearest palette colour. Formatting that only Excel 2007 and later know, such as a gradient or shadow, is replaced by the plain formatting of an element once that element is formatted here.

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

A copy holds the cells, formats, layout, merges, comments, links, rules, pictures, charts and pivot tables of its sheet. References to the copied sheet, in formulas, rules, charts and names, point at the copy. As in Excel, names that belong to the sheet or refer to it get a copy that is local to the new sheet. A reference over several sheets, such as `SUM(Jan:Mar!A1)`, keeps its range; Excel writes `#REF!` there. Pivot tables of the copy use the same source data. Chart sheets can be copied too. Refused are sheets with a query table or a list (`sheet-has-query-table`, `sheet-has-list`), with form controls linked to cells (`object-formulas-not-supported`), and sheets of a VBA project.

Sheet handles stay on their sheet when tabs move. After `remove()`, a handle has index -1 and references to the sheet read as `#REF!A1`. Refused are removing the last visible sheet, a sheet whose local name another sheet uses, and any sheet of a workbook with a VBA project, because the project holds a module for each sheet.

## Limits

- Excel 5.0/95 (BIFF5/7) workbooks are read into the same model, with `biffVersion` 5, but not edited: edits throw `biff5-read-only`. Text is decoded with the workbook's code page. Files of Excel 4 and earlier are not read.
- Password-protected workbooks need their password: see [Password-protected files](../password-protection.md).
- Formulas are not evaluated, and row heights are not fitted to new content.
- Sheet protection is not enforced. It restricts the user interface, not the file.
- Workbooks with record types outside MS-XLS refuse edits that move records, because such a record could hold a stream position.
- Shapes other than pictures and charts, pivot tables and VBA are preserved but not editable. A pivot table keeps its cached data until Excel refreshes it.

## Compatibility APIs

`readXlsWorkbook`, previews and the operation functions (`editXlsNumericCell`, `editXlsStringCell`, `createXlsCell` and others) remain available with their original, narrower scope and refusals. `createXlsCell` and `createXlsCellWorkbookStream` return `edited` or `unchanged` results and the original input object on refusal. New code should use the document model.

## Validation

The edits above are covered by Excel-generated fixtures. Edited copies of every fixture were opened in Excel 16 through COM and compared cell by cell with the originals: values, formula text, recalculated results, formats, rich text, merges, row and column sizes, names, comments, hyperlinks, validation rules, conditional formats and their displayed result, with charts and pivot tables counted. Workbooks with added, moved and removed sheets were checked the same way. They were then saved and reopened with the same result.
