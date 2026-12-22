# Legacy Excel

*XLS · BIFF8, reading BIFF5/7*

`parseXls` returns an `XlsDocument` with tab-order sheets and stable cell handles. Read-only snapshots come from `document.workbook`; every edit goes through the document, its sheets or its cells, and commits one revision.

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

Setting a formula does not calculate it. A formula without a supplied value stores 0. `document.recalculationRequired` reports that saved results may be stale. Files whose cells were written by the general path are marked so that Excel recalculates them on opening. The byte-minimal path leaves that mark alone; call `document.requestRecalculation()` to set it.

A formula can refer to another workbook as `[Book.xls]Sheet1!A1`, with a folder or URL in front of the bracket if it is not in the same folder: `'C:\data\[Book.xls]My sheet'!A1`. The file keeps the values that Excel last read from there. `workbook.externalBooks` lists them, and `setExternalCells` replaces them:

```ts
sheet.setFormula(0, 0, "'[Prices.xls]List'!B2*2");
document.setExternalCells('Prices.xls', 'List', [{ row: 1, col: 1, value: 2.5 }]);
```

Without stored values, Excel shows `#REF!` until the user updates the links. This package never opens the other workbook.

Refused with a `formula` reason: unknown functions, names or sheets, names of another workbook, R1C1 and structured references, rows or columns outside 65,536 × 256.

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

It knows about 450 functions: nearly all built-in functions, the Analysis ToolPak and most later functions that a `.xls` file can hold. Array formulas, shared formulas, defined names, 3-D references and both date systems are followed.

A formula that cannot be calculated keeps its stored result, and so does every formula that depends on it. `uncalculated` lists each of them with its `sheet`, `row`, `col` and a `reason` such as `function-not-supported: CUBEVALUE`, `circular-reference` or `depends-on-uncalculated-cell`. `document.recalculationRequired` becomes false only when the list is empty.

Options, all optional:

- `now`: the time that `NOW` and `TODAY` return.
- `random`: the source of `RAND` and `RANDBETWEEN`.
- `dateOrder`: `'mdy'`, `'dmy'` or `'ymd'`, for dates written as text, such as `"1/2/2020"`. Excel takes the order from the system's regional settings. Without the option, formulas that need it are not calculated.
- `currency`: the currency symbol in text and `DOLLAR` (default `$`).

The functions were compared with Excel 16 on more than 24,000 generated formulas. See [limitations](../limitations.md#excel-xls) for the functions left out and for differences in the last digits.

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
sheet.setComment(1, 1, {
  richText: [{ text: 'Check ', font: { bold: true } }, { text: 'this' }],
  box: { width: 160, height: 60, fill: { rgb: 'FFF2CC' }, horizontal: 'center' },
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
sheet.removeConditionalFormat(0); // position in sheet.conditionalFormats
```

- Relative references in rule formulas read from the first cell of the first range. BIFF8 does not allow references to other sheets here; use a defined name.
- A cell has at most one validation rule. Overlapping rules are refused.
- A conditional format group holds up to three rules. `cellIs`, `expression` and `top10` rules have a style with font style and colour, borders, fill and number format. `colorScale`, `dataBar` and `iconSet` rules take their settings in the property of the same name.
- Colour scales, data bars, icon sets, top-10 rules and number formats exist in Excel 2007 and later. Excel 2003 ignores groups that hold them.
- Rules such as "above average" or "duplicate values" are stored as `expression` rules. `rule.preset` tells which one Excel shows; the property is not written.
- References in the values of colour scales, data bars and icon sets must be absolute.
- A `between` rule in a group with number formats needs an absolute `formula2`, because Excel drops the rule otherwise.
- A changed comment keeps everything that the call leaves out. Changing `text` drops the runs inside it; `richText` sets them. A new comment gets Excel's default box beside the cell.
- `box` takes a position (`row`, `col`, `offsetX`, `offsetY`), a size (`width` and `height` in points, or the corner cell `to`), `placement`, `fill`, `horizontal`, `vertical` and `autoSize`. With `autoSize`, Excel fits the box to its text when it opens the file. `sheet.comments` reports the same settings, with the position as `anchor`.
- A hyperlink does not change the text or style of its cell.

## Sheets and names

```ts
document.sheets[0].name = 'Budget 2025';
document.sheets[2].state = 'hidden'; // 'visible', 'hidden' or 'veryHidden'
const added = document.addSheet('Notes', 0); // position is optional
added.move(2);
added.remove();
document.defineName('Rate', "'Budget 2025'!$B$2");
document.defineName('Local', '1+1', { sheet: 1 });
document.removeName('Rate');
```

Formulas, charts and names follow a renamed sheet. Text does not: `INDIRECT` arguments and the location of internal hyperlinks keep the old name, as in Excel. A name that a formula uses cannot be removed.

Sheet handles stay on their sheet when tabs move. After `remove()`, a handle has index -1 and references to the sheet read as `#REF!A1`. Refused are removing the last visible sheet, a sheet whose local name another sheet uses, and any sheet of a workbook with a VBA project, because the project holds a module for each sheet.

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

The new source needs a text or value in every header cell (`pivot-header-missing`) and a column for each field in use (`pivot-field-not-in-source`). Fields, axes, filters and formats cannot be changed, and pivot tables cannot be created or removed. The source of tables on external queries, consolidated ranges and other workbooks cannot be changed.

## Excel 5.0/95 workbooks

Edits to an Excel 5.0/95 workbook throw `biff5-read-only`. `upgradeToBiff8` first rewrites it as an Excel 97-2003 workbook:

```ts
if (document.workbook.biffVersion === 5) {
	const lost = document.upgradeToBiff8();
	if (lost.length) console.warn('Not in the new file:', lost);
}
document.sheets[0].setCell(0, 0, 'edited');
```

Kept are cells, formulas, cached results, styles, layout, page setup, names, notes, sheet protection, links to other workbooks and the document properties. The result lists what the file had and the new one does not, for example `drawings and controls`, `charts`, `filters`, `pivot tables`, `macros` or `printer settings`. A chart, dialog or macro sheet becomes an empty worksheet, so that the other tabs keep their positions. A formula that cannot be decoded becomes its last value, and a name `#REF!`. The upgrade is refused with `formula-not-convertible` when a shared or array formula cannot be decoded.

## Limits

- Excel 5.0/95 (BIFF5/7) workbooks are read into the same model, with `biffVersion` 5. They have to be [upgraded](#excel-5-0-95-workbooks) before an edit. Text is decoded with the workbook's code page. Files of Excel 4 and earlier, and encrypted files, are not read.
- Row heights are not fitted to new content.
- Sheet protection is not enforced. It restricts the user interface, not the file.
- Workbooks with record types outside MS-XLS refuse edits that move records, because such a record could hold a stream position.
- Charts, drawings and VBA are preserved but not editable. Pivot tables can only get another source; they keep their cached data until Excel refreshes them.
- There is no fresh-workbook writer.

## Compatibility APIs

`readXlsWorkbook`, previews and the operation functions (`editXlsNumericCell`, `editXlsStringCell`, `createXlsCell` and others) remain available with their original, narrower scope and refusals. `createXlsCell` and `createXlsCellWorkbookStream` return `edited` or `unchanged` results and the original input object on refusal. New code should use the document model.

## Validation

The edits above are covered by Excel-generated fixtures. Edited copies of every fixture were opened in Excel 16 through COM and compared cell by cell with the originals: values, formula text, recalculated results, formats, rich text, merges, row and column sizes, names, comments, hyperlinks, validation rules, conditional formats and their displayed result, with charts and pivot tables counted. Workbooks with added, moved and removed sheets were checked the same way. They were then saved and reopened with the same result.
