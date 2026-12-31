/** Structured BIFF8 document adapter over the preservation-safe cell editors. */
import { clearUserNames, compactOldStream } from './legacy-excel-compact.js';
import { XlsStorages } from './legacy-excel-storages.js';
import { addActiveXNode, addControlNode, addCustomActiveXNode, type XlsNewCustomActiveXInput, addOleObjectNode, XlsControlNode, XlsOleObjectNode, type XlsActiveXType, type XlsNewActiveXInput, type XlsNewControlInput, type XlsNewControlKind, type XlsNewOleObjectInput } from './xls-controls.js';
import { Ole2DocumentBase, Ole2DocumentError, UnsupportedOle2EditError } from './ole2-document-base.js';
import { compactCompoundFile, Ole2CompactError } from './ole2-compact.js';
import { readCompoundFileStream, replaceCompoundFileStream } from './ole2-stream-edit.js';
import { readXlsWorkbook, type XlsWorkbook, type XlsSheet, type XlsCell, type XlsCellValue } from './legacy-excel-workbook.js';
import { editXlsNumericCell } from './legacy-excel-biff8-edit.js';
import { editXlsPreservedStringCell } from './legacy-excel-preserved-string-cell.js';
import { editXlsBoolErrorCell, isXlsErrorValue, normalizeXlsErrorValue } from './legacy-excel-bool-error-edit.js';
import { editXlsBlankCell } from './legacy-excel-blank-edit.js';
import { editXlsBoolErrorScalarCell } from './legacy-excel-bool-error-conversion.js';
import { createXlsCell, type XlsCreatableCellValue } from './legacy-excel-create-cell.js';
import { editXlsStringScalarCell } from './legacy-excel-string-scalar-conversion.js';
import { EditError } from './legacy-excel-record-edit-model.js';
import { parseXlsStream, XlsRefusal, type XlsStreamModel } from './legacy-excel-stream-model.js';
import { XlsFormulaError } from './legacy-excel-formula-parse.js';
import { XlsWorkbookEditor, type XlsCellContent, type XlsRichTextRun } from './legacy-excel-workbook-editor.js';
import { mergeCells, setColumns, setRow, unmergeCells, type XlsColumnPatch, type XlsRowPatch } from './legacy-excel-layout-edit.js';
import { addConditionalFormat, addDataValidation, removeConditionalFormat, removeDataValidation, removeHyperlink, setHyperlink, type XlsConditionalRuleInput, type XlsDataValidationInput, type XlsHyperlinkInput } from './legacy-excel-rules-edit.js';
import { addSheet, moveSheet, removeSheet, renameSheet, setSheetState } from './legacy-excel-sheet-edit.js';
import { removeComment, setComment, type XlsCommentInput } from './legacy-excel-comment-edit.js';
import { copyName, copySheet } from './legacy-excel-sheet-copy.js';
import { addSheetModule, followControls, sheetControls } from './legacy-excel-vba-modules.js';
import { carryMacros, type UpgradedMacros } from './legacy-excel-biff5-macros.js';
import { xlsVba } from './vba-store-xls.js';
import type { VbaDocument } from './vba-document.js';
import { sameSheet, SHEET_PARTS, unrelatedChange, type DeclaredChange } from './legacy-excel-edit-verify.js';
import { FORMULA_TEXT } from './legacy-excel-workbook-globals.js';
import { calculateWorkbook, type XlsCalculationOptions, XlsFunctionCall, type XlsCalculationResult } from './legacy-excel-calculate.js';
import { setIteration, type XlsIterationInput } from './legacy-excel-calc-settings.js';
import { editPivotTable, rebuildsPivot, type XlsNewPivotTableInput, type XlsPivotTableInput } from './legacy-excel-pivots.js';
import { PivotEditor } from './legacy-excel-pivot-edit.js';
import { upgradeBiff5Workbook } from './legacy-excel-biff5-upgrade.js';
import { headerAt, ListEditor, type XlsListInput, type XlsNewListInput } from './legacy-excel-list-edit.js';
import { keptCells, shiftCells } from './legacy-excel-cell-shift.js';
import { QueryEditor, type XlsQueryRows, type XlsQueryTableInput } from './legacy-excel-query-edit.js';
import { protectionBreach, protectionHash, protectSheet, protectStructure, structureHash, unlockedObjects, type XlsProtectInput, type XlsSheetProtection } from './legacy-excel-protection.js';
import { fitRows, storeFittedRows, type XlsFittedRow, type XlsRowFitOptions } from './legacy-excel-row-fit.js';
import { showPhonetic, type XlsPhonetic, type XlsPhoneticInput, type XlsPhoneticRun } from './legacy-excel-phonetic.js';
import { setSheetFilter, type XlsSheetFilterInput } from './legacy-excel-sheet-filter.js';
import { upgradeOldWorkbook } from './legacy-excel-old-upgrade.js';
import { writeBiff5Workbook, type XlsBiff5Options, type XlsBiff5Result } from './legacy-excel-biff5-write.js';
import { joinLosses, writeOldWorkbook, type XlsOldBiffOptions } from './legacy-excel-old-write.js';
import { fromR1C1, toR1C1 } from './legacy-excel-r1c1.js';
import { externalRange } from './legacy-excel-reference-tables.js';
import type { XlsPivotData } from './legacy-excel-pivot-outside.js';
import { dropExternalValues, setExternalCells, setExternalName } from './legacy-excel-external-books.js';
import { storeStreams, storeWorkbookStream, workbookStream } from './legacy-excel-edit-container.js';
import type { XlsStylePatch } from './legacy-excel-style-editor.js';
import type { XlsExternalCell, XlsFont, XlsRange, XlsReadOptions, XlsSheetState } from './legacy-excel-workbook-types.js';
import { addChartNode, chartSheetWriter, refreshCharts, XlsChartNode, type XlsChartInput } from './xls-charts.js';
import { addPictureNode, XlsPictureNode, type XlsImageSource, type XlsNewObjectInput, type XlsPictureInput } from './xls-objects.js';
import {
 addConnectorNode, addGroupNode, addFreeformNode, addShapeNode, addWordArtNode, XlsShapeNode,
 type XlsConnectorEnd, type XlsConnectorKind, type XlsNewConnectorInput, type XlsNewFreeformInput, type XlsNewShapeInput, type XlsNewWordArtInput, type XlsPathStep, type XlsShapePath, type XlsShapePathInput,
} from './xls-shapes.js';

export { XLS_LOCALES, xlsLocale } from './legacy-excel-locale.js';
export type { XlsFormatLetters, XlsLocale, XlsLocaleInput } from './legacy-excel-locale.js';
export type { XlsPivotCube, XlsPivotCubeCell, XlsPivotCubeMember } from './legacy-excel-pivot-cube.js';
export type { XlsPivotCubeSource, XlsPivotHierarchyInput } from './legacy-excel-pivot-cube-source.js';
export type { XlsPivotData, XlsPivotQueryInput } from './legacy-excel-pivot-outside.js';
export type { XlsLinkedWorkbook } from './legacy-excel-calc-links.js';
export type { XlsCalculationOptions, XlsFunctionCall, XlsCalculationResult, XlsUncalculatedCell } from './legacy-excel-calculate.js';
export type { XlsBiff5Options, XlsBiff5Result } from './legacy-excel-biff5-write.js';
export type { XlsOldBiffOptions } from './legacy-excel-old-write.js';
export type { XlsBiff5Loss } from './legacy-excel-biff5-losses.js';
export type { XlsIterationInput } from './legacy-excel-calc-settings.js';
export type { XlsNewPivotTableInput, XlsPivotTableInput } from './legacy-excel-pivots.js';
export type { XlsConsolidationInput, XlsPivotSourceCells } from './legacy-excel-pivot-source.js';
export type { XlsRichTextRun } from './legacy-excel-workbook-editor.js';
export type { XlsConditionalRuleInput, XlsDataValidationInput, XlsHyperlinkInput } from './legacy-excel-rules-edit.js';
export type { XlsCommentBoxInput, XlsCommentInput } from './legacy-excel-comment-edit.js';
export type { XlsListColumnInput, XlsListInput, XlsNewListInput } from './legacy-excel-list-edit.js';
export type { XlsProtectedAction, XlsProtectInput, XlsProtectionRange, XlsSheetProtection } from './legacy-excel-protection.js';
export type { XlsFittedRow, XlsRowFitOptions } from './legacy-excel-row-fit.js';
export type { XlsFontHeights } from './legacy-excel-font-heights.js';
export type { XlsPhoneticInput } from './legacy-excel-phonetic.js';
export type { XlsQueryRows, XlsQueryTableInput } from './legacy-excel-query-edit.js';
export type { XlsSheetFilterInput } from './legacy-excel-sheet-filter.js';
export type { XlsColumnPatch, XlsRowPatch } from './legacy-excel-layout-edit.js';
export type { XlsBorderEdgeInput, XlsColorInput, XlsFillInput, XlsFontPatch, XlsStylePatch } from './legacy-excel-style-editor.js';
export {
 XlsChartNode, type XlsChartAxisPatch, type XlsChartDataInput, type XlsChartFillInput, type XlsChartFontPatch, type XlsChartLabelsInput, type XlsChartView3dPatch, type XlsErrorBarsInput, type XlsTrendlineInput, type XlsChartGroupPatch, type XlsChartInput, type XlsChartLineInput, type XlsChartMarkerInput,
 type XlsChartOptions, type XlsChartPointPatch, type XlsChartSeriesInput, type XlsChartSeriesPatch, type XlsChartTextInput, type XlsNewChartType,
 type XlsNewChartPictureInput,
} from './xls-charts.js';
export { XlsPictureNode, type XlsImageSource, type XlsNewObjectInput, type XlsObjectInput, type XlsPictureInput, type XlsPictureLooks } from './xls-objects.js';
export {
 XlsControlNode, XlsOleObjectNode, type XlsControlInput, type XlsNewChartControlInput, type XlsNewControlInput, type XlsNewControlKind, type XlsNewOleObjectInput,
 type XlsOleObjectFile, type XlsOleObjectInput, type XlsOleObjectPatch, type XlsActiveXControl, type XlsActiveXInput, type XlsActiveXState, type XlsActiveXType, type XlsCustomActiveXInput, type XlsNewActiveXInput, type XlsNewCustomActiveXInput,
} from './xls-controls.js';
export {
 XlsShapeNode, xlsShapeTypes, type XlsChartConnectorEnd, type XlsChartPlacementInput, type XlsNewChartShapeInput, type XlsNewChartWordArtInput, xlsWordArtTypes, type XlsConnectorEnd, type XlsConnectorKind, type XlsNewConnectorInput, type XlsNewFreeformInput, type XlsNewShapeInput, type XlsNewWordArtInput, type XlsPathStep, type XlsShapePath, type XlsShapePathInput,
 type XlsShapeFillInput, type XlsShapeFormatInput, type XlsShapeInput, type XlsShapeLineInput, type XlsShapeTextInput, type XlsWordArtInput,
} from './xls-shapes.js';

/** One cell of a `setCells` batch. `xf` defaults to the current or inherited format. */
export type XlsCellInput = { row: number; col: number; xf?: number } & (
 | { value: XlsCellValue; formula?: undefined }
 | { formula: string; value?: XlsCellValue });

export type XlsCellType = 'number' | 'string' | 'boolean' | 'error' | 'blank' | 'formula';
function cellType(cell: XlsCell): XlsCellType {
 if (cell.formula !== undefined || cell.formulaUndecoded || cell.arrayRange || cell.sharedFormula) return 'formula';
 if (cell.value === null) return 'blank';
 if (typeof cell.value === 'object') return 'error';
 return typeof cell.value as 'number' | 'string' | 'boolean';
}
function sameValue(left: XlsCellValue, right: XlsCellValue): boolean {
 return Object.is(left, right) || (isXlsErrorValue(left) && isXlsErrorValue(right) && left.error === right.error);
}

export type XlsReadonly<T> = T extends Map<infer K, infer V> ? ReadonlyMap<K, XlsReadonly<V>>
 : T extends readonly (infer V)[] ? readonly XlsReadonly<V>[]
 : T extends object ? { readonly [K in keyof T]: XlsReadonly<T[K]> } : T;

function snapshot<T>(value: T): XlsReadonly<T> {
 const copy = structuredClone(value);
 const freeze = (item: unknown): void => {
  if (!item || typeof item !== 'object' || ArrayBuffer.isView(item)) return;
  if (item instanceof Map) for (const entry of item.values()) freeze(entry);
  else for (const entry of Object.values(item)) freeze(entry);
  Object.freeze(item);
 };
 freeze(copy);
 return copy as XlsReadonly<T>;
}

/** Cell handle. Reads are snapshots; setters commit one document revision each. */
export class XlsCellNode {
 readonly #sheet: XlsSheetNode;
 constructor(private readonly document: XlsDocument, sheetIndex: number, readonly row: number, readonly col: number) {
  this.#sheet = document.sheets[sheetIndex]!;
  Object.freeze(this);
 }
 /** Current tab index of the cell's sheet. */
 get sheetIndex(): number { return this.#sheet.index; }
 get value(): XlsCellValue { return structuredClone(this.document.cellModel(this.sheetIndex, this.row, this.col).value); }
 /** Replaces a value or a formula. `null` leaves a formatted blank cell. */
 set value(value: XlsCellValue) { this.document.setCellValue(this.sheetIndex, this.row, this.col, value); }
 get snapshot(): XlsReadonly<XlsCell & { type: XlsCellType }> {
  const cell = this.document.cellModel(this.sheetIndex, this.row, this.col);
  return snapshot({ ...cell, type: cellType(cell) });
 }
 get xf(): number { return this.snapshot.xf; }
 /** Points the cell at an existing cell format of `workbook.xfs`. */
 set xf(xf: number) { this.document.setCellFormat(this.sheetIndex, this.row, this.col, xf); }
 get type(): XlsCellType { return cellType(this.document.cellModel(this.sheetIndex, this.row, this.col)); }
 get formula(): string | undefined { return this.snapshot.formula; }
 /** Writes a formula without evaluating it; see `setFormula` to supply its result. */
 set formula(formula: string | undefined) { this.setFormula(formula as string); }
 /** `value` is stored as the cached result until the file is recalculated (default 0). */
 setFormula(formula: string, value?: XlsCellValue): void {
  this.document.setCells(this.sheetIndex, [{ row: this.row, col: this.col, formula, value }]);
 }
 /** The formula in R1C1 notation, where a relative reference is an offset from this cell: `SUM(R[-3]C:R[-1]C)`. */
 get formulaR1C1(): string | undefined {
  const { formula } = this.snapshot;
  return formula === undefined ? undefined : toR1C1(formula, this.row, this.col);
 }
 set formulaR1C1(formula: string | undefined) { this.setFormula(fromR1C1(formula as string, this.row, this.col)); }
 get formulaUndecoded(): boolean | undefined { return this.snapshot.formulaUndecoded; }
 get style() { return this.document.workbook.xfs[this.xf]; }
 /** Changes only the given formatting, reusing or adding format records. */
 setStyle(patch: XlsStylePatch): void { this.document.setCellStyle(this.sheetIndex, this.row, this.col, patch); }
 /** The text split at its formatting runs; `font` is undefined where the cell's font applies. */
 get richText(): readonly { text: string; font?: XlsReadonly<XlsFont> }[] | undefined {
  const { value, richText } = this.snapshot;
  if (typeof value !== 'string' || !richText?.length) return undefined;
  const fonts = this.document.workbook.fonts;
  const runs = [...richText].sort((a, b) => a.start - b.start).filter(run => run.start < value.length);
  const parts = runs.map((run, i) => ({ text: value.slice(run.start, runs[i + 1]?.start), font: fonts[run.font] }));
  const lead = value.slice(0, runs[0]?.start);
  return Object.freeze([...(lead ? [{ text: lead }] : []), ...parts].filter(part => part.text));
 }
 /** Stores a string with explicit formatting runs. */
 setRichText(runs: readonly XlsRichTextRun[]): void { this.document.setCellRichText(this.sheetIndex, this.row, this.col, runs); }
 /** Phonetic guides over the characters of the text, with `visible` for whether the cell shows them. */
 get phonetic(): XlsReadonly<XlsPhonetic & { visible: boolean }> | undefined {
  const { phonetic } = this.snapshot;
  if (!phonetic) return undefined;
  const shown = this.document.workbook.sheets[this.sheetIndex]!.phoneticRanges?.some(area => this.row >= area.firstRow && this.row <= area.lastRow && this.col >= area.firstCol && this.col <= area.lastCol) ?? false;
  return { ...phonetic, visible: shown };
 }
 /** Sets phonetic guides, shows or hides them, or removes them with `null`. */
 setPhonetic(input: (Partial<XlsPhoneticInput> & { visible?: boolean }) | null): void { this.document.setCellPhonetic(this.sheetIndex, this.row, this.col, input); }
 /** Deletes the cell record, formatting included. The handle then refers to a missing cell. */
 remove(): void { this.document.removeCell(this.sheetIndex, this.row, this.col); }
}

/** Sheet handle, including read-only chart/macro tabs. Handles follow their sheet when tabs move. */
export class XlsSheetNode {
 constructor(private readonly document: XlsDocument, index: number) { void index; Object.freeze(this); }
 /** Tab position, or -1 after the sheet was deleted. */
 get index(): number { return this.document.sheets.indexOf(this); }
 get snapshot(): XlsReadonly<XlsSheet> {
  const sheet = this.document.workbook.sheets[this.index];
  if (!sheet) throw new UnsupportedOle2EditError('sheet-not-found');
  return sheet;
 }
 get name(): string { return this.snapshot.name; }
 /** Renames the tab. Formulas follow; text such as INDIRECT arguments does not. */
 set name(name: string) { this.document.renameSheet(this.index, name); }
 get kind() { return this.snapshot.kind; }
 get state(): XlsSheetState { return this.snapshot.state; }
 set state(state: XlsSheetState) { this.document.setSheetState(this.index, state); }
 /** Moves the tab to another position. */
 move(index: number): void { this.document.moveSheet(this.index, index); }
 /** Copies the sheet, by default next to this one as `Name (2)`. See `XlsDocument.copySheet`. */
 copy(name?: string, index?: number): XlsSheetNode { return this.document.copySheet(this.index, name, index); }
 /** Deletes the sheet. References to it become `#REF!`. This handle keeps index -1 afterwards. */
 remove(): void { this.document.removeSheet(this.index); }
 get merges() { return this.snapshot.merges; }
 get hyperlinks() { return this.snapshot.hyperlinks; }
 get comments() { return this.snapshot.comments; }
 get dataValidations() { return this.snapshot.dataValidations; }
 get conditionalFormats() { return this.snapshot.conditionalFormats; }
 get cells(): readonly XlsCellNode[] { const index = this.index; return Object.freeze(this.snapshot.cells.map(c => new XlsCellNode(this.document, index, c.row, c.col))); }
 cell(row: number, col: number): XlsCellNode {
  this.document.cellModel(this.index, row, col);
  return new XlsCellNode(this.document, this.index, row, col);
 }
 /** Creates an absent numeric cell; xf is an existing cell format index. */
 createNumericCell(row: number, col: number, value: number, xf: number): XlsCellNode {
  return this.document.createNumericCell(this.index, row, col, value, xf);
 }
 /** Creates an absent scalar cell in any row with an existing cell XF. */
 createCell(row: number, col: number, value: XlsCreatableCellValue, xf: number): XlsCellNode {
  return this.document.createCell(this.index, row, col, value, xf);
 }
 /** Sets a cell whether or not it exists. A new cell inherits its row or column format. */
 setCell(row: number, col: number, value: XlsCellValue, xf?: number): XlsCellNode {
  this.document.setCells(this.index, [{ row, col, value, xf }]);
  return new XlsCellNode(this.document, this.index, row, col);
 }
 /** Sets a formula in a new or existing cell, with an optional cached result. */
 setFormula(row: number, col: number, formula: string, value?: XlsCellValue): XlsCellNode {
  this.document.setCells(this.index, [{ row, col, formula, value }]);
  return new XlsCellNode(this.document, this.index, row, col);
 }
 /** Writes a formula in R1C1 notation. The same text gives matching formulas in every cell it is written to. */
 setFormulaR1C1(row: number, col: number, formula: string, value?: XlsCellValue): XlsCellNode {
  return this.setFormula(row, col, fromR1C1(formula, row, col), value);
 }
 /** Sets many cells as one revision; either all are written or none. */
 setCells(cells: readonly XlsCellInput[]): void { this.document.setCells(this.index, cells); }
 /** Enters one array formula over a range. `values` are optional cached results by row. */
 setArrayFormula(range: XlsRange, formula: string, values?: readonly (readonly XlsCellValue[])[]): void {
  this.document.setArrayFormula(this.index, range, formula, values);
 }
 /** Blanks a range and keeps its formats. Array formulas must lie inside it completely. */
 clearRange(range: XlsRange): void { this.document.clearRange(this.index, range); }
 /** Merges a range. Other cells with content are refused unless `discardValues` blanks them. */
 mergeCells(range: XlsRange, options: { discardValues?: boolean } = {}): void { this.document.mergeCells(this.index, range, options.discardValues === true); }
 /** Splits the merged range that contains a cell. */
 unmergeCells(row: number, col: number): void { this.document.unmergeCells(this.index, row, col); }
 /** Changes a row's height, visibility, outline level or default format. */
 setRow(row: number, patch: XlsRowPatch): void { this.document.setRow(this.index, row, patch); }
 /** Protects the sheet, or changes how it is protected. `password` in `current` is the present one, which only `enforceProtection` asks for. */
 protect(input: XlsProtectInput = {}, current: { password?: string } = {}): void { this.document.protectSheet(this.index, input, current.password); }
 /** Removes the protection. With `enforceProtection` this needs the password. */
 unprotect(password?: string): void { this.document.protectSheet(this.index, null, password); }
 /** How the sheet is protected; undefined when it is not. */
 get protection(): XlsReadonly<XlsSheetProtection> | undefined { return this.document.workbook.sheets[this.index]!.protection; }
 /** Gives the password of a range that stays editable with one, for later edits under `enforceProtection`. */
 unlockRange(name: string, password: string): void { this.document.unlockRange(this.index, name, password); }
 /** Works out the heights of the rows without one of their own, as Excel does when it opens the file. */
 measureRows(options: XlsRowFitOptions = {}): XlsFittedRow[] { return this.document.measureRows(this.index, options); }
 /** Stores these heights, so that `rows` has them before Excel has opened the file. Excel still fits the rows itself. */
 fitRows(options: XlsRowFitOptions = {}): XlsFittedRow[] { return this.document.fitRows(this.index, options); }
 /** Changes the width, visibility, outline level or default format of a span of columns. */
 setColumns(firstCol: number, lastCol: number, patch: XlsColumnPatch): void { this.document.setColumns(this.index, firstCol, lastCol, patch); }
 /** Links a range to a URL, file or workbook location, replacing a link on exactly this range. Cell text and style stay as they are. */
 setHyperlink(range: XlsRange, link: XlsHyperlinkInput): void { this.document.editRules(this.index, 'hyperlinks', editor => setHyperlink(editor, this.index, range, link)); }
 /** Removes every link that covers a cell. */
 removeHyperlink(row: number, col: number): void { this.document.editRules(this.index, 'hyperlinks', editor => removeHyperlink(editor, this.index, row, col)); }
 /** Adds a comment to a cell or changes its comment. */
 setComment(row: number, col: number, comment: XlsCommentInput): void { this.document.editRules(this.index, 'comments', editor => setComment(editor, this.index, row, col, comment)); }
 removeComment(row: number, col: number): void { this.document.editRules(this.index, 'comments', editor => removeComment(editor, this.index, row, col)); }
 /** Adds a validation rule. Relative references in its formulas read from the first cell of the first range. */
 addDataValidation(ranges: readonly XlsRange[], rule: XlsDataValidationInput): void { this.document.editRules(this.index, 'dataValidations', editor => addDataValidation(editor, this.index, ranges, rule)); }
 /** Replaces the rule at a position of `dataValidations`. */
 replaceDataValidation(index: number, ranges: readonly XlsRange[], rule: XlsDataValidationInput): void { this.document.editRules(this.index, 'dataValidations', editor => addDataValidation(editor, this.index, ranges, rule, index)); }
 removeDataValidation(index: number): void { this.document.editRules(this.index, 'dataValidations', editor => removeDataValidation(editor, this.index, index)); }
 /** Adds up to three rules on ranges. Relative references read from the first cell of the first range. */
 addConditionalFormat(ranges: readonly XlsRange[], rules: readonly XlsConditionalRuleInput[]): void { this.document.editRules(this.index, 'conditionalFormats', editor => addConditionalFormat(editor, this.index, ranges, rules)); }
 /** Removes the group at a position of `conditionalFormats`. */
 removeConditionalFormat(index: number): void { this.document.editRules(this.index, 'conditionalFormats', editor => removeConditionalFormat(editor, this.index, index)); }
 get pictures(): readonly XlsPictureNode[] { return Object.freeze(this.document.sheetObjects(this.index).pictures.map(item => new XlsPictureNode(this.document, this, item.id))); }
 /** Adds a PNG, JPEG, BMP, EMF or placeable WMF image. Without a size it gets the image's own. */
 insertPicture(image: XlsImageSource, position: XlsPictureInput & { row: number; col: number }): XlsPictureNode { return addPictureNode(this.document, this, image, position); }
 /** Autoshapes, lines, connectors, text boxes, WordArt and groups, in drawing order. */
 get shapes(): readonly XlsShapeNode[] { return Object.freeze(this.document.sheetObjects(this.index).shapes.map(item => new XlsShapeNode(this.document, this, item.id))); }
 /** Draws an outline of lines and curves; coordinates are points unless `width` and `height` scale them. */
 insertFreeform(path: XlsShapePathInput, input: XlsNewFreeformInput): XlsShapeNode { return addFreeformNode(this.document, this, path, input); }
 /** Adds a preset shape such as `rectangle`, or a `textBox`. `xlsShapeTypes()` lists the presets. */
 insertShape(type: string, input: XlsNewShapeInput): XlsShapeNode { return addShapeNode(this.document, this, type, input); }
 /** Adds text drawn as a picture. */
 insertWordArt(text: string, input: XlsNewWordArtInput): XlsShapeNode { return addWordArtNode(this.document, this, text, input); }
 /** Adds a line, or a connector whose ends can hold on to shapes. */
 insertConnector(kind: XlsConnectorKind, from: XlsConnectorEnd, to: XlsConnectorEnd, input: XlsNewConnectorInput = {}): XlsShapeNode { return addConnectorNode(this.document, this, kind, from, to, input); }
 /** Groups shapes, pictures and charts by object id. */
 groupShapes(ids: readonly number[], name?: string): XlsShapeNode { return addGroupNode(this.document, this, ids, name); }
 /** Form controls: buttons, check boxes, lists, scroll bars and so on. */
 get controls(): readonly XlsControlNode[] { return Object.freeze(this.document.sheetObjects(this.index).controls.map(item => new XlsControlNode(this.document, this, item.id))); }
 insertControl(kind: XlsNewControlKind, input: XlsNewControlInput): XlsControlNode { return addControlNode(this.document, this, kind, input); }
 /** Embedded and linked objects and ActiveX controls. */
 get oleObjects(): readonly XlsOleObjectNode[] { return Object.freeze(this.document.sheetObjects(this.index).oleObjects.map(item => new XlsOleObjectNode(this.document, this, item.id))); }
 /** Embeds a file, or links to one with `path`, shown by a preview picture. */
 insertOleObject(input: XlsNewOleObjectInput): XlsOleObjectNode { return addOleObjectNode(this.document, this, input); }
 /** Adds an ActiveX control of Microsoft Forms, such as a `commandButton` or `comboBox`. */
 insertActiveX(type: XlsActiveXType, input: XlsNewActiveXInput): XlsOleObjectNode { return addActiveXNode(this.document, this, type, input); }
 /** Adds an ActiveX control of another library from its class and the state it wrote. The library has to be installed where the file is used. */
 insertCustomActiveX(input: XlsNewCustomActiveXInput): XlsOleObjectNode { return addCustomActiveXNode(this.document, this, input); }
 /** Charts on this worksheet, or the one chart of a chart sheet. */
 get charts(): readonly XlsChartNode[] { return Object.freeze(this.document.sheetObjects(this.index).charts.map(item => new XlsChartNode(this.document, this, item.id))); }
 /** Adds a chart. Its references name their sheet, as in `Data!$B$2:$B$9`. */
 insertChart(chart: XlsChartInput, position: XlsNewObjectInput): XlsChartNode { return addChartNode(this.document, this, chart, position); }
 /**
  * Changes the source of a pivot table, or whether Excel rebuilds it when it opens the file. The cells
  * of the table keep their old results until then. Tables that share a cache change together.
  */
 updatePivotTable(name: string, change: XlsPivotTableInput): void { this.document.updatePivotTable(this.index, name, change); }
 /**
  * Reads the source cells again and rebuilds the table, with all others that share its data. For a
  * table on another workbook or an external query, `options` gives that workbook or the new rows.
  */
 refreshPivotTable(name: string, options: XlsPivotData = {}): void { const copy = copyPivotInput(options); this.document.editPivots((editor) => editor.refresh(this.index, name, copy)); }
 /** Creates a pivot table on cells with a header row. The cells it fills must be empty. */
 addPivotTable(input: XlsNewPivotTableInput): void {
  const copy = copyPivotInput(input);
  this.document.editPivots((editor) => editor.add(this.index, copy));
 }
 /** Removes a pivot table and its cells. */
 removePivotTable(name: string): void { this.document.editPivots((editor) => editor.remove(this.index, name)); }
 /** Lists of the sheet, which Excel 2007 and later call tables. */
 get lists() { return this.snapshot.lists ?? Object.freeze([]); }
 /** Makes a list (table) of cells. Its header cells become unique texts. */
 addList(input: XlsNewListInput): void { const copy = structuredClone(input); this.document.editLists(this.index, (lists) => lists.add(copy)); }
 /** Renames or resizes a list, or changes its columns, total row, filters or looks. */
 updateList(name: string, change: XlsListInput): void { const copy = structuredClone(change); this.document.editLists(this.index, (lists) => lists.update(name, copy)); }
 /** Turns a list into plain cells; `clear` empties them too. */
 removeList(name: string, options: { clear?: boolean } = {}): void { const clear = options.clear === true; this.document.editLists(this.index, (lists) => lists.remove(name, clear)); }
 /** Query tables of the sheet, with their sources. */
 get queryTables() { return this.snapshot.queries ?? Object.freeze([]); }
 /** Adds a query table with the rows it returned. Nothing is fetched; Excel can refresh it later. */
 addQueryTable(input: XlsQueryTableInput): void { const copy = structuredClone(input); this.document.editQueries(this.index, (queries) => queries.add(copy)); }
 /**
  * Replaces the rows of a query table by new ones that the caller fetched. As in Excel, the cells
  * below move down for more rows and up for fewer, and formulas follow; `overwrite` leaves them.
  */
 refreshQueryTable(name: string, result: XlsQueryRows): void { const copy = structuredClone(result); this.document.refreshQuery(this.index, name, copy); }
 /** Removes a query table and keeps its cells; `clear` empties them too. */
 removeQueryTable(name: string, options: { clear?: boolean } = {}): void { const clear = options.clear === true; this.document.editQueries(this.index, (queries) => queries.remove(name, clear)); }
 /** The filter of the sheet itself. Lists have their own. */
 get autoFilter() { return this.snapshot.autoFilter; }
 /** Puts filter buttons on the first row of a range and hides the rows that the filters exclude. `null` removes the filter. */
 setAutoFilter(range: XlsRange | null, options: XlsSheetFilterInput = {}): void { this.document.setAutoFilter(this.index, range, options); }
}

/** A copy that later changes by the caller do not reach. */
function copyPivotInput<T extends XlsPivotData>(input: T): T {
 const { externalWorkbook, ...rest } = input;
 return { ...structuredClone(rest), ...(externalWorkbook ? { externalWorkbook } : {}) } as T;
}

/** Parts that one change of a drawing can touch: a member moves its group, a shape its connectors. */
/** Streams of a shared workbook: who has it open, and its change history. */
const HISTORY: ReadonlySet<string> = new Set(['User Names', 'Revision Log']);
const OBJECTS: readonly ('pictures' | 'charts' | 'shapes' | 'controls' | 'oleObjects' | 'unsupported')[] = ['pictures', 'charts', 'shapes', 'controls', 'oleObjects', 'unsupported'];

const XLS_CAPABILITIES = Object.freeze({
  read: Object.freeze(['BIFF8 worksheets', 'cell values and cached formulas', 'styles and merges', 'opaque compound streams']),
  write: Object.freeze(['values, blanks and removal of any worksheet cell in any row', 'formula text, including array formulas', 'formula results through recalculate()', 'cell styles, rich text runs, merges, row and column layout', 'comments, hyperlinks, data validation and conditional formats', 'inserting, replacing, adjusting, moving, resizing and removing pictures', 'creating, formatting, moving, grouping and removing shapes, connectors, text boxes and WordArt, also inside charts', 'creating, changing, moving and removing charts', 'creating, changing, moving and removing form controls, ActiveX controls of Microsoft Forms, embedded and linked objects and camera pictures', 'creating, changing, refreshing and removing pivot tables', 'creating, changing, filtering and removing lists, sheet filters and query tables', 'phonetic guides, row heights and sheet protection', 'saving as Excel 5.0/95 through toBiff5()', 'adding, copying, removing, moving, renaming and hiding sheets, defined names', 'existing NUMBER/RK/MULRK numeric values', 'explicit absent scalar cells in verified existing row blocks', 'existing LABELSST/NUMBER/RK/MULRK plain string values', 'existing NUMBER/RK/MULRK/BOOLERR boolean and error values', 'existing BLANK/MULBLANK cells to number, plain string, boolean or error values', 'existing BOOLERR cells to finite number or plain string values', 'existing LABELSST strings to finite number, boolean or error values']),
  limitations: Object.freeze(['Excel 5.0/95 workbooks are read-only until upgradeToBiff8()', 'Formulas are calculated only by recalculate() or after calculateAutomatically(); both list those they cannot calculate', 'Part of an array formula or data table cannot change on its own', 'Workbooks with unknown record types that could hold a stream position refuse edits that move records', 'Plain string replacement removes rich text runs; use setRichText to keep or set them', 'ActiveX controls of other libraries than Microsoft Forms need state bytes from the caller', 'Query tables take their rows from the caller', 'Pivot tables on queries, other workbooks and OLAP cubes take their data from the caller']),
 });
export interface XlsCompactOptions {
 /** Also remove the change history of a shared workbook. The workbook is then no longer shared. */
 changeHistory?: boolean;
 /**
  * Also remove the values kept for links to other workbooks. Formulas keep their results until
  * they are calculated, and Excel does not store such values again (its option "Save external link values").
  */
 externalValues?: boolean;
}

/** Excel document. BIFF8 files are editable, files of Excel 95 and earlier only after `upgradeToBiff8()`. Every edit is verified before it is committed; formulas are calculated by `recalculate()` only. */
export class XlsDocument extends Ole2DocumentBase {
 get kind(): 'xls' { return 'xls'; }
 get capabilities() { return XLS_CAPABILITIES; }
 #sheetNodes: readonly XlsSheetNode[];
 get sheets(): readonly XlsSheetNode[] { return this.#sheetNodes; }
 #model: XlsWorkbook;
 #needsRecalculation = false;
 #screenDpi = 96;
 readonly #opened = new WeakMap<XlsSheetNode, Set<string>>();
 /**
  * Refuse the changes that Excel would not let its user make on a protected sheet or to protected
  * tabs (`sheet-is-protected`, `structure-is-protected`). Off by default: protection only guards against mistakes.
  */
 enforceProtection = false;
 #settingCellValue = false;
 #automatic: XlsCalculationOptions | undefined;
 /** Whether the running call changed something that formulas can depend on. */
 #changed = false;
 #lastCalculation: XlsCalculationResult | undefined;
 #options: XlsReadOptions = {};
 constructor(input: Uint8Array) {
  super(input, true);
  const bytes = this.getBytes();
  const streams = this.hasNoContainer ? ['Book'] : ['Workbook', 'Book'].filter(name => readCompoundFileStream(bytes, [name]) !== undefined);
  if (streams.length === 0) throw new Ole2DocumentError('format-mismatch', 'The compound file has no root Excel workbook stream.');
  if (streams.length !== 1) throw new Ole2DocumentError('ambiguous-format', 'The compound file has multiple Excel workbook streams.');
  this.#model = readXlsWorkbook(bytes, this.#options);
  this.#sheetNodes = Object.freeze(this.#model.sheets.map((_, index) => new XlsSheetNode(this, index)));
 }
 /** @internal */
 readAgain(options: XlsReadOptions): void {
  this.#options = { externalPaths: options.externalPaths };
  this.#model = readXlsWorkbook(this.getBytes(), this.#options);
 }
 get workbook(): XlsReadonly<XlsWorkbook> { return snapshot(this.#model); }
 get recalculationRequired(): boolean { return this.#needsRecalculation; }
 /** @internal Used by stable cell handles; returns an isolated read snapshot. */
 cellModel(sheetIndex: number, row: number, col: number): XlsCell {
  if (!this.#model.sheets[sheetIndex]) throw new UnsupportedOle2EditError('sheet-not-found');
  if (!Number.isInteger(row) || row < 0 || row > 65535 || !Number.isInteger(col) || col < 0 || col > 255)
   throw new UnsupportedOle2EditError('invalid-cell-coordinate');
  const cells = this.#model.sheets[sheetIndex]?.cells.filter(c => c.row === row && c.col === col);
  if (!cells?.length) throw new UnsupportedOle2EditError('cell-not-found');
  if (cells.length !== 1) throw new UnsupportedOle2EditError('ambiguous-cell');
  return structuredClone(cells[0]!);
 }
 /** @internal Drawing objects of a sheet, without copying its cells. */
 sheetObjects(sheetIndex: number): XlsReadonly<Pick<XlsSheet, 'pictures' | 'charts' | 'shapes' | 'controls' | 'oleObjects'>> {
  const sheet = this.#model.sheets[sheetIndex];
  if (!sheet) throw new UnsupportedOle2EditError('sheet-not-found');
  return snapshot({ pictures: sheet.pictures, charts: sheet.charts, shapes: sheet.shapes, controls: sheet.controls, oleObjects: sheet.oleObjects });
 }
 /** @internal Storages next to the workbook stream, for reading. */
 storages(): XlsStorages { return new XlsStorages(this.getBytes()); }
 /** @internal Values of a range by row, null where there is no cell. */
 rangeValues(sheetIndex: number, { firstRow, lastRow, firstCol, lastCol }: XlsRange): XlsCellValue[] {
  const width = lastCol - firstCol + 1, values = new Array<XlsCellValue>((lastRow - firstRow + 1) * width).fill(null);
  for (const { row, col, value } of this.#model.sheets[sheetIndex]?.cells ?? [])
   if (row >= firstRow && row <= lastRow && col >= firstCol && col <= lastCol) values[(row - firstRow) * width + col - firstCol] = structuredClone(value);
  return values;
 }
 /** @internal All changes are validated and parsed before committing bytes. */
 setCellValue(sheetIndex: number, row: number, col: number, value: XlsCellValue): void {
  const sheet = this.#model.sheets[sheetIndex];
  const guided = typeof value === 'string' && sheet?.cells.find(cell => cell.row === row && cell.col === col)?.phonetic;
  if (sheet && typeof value === 'string' && (guided || headerAt(sheet, row, col))) return this.setCells(sheetIndex, [{ row, col, value }]);
  this.#exclusive(() => this.#applyCellValue(sheetIndex, row, col, value));
 }
 /** @internal Explicit bounded creation; existing handles remain current. */
 createNumericCell(sheetIndex: number, row: number, col: number, value: number, xf: number): XlsCellNode {
  if (typeof value !== 'number') throw new UnsupportedOle2EditError('invalid-edit');
  return this.createCell(sheetIndex, row, col, value, xf);
 }
 /** Explicit scalar creation is staged and committed as one document revision. */
 createCell(sheetIndex: number, row: number, col: number, value: XlsCreatableCellValue, xf: number): XlsCellNode {
  return this.#exclusive(() => {
   if (typeof value === 'object') {
    const normalized = normalizeXlsErrorValue(value);
    if (!normalized) throw new UnsupportedOle2EditError('invalid-edit');
    value = normalized;
   }
   if (this.#model.sheets[sheetIndex]?.kind !== 'worksheet') throw new UnsupportedOle2EditError('sheet-not-supported');
   const worksheetIndex = this.#model.sheets.slice(0, sheetIndex).filter(s => s.kind === 'worksheet').length;
   const result = createXlsCell(this.getBytes(), {row, col, value, xf, worksheetIndex});
   if (result.status !== 'edited') {
    if (result.reason === 'invalid-edit') throw new UnsupportedOle2EditError(result.reason);
    if (this.#model.sheets[sheetIndex]?.cells.some(c => c.row === row && c.col === col)) throw new UnsupportedOle2EditError('cell-already-exists');
    const content = value;
    this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col }, true, editor => editor.setCell(sheetIndex, row, col, { value: content }, xf),
     next => holds(next, sheetIndex, row, col, content, xf));
    return new XlsCellNode(this, sheetIndex, row, col);
   }
   const next = readXlsWorkbook(result.bytes, this.#options), selected = next.sheets[sheetIndex]?.cells.filter(c => c.row === row && c.col === col);
   if (selected?.length !== 1 || !sameValue(selected[0]!.value, value) || selected[0]!.xf !== xf) throw new UnsupportedOle2EditError('edit-verification-failed');
   this.#enforce(next, { cells: () => true });
   this.commitBytes(result.bytes); this.#model = next; this.#needsRecalculation = this.#changed = true;
   return new XlsCellNode(this, sheetIndex, row, col);
  });
 }
 #applyCellValue(sheetIndex: number, row: number, col: number, value: XlsCellValue): void {
  if (value !== null && typeof value === 'object') {
   const normalized = normalizeXlsErrorValue(value);
   if (!normalized) throw new UnsupportedOle2EditError('value-type-not-supported');
   value = normalized;
  }
  const cell = this.cellModel(sheetIndex, row, col);
  const sheet = this.#model.sheets[sheetIndex];
  if (sheet?.kind !== 'worksheet') throw new UnsupportedOle2EditError('sheet-not-supported');
  const formula = cell.formula !== undefined || cell.formulaUndecoded || cell.arrayRange || cell.sharedFormula;
  if (!formula && cell.value === null && value === null) return;
  const general = (): void => this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col }, true, editor => editor.setCell(sheetIndex, row, col, { value }),
   next => holds(next, sheetIndex, row, col, value, cell.xf));
  if (formula || value === null) return general();
  if (typeof value !== 'number' && typeof value !== 'string' && typeof value !== 'boolean' && !isXlsErrorValue(value))
   throw new UnsupportedOle2EditError('value-type-not-supported');
  const boolError = typeof cell.value === 'boolean' || isXlsErrorValue(cell.value);
  if (typeof value === 'number' && !Number.isFinite(value))
   throw new UnsupportedOle2EditError('numeric-type-change-not-supported');
  if (typeof value === 'string' && cell.value !== null && typeof cell.value !== 'number' && typeof cell.value !== 'string' && !boolError)
   throw new UnsupportedOle2EditError('string-type-change-not-supported');
  if (sameValue(cell.value, value)) return;
  const worksheetIndex = this.#model.sheets.slice(0, sheetIndex).filter(s => s.kind === 'worksheet').length;
  const edit = { row, col, value, worksheetIndex };
  const result = cell.value === null ? editXlsBlankCell(this.getBytes(), { ...edit, value })
   : typeof cell.value === 'string' && typeof value !== 'string' ? editXlsStringScalarCell(this.getBytes(), { ...edit, value })
   : boolError && (typeof value === 'number' || typeof value === 'string') ? editXlsBoolErrorScalarCell(this.getBytes(), { ...edit, value }) : typeof value === 'number'
   ? editXlsNumericCell(this.getBytes(), { ...edit, value })
   : typeof value === 'string' ? editXlsPreservedStringCell(this.getBytes(), { ...edit, value })
   : editXlsBoolErrorCell(this.getBytes(), { ...edit, value });
  if (result.status !== 'edited') return general();
  const next = readXlsWorkbook(result.bytes, this.#options);
  const selected = next.sheets[sheetIndex]?.cells.filter(c => c.row === row && c.col === col);
  if (selected?.length !== 1 || !sameValue(selected[0]!.value, value))
   throw new UnsupportedOle2EditError('edit-verification-failed');
  this.#enforce(next, { cells: () => true });
  this.commitBytes(result.bytes);
  this.#model = next;
  this.#needsRecalculation = this.#changed = true;
 }
 #vba: VbaDocument | undefined;
 /** The macro project of the workbook. Its macros are text here and never run. */
 get vba(): VbaDocument {
  return this.#vba ??= xlsVba({ bytes: () => this.getBytes(), current: () => this.#model.biffVersion === 8, controls: () => sheetControls(this.#model), edit: apply => this.#exclusive(() => this.#edit({}, false, apply)), properties: () => this.documentProperties });
 }
 /** One transaction: edit a private copy, re-read it, verify it, then commit. */
 #edit(change: DeclaredChange, recalculate: boolean, apply: (editor: XlsWorkbookEditor) => void, check: (next: XlsWorkbook) => boolean = () => true, finish: (bytes: Uint8Array) => Uint8Array = bytes => bytes, guarded = true): void {
  try {
   const input = this.getBytes(), stream = workbookStream(input);
   const editor = new XlsWorkbookEditor(stream.bytes, input, this.#screenDpi);
   apply(editor);
   let bytes = finish(editor.storages.apply(storeWorkbookStream(input, stream.name, editor.finish())));
   let next = readXlsWorkbook(bytes, this.#options);
   const followed = followControls(bytes, workbookStream(bytes).bytes, this.#model, next);
   if (followed !== bytes) next = readXlsWorkbook(bytes = followed, this.#options);
   if (!check(next)) throw new XlsRefusal('edit-verification-failed');
   const unrelated = unrelatedChange(this.#model, next, change);
   if (unrelated !== undefined) throw new XlsRefusal(`edit-verification-failed: ${unrelated}`);
   if (guarded) this.#enforce(next, change);
   this.commitBytes(bytes);
   this.#model = next;
   if (recalculate) this.#needsRecalculation = true;
   // Three-dimensional references, SHEET, INDIRECT and SUBTOTAL depend on tabs and hidden rows too.
   if (recalculate || change.order || change.parts?.keys.some(key => key === 'name' || key === 'rows')) this.#changed = true;
  } catch (error) {
   if (error instanceof XlsFormulaError) throw new UnsupportedOle2EditError(error.message);
   if (error instanceof XlsRefusal || error instanceof EditError) throw new UnsupportedOle2EditError(error.reason);
   throw error;
  }
 }
 /**
  * Resolution of the screen that sizes of pictures, shapes and charts in points are meant for: 96 at a
  * scale of 100 %, 144 at 150 %. The file holds only the cells an object covers, and Excel makes
  * columns a little wider or narrower at each scale. Pictures of charts that Excel 2007 or later never saved
  * are laid out for it too. Affects only later changes; not stored in the file.
  */
 get screenDpi(): number { return this.#screenDpi; }
 set screenDpi(dpi: number) {
  if (typeof dpi !== 'number' || !(dpi >= 48 && dpi <= 960)) throw new RangeError('dpi');
  this.#screenDpi = dpi;
 }
 /**
  * Rewrites a workbook of Excel 95 or earlier as an Excel 97-2003 one, so that it can be edited. Returns
  * what the new file does not have, such as pivot tables with calculated fields and damaged objects; an empty list means
  * that everything this package reads was kept. A workbook that needs no upgrade is not changed.
  * The tabs of macro modules go, because their code moves to the project of the workbook. Macros that a
  * password protects are kept only with that password, which then protects the project.
  */
 upgradeToBiff8(options: { readonly macroPassword?: string } = {}): string[] {
  if (this.#model.biffVersion === 8) return [];
  try {
   const input = this.getBytes();
   const { bytes, model, lost, order }: UpgradedMacros = this.#model.biffVersion === 5
    ? carryMacros(input, this.#model, upgradeBiff5Workbook(input, this.#model, this.#options), this.#options, options.macroPassword)
    : upgradeOldWorkbook(input, this.#model);
   this.commitBytes(bytes);
   this.#model = model;
   if (order) this.#sheetNodes = Object.freeze(this.#sheetNodes.filter((_, tab) => order[tab] !== undefined));
   this.#needsRecalculation = true;
   return lost;
  } catch (error) {
   if (error instanceof XlsRefusal || error instanceof EditError) throw new UnsupportedOle2EditError(error.reason);
   throw error;
  }
 }
 /**
  * The workbook as an Excel 5.0/95 file, with a list of what that format does not have. This
  * document does not change. Excel does the same with "Excel 5.0/95 Workbook" as the file type.
  */
 toBiff5(options: XlsBiff5Options = {}): XlsBiff5Result {
  if (this.#model.biffVersion !== 8) return { bytes: this.getBytes(), lost: [] };
  try {
   return writeBiff5Workbook(this.getBytes(), this.#model, options);
  } catch (error) {
   if (error instanceof XlsRefusal || error instanceof EditError) throw new UnsupportedOle2EditError(error.reason);
   throw error;
  }
 }
 /**
  * The workbook as a file of Excel 2, 3 or 4, with a list of what that format does not have. This
  * document does not change. Files of Excel 2 and 3 have one worksheet: that of `sheet`, or the
  * active one. Excel 4 gets a workbook of all worksheets and chart sheets, or one worksheet when `sheet` is given.
  */
 toBiff(version: 2 | 3 | 4, options: XlsOldBiffOptions = {}): XlsBiff5Result {
  if (![2, 3, 4].includes(version)) throw new RangeError('The version must be 2, 3 or 4');
  const { sheet, ...rest } = options;
  try {
   const newer = this.#model.biffVersion === 8 ? writeBiff5Workbook(this.getBytes(), this.#model, rest) : { bytes: this.getBytes(), lost: [] };
   const { bytes, lost } = writeOldWorkbook(workbookStream(newer.bytes).bytes, version, sheet);
   return { bytes, lost: joinLosses(newer.lost, lost) };
  } catch (error) {
   if (error instanceof XlsRefusal || error instanceof EditError) throw new UnsupportedOle2EditError(error.reason);
   throw error;
  }
 }
 /**
  * Rewrites the file with only what it still uses. Edits leave released sectors and unused
  * shared strings behind, which can hold replaced and deleted text and pictures, and Excel the
  * end of a longer user name behind the name of who saved the file last. The options
  * also remove what a workbook keeps on purpose.
  */
 compact(options: XlsCompactOptions = {}): void {
  const { changeHistory, externalValues } = options;
  if (this.#settingCellValue) throw new UnsupportedOle2EditError('reentrant-cell-edit');
  const rebuild = (bytes: Uint8Array): Uint8Array => {
   // The stream has what a SharePoint server sent for its lists.
   const linked = this.#model.sheets.some(({ lists }) => lists?.some(({ source }) => source === 'sharePoint'));
   try { return compactCompoundFile(bytes, undefined, name => (!!changeHistory && HISTORY.has(name)) || (!linked && name.toLowerCase() === 'list data')); }
   catch (error) { throw error instanceof Ole2CompactError ? new XlsRefusal(error.message) : error; }
  };
  const cleared = (next: XlsWorkbook): boolean => !externalValues || (next.externalBooks ?? []).every(({ sheets }) => sheets.every(({ cells }) => !cells));
  if (this.#model.biffVersion === 8) return this.#edit({ externalCells: externalValues === true }, false, editor => { editor.sst.compact(); clearUserNames(editor.stream.globals); if (externalValues) dropExternalValues(editor.stream.globals); }, cleared, rebuild);
  if (externalValues && this.#model.biffVersion !== 5) throw new UnsupportedOle2EditError(`biff${this.#model.biffVersion}-read-only`);
  try {
   const input = this.getBytes();
   if (this.hasNoContainer) return this.commitBytes(compactOldStream(input));
   const { name, bytes } = workbookStream(input), next = compactOldStream(bytes, externalValues);
   const output = rebuild(storeWorkbookStream(input, name, next));
   if (externalValues) {
    const model = readXlsWorkbook(output, this.#options);
    const unrelated = cleared(model) ? unrelatedChange(this.#model, model, { externalCells: true }) : 'external values';
    if (unrelated !== undefined) throw new XlsRefusal(`edit-verification-failed: ${unrelated}`);
    this.#model = model;
   }
   this.commitBytes(output);
  } catch (error) { throw error instanceof XlsRefusal || error instanceof EditError ? new UnsupportedOle2EditError(error.reason) : error; }
 }
 /** @internal */
 updatePivotTable(sheetIndex: number, name: string, change: XlsPivotTableInput): void {
  const wanted = copyPivotInput(change);
  if (rebuildsPivot(wanted)) return this.editPivots(editor => editor.update(sheetIndex, name, wanted));
  this.#exclusive(() => {
   const input = wanted, path = (stream: string) => ['_SX_DB_CUR', stream];
   let cache: { stream: string; bytes: Uint8Array } | undefined;
   this.#edit({ pivots: true }, false, editor => {
    cache = editPivotTable(this.#model, editor.stream.globals, editor.sheet(sheetIndex).records, name, input, stream => readCompoundFileStream(this.getBytes(), path(stream)));
   }, undefined, bytes => replaceCompoundFileStream(bytes, path(cache!.stream), cache!.bytes));
  });
 }
 /** @internal */
 editPivots(run: (editor: PivotEditor) => void): void {
  this.#exclusive(() => {
   let pivots: PivotEditor | undefined;
   this.#edit({ pivots: true, formats: sheet => pivots?.formats.get(sheet), cells: (tab, row, col) => pivots?.changes.cells.has(`${tab},${row},${col}`) ?? false }, true, editor => {
    pivots = new PivotEditor(editor, this.#model, stream => readCompoundFileStream(this.getBytes(), ['_SX_DB_CUR', stream]), new Date());
    run(pivots);
   }, undefined, bytes => storeStreams(bytes, '_SX_DB_CUR', pivots!.changes.streams));
  });
 }
 /** @internal */
 editLists(sheetIndex: number, run: (lists: ListEditor) => void): void {
  this.#exclusive(() => {
   let lists: ListEditor | undefined;
   this.#edit({ parts: { sheet: sheetIndex, keys: ['lists', 'rows', 'unsupported'] }, cells: (s, r, c) => s === sheetIndex && (lists?.touched.has(`${r},${c}`) ?? false) }, true, editor => {
    lists = new ListEditor(editor, this.#model, sheetIndex);
    run(lists);
   });
  });
 }
 /** @internal */
 editQueries(sheetIndex: number, run: (queries: QueryEditor) => void): void { this.#exclusive(() => this.#changeQueries(sheetIndex, run)); }
 #changeQueries(sheetIndex: number, run: (queries: QueryEditor) => void): void {
  let queries: QueryEditor | undefined;
  this.#edit({ parts: { sheet: sheetIndex, keys: ['queryTables', 'queries', 'hyperlinks', 'lists', 'rows', 'conditionalFormats', 'unsupported'] }, names: true, cells: (s, r, c) => s === sheetIndex && (queries?.touched.has(`${r},${c}`) ?? false) }, true, editor => {
   queries = new QueryEditor(editor, this.#model, sheetIndex);
   run(queries);
  });
 }
 /** @internal */
 refreshQuery(sheetIndex: number, name: string, result: XlsQueryRows): void {
  this.#exclusive(() => {
   const bytes = this.getBytes(), model = this.#model, needed = this.#needsRecalculation;
   try {
    const plan = this.#queryMoves(sheetIndex, name, result);
    for (const step of plan.steps) {
     const before = this.#model.sheets[sheetIndex]!;
     this.#edit({ cells: s => s === sheetIndex, parts: { sheet: sheetIndex, keys: SHEET_PARTS }, formulas: true, names: true, pivots: true }, true,
      editor => shiftCells(editor, this.#model, sheetIndex, step, plan), next => keptCells(before, next.sheets[sheetIndex]!, step));
    }
    this.#changeQueries(sheetIndex, queries => queries.refresh(name, result, plan));
   } catch (error) {
    if (this.#model !== model) { this.commitBytes(bytes); this.#model = model; this.#needsRecalculation = needed; }
    throw error;
   }
  });
 }
 #queryMoves(sheetIndex: number, name: string, result: XlsQueryRows): ReturnType<QueryEditor['moves']> {
  try {
   const bytes = this.getBytes();
   return new QueryEditor(new XlsWorkbookEditor(workbookStream(bytes).bytes, bytes, this.#screenDpi), this.#model, sheetIndex).moves(name, result);
  } catch (error) {
   throw error instanceof XlsRefusal || error instanceof EditError ? new UnsupportedOle2EditError(error.reason) : error;
  }
 }
 /** @internal */
 setAutoFilter(sheetIndex: number, range: XlsRange | null, options: XlsSheetFilterInput): void {
  this.#exclusive(() => {
   const area = range && { ...range }, input = structuredClone(options);
   this.#edit({ parts: { sheet: sheetIndex, keys: ['autoFilter', 'rows', 'unsupported'] }, names: true }, false, editor => setSheetFilter(editor, this.#model, sheetIndex, area, input));
  });
 }
 #checkWritable(): void {
  if (this.#model.biffVersion !== 8) throw new UnsupportedOle2EditError(`biff${this.#model.biffVersion}-read-only`);
  if (this.#settingCellValue) throw new UnsupportedOle2EditError('reentrant-cell-edit');
 }
 /** Callers' objects can run code while they are read; keep those reads out of a running edit. */
 #enforce(next: XlsWorkbook, change: DeclaredChange): void {
  if (!this.enforceProtection) return;
  let stream: XlsStreamModel | undefined;
  const reason = protectionBreach(this.#model, next, change, {
   objects: sheet => {
    stream ??= parseXlsStream(workbookStream(this.getBytes()).bytes);
    return unlockedObjects(stream.bounds.get(stream.globals.filter(({ op }) => op === 0x0085)[sheet]!)?.records ?? []);
   },
   opened: (sheet, range) => this.#opened.get(this.#sheetNodes[sheet]!)?.has(range.toLowerCase()) ?? false,
  });
  if (reason) throw new UnsupportedOle2EditError(reason);
 }
 /** @internal */
 protectSheet(sheetIndex: number, input: XlsProtectInput | null, password?: string): void {
  this.#exclusive(() => {
   const own = structuredClone(input), sheet = this.#model.sheets[sheetIndex];
   if (sheet?.kind !== 'worksheet') throw new UnsupportedOle2EditError('sheet-not-supported');
   this.#checkPassword(sheet.protection?.passwordHash, password);
   this.#edit({ parts: { sheet: sheetIndex, keys: ['protection'] } }, false, editor => protectSheet(editor.sheet(sheetIndex), own),
    next => (next.sheets[sheetIndex]!.protection === undefined) === (own === null), undefined, false);
  });
 }
 /** @internal */
 unlockRange(sheetIndex: number, name: string, password: string): void {
  const range = this.#model.sheets[sheetIndex]?.protection?.ranges?.find(item => item.name.toLowerCase() === name.toLowerCase());
  if (!range) throw new UnsupportedOle2EditError('protection-range-not-found');
  try { if (range.passwordHash && protectionHash(password) !== range.passwordHash) throw new XlsRefusal('wrong-password'); }
  catch (error) { throw error instanceof XlsRefusal ? new UnsupportedOle2EditError(error.reason) : error; }
  const node = this.#sheetNodes[sheetIndex]!;
  this.#opened.set(node, (this.#opened.get(node) ?? new Set()).add(name.toLowerCase()));
 }
 /** Protects the order, names and visibility of the sheets, as `Protect Workbook` does in Excel. */
 protectStructure(password?: string): void { this.#setStructure(password); }
 /** Removes that protection. With `enforceProtection` this needs the password. */
 unprotectStructure(password?: string): void { this.#setStructure(null, password); }
 #setStructure(wanted: string | null | undefined, password?: string): void {
  this.#exclusive(() => {
   const { globals } = parseXlsStream(workbookStream(this.getBytes()).bytes);
   if (this.#model.structureLocked) this.#checkPassword(structureHash(globals), password);
   this.#edit({}, false, editor => protectStructure(editor.stream.globals, wanted), next => next.structureLocked === (wanted !== null), undefined, false);
  });
 }
 #checkPassword(hash: string | undefined, password: string | undefined): void {
  if (!this.enforceProtection || !hash) return;
  let given: string | undefined;
  try { given = password === undefined ? undefined : protectionHash(password); }
  catch (error) { if (!(error instanceof XlsRefusal)) throw error; }
  if (given !== hash) throw new UnsupportedOle2EditError('wrong-password');
 }
 #alone<T>(run: () => T): T {
  this.#checkWritable();
  this.#settingCellValue = true;
  try { return run(); } finally { this.#settingCellValue = false; }
 }
 /** One edit, and the calculation after it when that is automatic. Both happen or neither. */
 #exclusive<T>(run: () => T): T {
  if (!this.#automatic) return this.#alone(run);
  const bytes = this.getBytes(), model = this.#model, nodes = this.#sheetNodes, needed = this.#needsRecalculation;
  this.#changed = false;
  const result = this.#alone(run);
  if (!this.#changed) return result;
  try { this.#lastCalculation = this.recalculate(this.#automatic); } catch (error) {
   this.commitBytes(bytes);
   this.#model = model; this.#sheetNodes = nodes; this.#needsRecalculation = needed;
   throw error;
  }
  return result;
 }
 /** @internal */
 setCells(sheetIndex: number, cells: readonly XlsCellInput[]): void {
  this.#exclusive(() => {
   const list = Array.from(cells, ({ row, col, xf, value, formula }) => ({ row, col, xf, value: value === undefined ? undefined : structuredClone(value), formula }));
   if (!list.length) return;
   const targets = new Map(list.map(item => [item.row * 256 + item.col, item]));
   const sheet = this.#model.sheets[sheetIndex];
   const headers = sheet?.lists ? list.filter(({ row, col, value }) => typeof value === 'string' && headerAt(sheet, row, col)) : [];
   this.#edit({ cells: (s, r, c) => s === sheetIndex && targets.has(r * 256 + c), ...(headers.length ? { parts: { sheet: sheetIndex, keys: ['lists'] } } : {}) }, true, editor => {
    // The columns of a list are named by its header cells.
    for (const { row, col, value } of headers) new ListEditor(editor, this.#model, sheetIndex).headerWritten(row, col, value as string);
    for (const { row, col, xf, value, formula } of list) {
     if (formula === undefined && value === undefined) throw new XlsRefusal('invalid-edit');
     const content: XlsCellContent = formula === undefined ? { value: value! } : { formula, value };
     editor.setCell(sheetIndex, row, col, content, xf);
    }
   }, next => {
    const found = new Map(next.sheets[sheetIndex]!.cells.map(c => [c.row * 256 + c.col, c]));
    return [...targets].every(([key, item]) => {
     const cell = found.get(key);
     if (!cell || (item.xf !== undefined && cell.xf !== item.xf)) return false;
     if (item.formula === undefined) return cell.formula === undefined && sameValue(cell.value, item.value!);
     return cell.formula !== undefined;
    });
   });
  });
 }
 /** @internal */
 setArrayFormula(sheetIndex: number, range: XlsRange, formula: string, values?: readonly (readonly XlsCellValue[])[]): void {
  this.#exclusive(() => {
   const area = { ...range }, results = structuredClone(values);
   this.#edit({ cells: inside(sheetIndex, area) }, true, editor => editor.setArrayFormula(sheetIndex, area, formula, results),
    next => next.sheets[sheetIndex]!.cells.some(c => c.row === area.firstRow && c.col === area.firstCol && c.arrayRange !== undefined && c.formula !== undefined));
  });
 }
 /** @internal */
 clearRange(sheetIndex: number, range: XlsRange): void {
  this.#exclusive(() => { const area = { ...range }; this.#edit({ cells: inside(sheetIndex, area) }, true, editor => editor.clear(sheetIndex, area)); });
 }
 /** @internal */
 removeCell(sheetIndex: number, row: number, col: number): void {
  this.#exclusive(() => this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col }, true, editor => editor.removeCell(sheetIndex, row, col),
   next => !next.sheets[sheetIndex]!.cells.some(c => c.row === row && c.col === col)));
 }
 /** @internal */
 setCellRichText(sheetIndex: number, row: number, col: number, runs: readonly XlsRichTextRun[]): void {
  this.#exclusive(() => {
   const parts = structuredClone(runs) as XlsRichTextRun[];
   this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col }, true, editor => editor.setCell(sheetIndex, row, col, { richText: parts }),
    next => next.sheets[sheetIndex]!.cells.some(c => c.row === row && c.col === col && c.value === parts.map(part => part.text).join('')));
  });
 }
 /** @internal */
 setCellPhonetic(sheetIndex: number, row: number, col: number, input: (Partial<XlsPhoneticInput> & { visible?: boolean }) | null): void {
  this.#exclusive(() => {
   const { visible, ...guides } = structuredClone(input) ?? {};
   const { value, phonetic, xf } = this.cellModel(sheetIndex, row, col);
   if (typeof value !== 'string') throw new UnsupportedOle2EditError('phonetic-needs-text');
   const runs = guides.runs ?? phonetic?.runs;
   if (input && !runs) throw new UnsupportedOle2EditError('invalid-phonetic');
   this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col, parts: { sheet: sheetIndex, keys: ['phoneticRanges'] } }, false, editor => {
    editor.setPhonetic(sheetIndex, row, col, input && { ...guides, runs: structuredClone(runs) as XlsPhoneticRun[] }, value);
    if (visible !== undefined || !input) showPhonetic(editor, sheetIndex, row, col, visible === true, editor.styles.baseFont(editor.cellFormat(sheetIndex, row, col)));
   }, next => holds(next, sheetIndex, row, col, value, xf));
  });
 }
 /** @internal */
 setCellStyle(sheetIndex: number, row: number, col: number, patch: XlsStylePatch): void {
  this.#exclusive(() => {
   const copy = structuredClone(patch);
   this.#restyle(sheetIndex, row, col, editor => editor.setStyle(sheetIndex, row, col, copy));
  });
 }
 /** @internal */
 setCellFormat(sheetIndex: number, row: number, col: number, xf: number): void {
  this.#exclusive(() => this.#restyle(sheetIndex, row, col, editor => editor.setFormat(sheetIndex, row, col, xf)));
 }
 #restyle(sheetIndex: number, row: number, col: number, apply: (editor: XlsWorkbookEditor) => void): void {
  const before = this.#model.sheets[sheetIndex]?.cells.find(c => c.row === row && c.col === col);
  this.#edit({ cells: (s, r, c) => s === sheetIndex && r === row && c === col }, false, apply, next => {
   const cell = next.sheets[sheetIndex]!.cells.find(c => c.row === row && c.col === col);
   return cell !== undefined && sameValue(cell.value, before?.value ?? null) && cell.formula === before?.formula;
  });
 }
 /** @internal */
 mergeCells(sheetIndex: number, range: XlsRange, discard: boolean): void {
  this.#exclusive(() => {
   const area = { ...range };
   // As in Excel, a list has no merged cells.
   if (this.#model.sheets[sheetIndex]?.lists?.some(({ range: { firstRow, lastRow, firstCol, lastCol } }) => firstRow <= area.lastRow && lastRow >= area.firstRow && firstCol <= area.lastCol && lastCol >= area.firstCol)) throw new UnsupportedOle2EditError('list-overlap');
   this.#edit({ cells: inside(sheetIndex, area), parts: { sheet: sheetIndex, keys: ['merges'] } }, discard, editor => mergeCells(editor, sheetIndex, area, discard));
  });
 }
 /** @internal */
 unmergeCells(sheetIndex: number, row: number, col: number): void {
  this.#exclusive(() => this.#edit({ parts: { sheet: sheetIndex, keys: ['merges'] } }, false, editor => unmergeCells(editor, sheetIndex, { row, col })));
 }
 /** @internal */
 setRow(sheetIndex: number, row: number, patch: XlsRowPatch): void {
  this.#exclusive(() => { const copy = { ...patch }; this.#edit({ parts: { sheet: sheetIndex, keys: ['rows'] } }, false, editor => setRow(editor, sheetIndex, row, copy)); });
 }
 /** @internal */
 measureRows(sheetIndex: number, options: XlsRowFitOptions): XlsFittedRow[] {
  const sheet = this.#model.sheets[sheetIndex];
  if (sheet?.kind !== 'worksheet') throw new UnsupportedOle2EditError('sheet-not-supported');
  return fitRows(this.#model, sheet, options);
 }
 /** @internal */
 fitRows(sheetIndex: number, options: XlsRowFitOptions): XlsFittedRow[] {
  const rows = this.measureRows(sheetIndex, options);
  this.#exclusive(() => this.#edit({ parts: { sheet: sheetIndex, keys: ['rows'] } }, false, editor => storeFittedRows(editor, sheetIndex, rows)));
  return rows;
 }
 /** @internal */
 setColumns(sheetIndex: number, firstCol: number, lastCol: number, patch: XlsColumnPatch): void {
  this.#exclusive(() => { const copy = { ...patch }; this.#edit({ parts: { sheet: sheetIndex, keys: ['columns'] } }, false, editor => setColumns(editor, sheetIndex, firstCol, lastCol, copy)); });
 }
 /** @internal */
 editRules(sheetIndex: number, part: 'hyperlinks' | 'comments' | 'dataValidations' | 'conditionalFormats' | 'pictures' | 'charts' | 'shapes' | 'controls' | 'oleObjects', apply: (editor: XlsWorkbookEditor) => void, check: (sheet: XlsSheet) => boolean = () => true, written?: ReadonlySet<string>): void {
  this.#exclusive(() => {
   this.#edit({ parts: { sheet: sheetIndex, keys: (OBJECTS as readonly string[]).includes(part) ? OBJECTS : [part, 'unsupported'] }, cells: written && ((s, r, c) => written.has(`${s},${r},${c}`)), names: 'added' }, false, apply, next => check(next.sheets[sheetIndex]!));
   if (written?.size) this.#needsRecalculation = this.#changed = true;
  });
 }
 /** @internal */
 renameSheet(sheetIndex: number, name: string): void {
  this.#exclusive(() => this.#edit({ parts: { sheet: sheetIndex, keys: ['name'] }, formulas: true }, false, editor => renameSheet(editor, sheetIndex, name), next => next.sheets[sheetIndex]!.name === name));
 }
 /** @internal */
 setSheetState(sheetIndex: number, state: XlsSheetState): void {
  this.#exclusive(() => this.#edit({ parts: { sheet: sheetIndex, keys: ['state'] }, activeSheet: true, views: true }, false, editor => setSheetState(editor, sheetIndex, state), next => next.sheets[sheetIndex]!.state === state));
 }
 /** Adds an empty worksheet, at the end unless `index` is given. */
 addSheet(name: string, index?: number): XlsSheetNode {
  const at = index ?? this.#model.sheets.length;
  return this.#insertSheet(name, at, editor => addSheet(editor, name, at), sheet => sheet.cells.length === 0);
 }
 /** Adds a sheet that is a chart, at the end unless `index` is given. */
 addChartSheet(name: string, chart: XlsChartInput, index?: number): XlsSheetNode {
  const at = index ?? this.#model.sheets.length;
  return this.#insertSheet(name, at, chartSheetWriter(this, name, at, chart), sheet => sheet.charts[0]?.series.length === chart.series.length);
 }
 /** Reads the cells of every chart again. Charts keep the values they were made with until then, or until Excel opens the file. */
 refreshCharts(): void { refreshCharts(this); }
 #insertSheet(name: string, at: number, apply: (editor: XlsWorkbookEditor) => void, check: (sheet: XlsSheet) => boolean): XlsSheetNode {
  const count = this.#model.sheets.length;
  let node: XlsSheetNode | undefined;
  this.#exclusive(() => {
   const order = this.#model.sheets.map((_, i) => i >= at ? i + 1 : i);
   this.#edit({ order, activeSheet: true, views: true }, false, editor => { apply(editor); addSheetModule(editor, at); },
    next => next.sheets.length === count + 1 && next.sheets[at]!.name === name && check(next.sheets[at]!));
   const nodes = [...this.#sheetNodes];
   nodes.splice(at, 0, node = new XlsSheetNode(this, at));
   this.#sheetNodes = Object.freeze(nodes);
  });
  return node!;
 }
 /**
  * Copies a sheet inside the workbook, by default next to the original as `Name (2)`. References of the
  * copy to its own sheet, and the names that lead there, point at the copy.
  */
 copySheet(index: number, name?: string, at: number = index + 1): XlsSheetNode {
  const count = this.#model.sheets.length, source = this.#model.sheets[index];
  if (!source) throw new UnsupportedOle2EditError('sheet-not-found');
  const label = name ?? copyName(source.name, this.#model.sheets.map(sheet => sheet.name));
  let node: XlsSheetNode | undefined;
  this.#exclusive(() => {
   const order = this.#model.sheets.map((_, i) => i >= at ? i + 1 : i);
   let pivots: PivotEditor | undefined;
   this.#edit({ order, names: 'added', activeSheet: true, views: true }, true, editor => {
    copySheet(editor, index, label, at);
    if (!source.pivotTables?.some(table => table.cube)) return;
    pivots = new PivotEditor(editor, this.#model, stream => readCompoundFileStream(this.getBytes(), ['_SX_DB_CUR', stream]), new Date());
    pivots.separate(at);
   }, next => next.sheets.length === count + 1 && next.sheets[at]!.name === label && sameSheet(source, next.sheets[at]!),
   bytes => pivots ? storeStreams(bytes, '_SX_DB_CUR', pivots.changes.streams) : bytes);
   const nodes = [...this.#sheetNodes];
   nodes.splice(at, 0, node = new XlsSheetNode(this, at));
   this.#sheetNodes = Object.freeze(nodes);
  });
  return node!;
 }
 /** Moves a tab. Formulas and names keep referring to the same sheets. */
 moveSheet(from: number, to: number): void {
  this.#exclusive(() => {
   const tabs = this.#model.sheets.map((_, i) => i);
   tabs.splice(to, 0, ...tabs.splice(from, 1));
   this.#edit({ order: this.#model.sheets.map((_, i) => tabs.indexOf(i)), activeSheet: true, views: true }, false, editor => moveSheet(editor, from, to));
   this.#sheetNodes = Object.freeze(tabs.map(i => this.#sheetNodes[i]!));
  });
 }
 /** Deletes a tab. At least one visible sheet must remain. */
 removeSheet(index: number): void {
  this.#exclusive(() => {
   const order = this.#model.sheets.map((_, i) => i === index ? undefined : i > index ? i - 1 : i);
   let pivots: PivotEditor | undefined;
   this.#edit({ order, formulas: 'references', activeSheet: true, views: true }, true, editor => {
    pivots = new PivotEditor(editor, this.#model, () => undefined, new Date());
    if (this.#model.sheets[index]?.pivotTables?.length) pivots.leave(index);
    removeSheet(editor, index);
   }, next => next.sheets.length === order.length - 1, bytes => storeStreams(bytes, '_SX_DB_CUR', pivots!.changes.streams));
   this.#sheetNodes = Object.freeze(this.#sheetNodes.filter((_, i) => i !== index));
  });
 }
 /** Creates or redefines a defined name. `sheet` (tab index) makes it local to one sheet. */
 defineName(name: string, formula: string, options: { sheet?: number; hidden?: boolean } = {}): void {
  this.#exclusive(() => {
   const { sheet, hidden } = options;
   this.#edit({ names: true }, true, editor => { editor.references.define(name, formula, { sheet, hidden }); editor.recalculate(); },
    next => next.names.some(item => item.name.toLowerCase() === name.toLowerCase() && item.localSheet === sheet && item.formula !== undefined));
  });
 }
 /**
  * Sets the values that the file keeps of a sheet in another workbook. `path` is a path or URL, or the name
  * of a book in `workbook.externalBooks`; both are added when unknown. The sheet's earlier values are dropped.
  */
 setExternalCells(path: string, sheet: string, cells: readonly XlsExternalCell[]): void {
  this.#exclusive(() => { const copy = cells.map(cell => ({ ...cell })); this.#edit({ externalCells: true }, true, editor => setExternalCells(editor.stream.globals, path, sheet, copy)); });
 }
 /**
  * Adds a name of another workbook, so that formulas can use it as `[Book.xls]Sheet1!Name`, or as `Book.xls!Name`
  * for a name of the whole workbook. `refersTo` is its range, such as `Sheet1!$A$1:$B$9`; give `sheet` when the
  * name belongs to that sheet only. Its values come from `setExternalCells`.
  */
 setExternalName(path: string, name: string, refersTo: string, options: { sheet?: string } = {}): void {
  this.#exclusive(() => {
   const target = externalRange(name, refersTo);
   const { sheet } = options;
   this.#edit({ externalCells: true }, true, editor => setExternalName(editor.stream.globals, path, { name, sheet, refersTo: target }));
  });
 }
 /** Removes a defined name that no formula uses. */
 removeName(name: string, options: { sheet?: number } = {}): void {
  this.#exclusive(() => { const { sheet } = options; this.#edit({ names: true }, false, editor => editor.references.remove(name, sheet)); });
 }
 /** Turns the calculation of circular references on or off, for Excel and `recalculate`. The settings are in `workbook.calculation`. */
 setIteration(settings: XlsIterationInput): void {
  this.#exclusive(() => { const copy = { ...settings }; this.#edit({ calculation: true }, true, editor => { setIteration(editor.stream, copy); editor.recalculate(); }); });
 }
 /**
  * Calculates every formula and stores the results. Formulas it cannot calculate, and those that
  * depend on them, keep their stored result and are listed; `recalculationRequired` then stays true.
  */
 recalculate(options: XlsCalculationOptions = {}): XlsCalculationResult {
  let result: XlsCalculationResult | undefined;
  this.#alone(() => {
   const touched = this.#model.sheets.map(() => new Set<number>()), before = this.#model;
   this.#edit({ cells: (s, r, c) => touched[s]!.has(r * 256 + c), externalCells: options.externalWorkbook !== undefined }, true,
    editor => { result = calculateWorkbook(editor, before, { ...options }, (s, r, c) => { touched[s]!.add(r * 256 + c); }, stream => readCompoundFileStream(this.getBytes(), ['_SX_DB_CUR', stream]), text => readXlsWorkbook(this.getBytes(), { [FORMULA_TEXT]: text } as XlsReadOptions)); },
    next => next.sheets.every((sheet, i) => {
     const old = new Map(before.sheets[i]!.cells.map(c => [c.row * 256 + c.col, c]));
     return sheet.cells.every(c => { const o = old.get(c.row * 256 + c.col); return o !== undefined && o.xf === c.xf && o.formula === c.formula && o.formulaUndecoded === c.formulaUndecoded; });
    }), undefined, false);
   this.#needsRecalculation = result!.uncalculated.length > 0;
  });
  return result!;
 }
 /**
  * Calculates now and after every later edit that can change a result, as Excel does with automatic
  * calculation. The options are used each time; `false` turns it off. When a calculation fails, for
  * example in a `resolver`, its edit is undone as well. Each edit then takes the time of a whole
  * calculation, so write many cells with one `setCells`. Values in charts change with `refreshCharts()`.
  */
 calculateAutomatically(options: XlsCalculationOptions | false = {}): XlsCalculationResult | undefined {
  if (options === false) return this.#automatic = this.#lastCalculation = undefined;
  const kept = { ...options };
  this.#lastCalculation = this.recalculate(kept);
  this.#automatic = kept;
  return this.#lastCalculation;
 }
 /** Result of the latest automatic calculation: which formulas it could not calculate. */
 get lastCalculation(): XlsCalculationResult | undefined { return this.#lastCalculation; }
 /** Marks the saved file so that Excel recalculates every formula when it opens it. */
 requestRecalculation(): void {
  this.#alone(() => this.#edit({}, true, editor => editor.recalculate()));
 }
}

function inside(sheetIndex: number, area: XlsRange): (sheet: number, row: number, col: number) => boolean {
 return (sheet, row, col) => sheet === sheetIndex && row >= area.firstRow && row <= area.lastRow && col >= area.firstCol && col <= area.lastCol;
}

/** Whether a cell now holds a plain value with a format. */
function holds(workbook: XlsWorkbook, sheetIndex: number, row: number, col: number, value: XlsCellValue, xf: number): boolean {
 const cells = workbook.sheets[sheetIndex]!.cells.filter(c => c.row === row && c.col === col);
 return cells.length === 1 && cells[0]!.xf === xf && cells[0]!.formula === undefined && !cells[0]!.formulaUndecoded && sameValue(cells[0]!.value, value);
}
