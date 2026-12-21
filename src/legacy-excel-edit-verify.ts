/**
 * Compares a workbook before and after an edit. Anything that differs outside
 * the declared change means the edit was not safe and must not be committed.
 *
 * @module legacy-excel-edit-verify
 */
import type { XlsCell, XlsSheet, XlsWorkbook } from './legacy-excel-workbook-types.js';

type SheetPart = Exclude<keyof XlsSheet, 'cells' | 'dimensions'>;

/** What an edit is allowed to change. */
export interface DeclaredChange {
	/** Cells of a sheet that may differ, appear or disappear. */
	cells?: (sheet: number, row: number, col: number) => boolean;
	/** Sheet properties that may differ on one sheet. */
	parts?: { sheet: number; keys: readonly SheetPart[] };
	/** Formula texts may differ everywhere (renamed sheets). */
	formulas?: boolean;
	names?: boolean;
	activeSheet?: boolean;
	/** Tab selection may differ on every sheet. */
	views?: boolean;
}

const PARTS: readonly SheetPart[] = [
	'name',
	'state',
	'kind',
	'merges',
	'columns',
	'rows',
	'defaultColWidth',
	'standardWidth',
	'defaultRowHeight',
	'view',
	'hyperlinks',
	'comments',
	'dataValidations',
	'conditionalFormats',
	'tabColor',
	'protection',
	'unsupported',
];

function sameCell(a: XlsCell, b: XlsCell, formulas: boolean): boolean {
	const value =
		Object.is(a.value, b.value) ||
		(typeof a.value === 'object' &&
			typeof b.value === 'object' &&
			a.value?.error === b.value?.error);
	return (
		value &&
		a.row === b.row &&
		a.col === b.col &&
		a.xf === b.xf &&
		(formulas || a.formula === b.formula) &&
		a.formulaUndecoded === b.formulaUndecoded &&
		(a.arrayRange === b.arrayRange ||
			JSON.stringify(a.arrayRange) === JSON.stringify(b.arrayRange)) &&
		(a.richText === b.richText || JSON.stringify(a.richText) === JSON.stringify(b.richText))
	);
}

/** Row-major copy of the cells an edit must not change. */
function untouched(sheet: XlsSheet, index: number, change: DeclaredChange): XlsCell[] {
	const kept = change.cells
		? sheet.cells.filter((cell) => !change.cells!(index, cell.row, cell.col))
		: [...sheet.cells];
	return kept.sort((a, b) => a.row - b.row || a.col - b.col);
}

/** The first difference outside the declared change, or undefined when there is none. */
export function unrelatedChange(
	before: XlsWorkbook,
	after: XlsWorkbook,
	change: DeclaredChange,
): string | undefined {
	if (before.sheets.length !== after.sheets.length) return 'sheets';
	for (const key of ['fonts', 'xfs'] as const) {
		if (after[key].length < before[key].length) return key;
		if (JSON.stringify(after[key].slice(0, before[key].length)) !== JSON.stringify(before[key]))
			return key;
	}
	for (const [id, code] of before.numberFormats)
		if (after.numberFormats.get(id) !== code) return 'numberFormats';
	if (before.date1904 !== after.date1904) return 'date1904';
	if (!change.activeSheet && before.activeSheet !== after.activeSheet) return 'activeSheet';
	if (!change.names) {
		// Hidden `_xlfn.` names are added when a formula uses a newer function.
		const visible = (book: XlsWorkbook) =>
			book.names
				.filter((name) => !name.name.startsWith('_xlfn.'))
				.map((name) => (change.formulas ? { ...name, formula: undefined } : name));
		if (JSON.stringify(visible(before)) !== JSON.stringify(visible(after))) return 'names';
	}
	for (let index = 0; index < before.sheets.length; index++) {
		const a = before.sheets[index]!;
		const b = after.sheets[index]!;
		const allowed = change.parts?.sheet === index ? change.parts.keys : [];
		for (const key of PARTS) {
			if (allowed.includes(key) || (key === 'view' && change.views)) continue;
			// Writing a cell in an unused row adds that row's record.
			const known = new Set(key === 'rows' && change.cells ? a.rows.map((row) => row.row) : []);
			const rows = (list: XlsSheet['rows']) => [...list].sort((x, y) => x.row - y.row);
			const left = key === 'rows' ? rows(a.rows) : a[key];
			const right =
				key === 'rows'
					? rows(b.rows).filter((row) => !change.cells || known.has(row.row))
					: b[key];
			if (JSON.stringify(left) !== JSON.stringify(right)) return `${key} of sheet ${index}`;
		}
		const left = untouched(a, index, change);
		const right = untouched(b, index, change);
		if (left.length !== right.length) return `cells of sheet ${index}`;
		for (let i = 0; i < left.length; i++)
			if (!sameCell(left[i]!, right[i]!, change.formulas === true))
				return `cell ${left[i]!.row},${left[i]!.col} of sheet ${index}`;
	}
	return undefined;
}
