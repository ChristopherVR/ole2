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
	/** Formula texts may differ everywhere (renamed sheets), or only where they refer to a sheet. */
	formulas?: boolean | 'references';
	/** New position of each earlier sheet, undefined for a removed one. */
	order?: readonly (number | undefined)[];
	/** Names may differ, or only be added after the existing ones. */
	names?: boolean | 'added';
	/** Cached cells of other workbooks may differ. */
	externalCells?: boolean;
	/** Pivot tables may differ, and drop-downs of their page fields. */
	pivots?: boolean;
	/** Positions of conditional formats on a sheet that follow a pivot table. */
	formats?: (sheet: number) => ReadonlySet<number> | undefined;
	/** Calculation settings may differ. */
	calculation?: boolean;
	activeSheet?: boolean;
	/** Tab selection may differ on every sheet. */
	views?: boolean;
}

export const SHEET_PARTS: readonly SheetPart[] = [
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
	'pictures',
	'charts',
	'shapes',
	'controls',
	'oleObjects',
	'tabColor',
	'protection',
	'pivotTables',
	'queryTables',
	'queries',
	'lists',
	'autoFilter',
	'phoneticRanges',
	'unsupported',
];

/** Drawing objects that can show or change cells, and lists with formulas. */
const LINKED: readonly SheetPart[] = ['charts', 'shapes', 'controls', 'oleObjects', 'lists'];

/** `JSON.stringify` filter for them, whose references may name another sheet after an edit. */
const REFERENCES = ['formula', 'linkedCell', 'listRange'];
const withoutFormulas = (key: string, value: unknown): unknown =>
	REFERENCES.includes(key) ? undefined : value;
/** A copied object keeps its file in a storage of its own. */
const ofCopy = (key: string, value: unknown): unknown =>
	key === 'storage' ? undefined : withoutFormulas(key, value);

function sameCell(a: XlsCell, b: XlsCell, formulas: boolean | 'references'): boolean {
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
		(formulas === true ||
			a.formula === b.formula ||
			(formulas === 'references' && a.formula?.includes('!') === true)) &&
		a.formulaUndecoded === b.formulaUndecoded &&
		(a.arrayRange === b.arrayRange ||
			JSON.stringify(a.arrayRange) === JSON.stringify(b.arrayRange)) &&
		(a.richText === b.richText || JSON.stringify(a.richText) === JSON.stringify(b.richText)) &&
		(a.phonetic === b.phonetic || JSON.stringify(a.phonetic) === JSON.stringify(b.phonetic))
	);
}

const pivotCharts = ({ charts }: XlsSheet): Set<number> =>
	new Set(charts.flatMap(({ id, unsupported }) => (unsupported.includes('pivot chart') ? [id] : [])));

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
	const order = change.order ?? before.sheets.map((_, index) => index);
	const kept = new Set(order.filter((index) => index !== undefined));
	if (!change.order && before.sheets.length !== after.sheets.length) return 'sheets';
	if ([...kept].some((index) => !after.sheets[index])) return 'sheets';
	for (const key of ['fonts', 'xfs'] as const) {
		if (after[key].length < before[key].length) return key;
		if (JSON.stringify(after[key].slice(0, before[key].length)) !== JSON.stringify(before[key]))
			return key;
	}
	for (const [id, code] of before.numberFormats)
		if (after.numberFormats.get(id) !== code) return 'numberFormats';
	if (before.date1904 !== after.date1904) return 'date1904';
	if (!change.calculation && JSON.stringify(before.calculation) !== JSON.stringify(after.calculation)) return 'calculation';
	if (!change.activeSheet && order[before.activeSheet] !== after.activeSheet) return 'activeSheet';
	// Formulas can add books and sheets, but not change the known ones.
	for (const [index, book] of (before.externalBooks ?? []).entries()) {
		const next = after.externalBooks?.[index];
		const known = next && { path: next.path, sheets: next.sheets.slice(0, book.sheets.length), names: next.names };
		const cells = (key: string, value: unknown): unknown =>
			(key === 'cells' || key === 'names') && change.externalCells ? undefined : value;
		if (JSON.stringify(known, cells) !== JSON.stringify({ path: book.path, sheets: book.sheets, names: book.names }, cells)) return 'externalBooks';
	}
	if (change.names !== true) {
		// Hidden `_xlfn.` names are added when a formula uses a newer function.
		const visible = (book: XlsWorkbook, moved: boolean) =>
			book.names.flatMap((name) => {
				if (name.name.startsWith('_xlfn.')) return [];
				const { localSheet } = name;
				const sheet = localSheet === undefined || !moved ? localSheet : order[localSheet];
				if (localSheet !== undefined && sheet === undefined) return [];
				return [
					{ ...name, localSheet: sheet, formula: change.formulas ? undefined : name.formula },
				];
			});
		const earlier = visible(before, true);
		const later = visible(after, false);
		if (change.names === 'added') later.splice(earlier.length);
		if (JSON.stringify(earlier) !== JSON.stringify(later))
			return 'names';
	}
	for (let index = 0; index < before.sheets.length; index++) {
		const a = before.sheets[index]!;
		const target = order[index];
		if (target === undefined) continue;
		const b = after.sheets[target]!;
		const allowed = change.parts?.sheet === index ? change.parts.keys : [];
		for (const key of SHEET_PARTS) {
			if (allowed.includes(key) || (key === 'view' && change.views)) continue;
			// A renamed sheet changes the source text too.
			if (key === 'pivotTables' && (change.pivots || change.formulas === true)) continue;
			// Conditional formats of a table follow its cells; all others stay.
			if (key === 'conditionalFormats' && change.formats?.(index)) {
				const moved = change.formats(index)!;
				const rest = b.conditionalFormats.map((group) => JSON.stringify(group));
				let at = -1;
				const kept = a.conditionalFormats.every((group, i) => moved.has(i) || (at = rest.indexOf(JSON.stringify(group), at + 1)) >= 0);
				if (kept && rest.length <= a.conditionalFormats.length) continue;
			}
			// Page fields bring drop-downs, which are drawing objects.
			if (key === 'unsupported' && change.pivots) continue;
			// Labels of a table can stand in merged cells.
			if (key === 'merges' && change.pivots) {
				const others = (list: XlsSheet['merges']) => list.filter((range) => !change.cells?.(index, range.firstRow, range.firstCol));
				if (JSON.stringify(others(a.merges)) === JSON.stringify(others(b.merges))) continue;
			}
			// Writing a cell in an unused row adds that row's record.
			const known = new Set(key === 'rows' && change.cells ? a.rows.map((row) => row.row) : []);
			const rows = (list: XlsSheet['rows']) => [...list].sort((x, y) => x.row - y.row);
			const left = key === 'rows' ? rows(a.rows) : a[key];
			const right =
				key === 'rows'
					? rows(b.rows).filter((row) => !change.cells || known.has(row.row))
					: b[key];
			const text = LINKED.includes(key) && change.formulas ? withoutFormulas : undefined;
			// Pivot charts follow their table, and become plain charts without it.
			const pivot = change.pivots || change.order ? pivotCharts(a) : new Set<number>();
			if (pivot.size && key === 'charts' && b.charts.length === a.charts.length) {
				const others = (list: XlsSheet['charts']) => list.filter(({ id }) => !pivot.has(id));
				if (JSON.stringify(others(a.charts), text) === JSON.stringify(others(b.charts), text)) continue;
			}
			if (pivot.size && key === 'unsupported') {
				const others = (list: readonly string[]): string => list.filter((item) => item !== 'charts').join();
				if (others(a.unsupported) === others(b.unsupported)) continue;
			}
			if (JSON.stringify(left, text) !== JSON.stringify(right, text)) return `${key} of sheet ${index}`;
		}
		const left = untouched(a, index, change);
		const right = untouched(b, index, change);
		if (left.length !== right.length) return `cells of sheet ${index}`;
		for (let i = 0; i < left.length; i++)
			if (!sameCell(left[i]!, right[i]!, change.formulas ?? false))
				return `cell ${left[i]!.row},${left[i]!.col} of sheet ${index}`;
	}
	return undefined;
}

/** Whether a copied sheet holds what its source does; only formula texts may name other sheets. */
export function sameSheet(source: XlsSheet, copy: XlsSheet): boolean {
	// A copied list gets a name of its own.
	const own: readonly SheetPart[] = ['name', 'lists', 'view', 'dataValidations', 'conditionalFormats'];
	return (
		source.cells.length === copy.cells.length &&
		source.cells.every((cell, i) => sameCell(cell, copy.cells[i]!, true)) &&
		source.lists?.length === copy.lists?.length &&
		source.dataValidations.length === copy.dataValidations.length &&
		source.conditionalFormats.length === copy.conditionalFormats.length &&
		SHEET_PARTS.every(
			(key) =>
				own.includes(key) ||
				JSON.stringify(source[key], ofCopy) === JSON.stringify(copy[key], ofCopy),
		)
	);
}
