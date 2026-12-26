/**
 * References of the formula calculator to other workbooks. Values come from
 * the cache in the file, which can first be refreshed from workbooks that the
 * caller supplies, as Excel does when it updates links. Nothing is opened here.
 *
 * @module legacy-excel-calc-links
 */
import type { CalcUnit, CalcWorkbook } from './legacy-excel-calc-engine.js';
import type { CalcNode, Corner } from './legacy-excel-calc-tokens.js';
import { E, errorOf, LinkedMatrix, XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { externalBooks, setExternalCells, setExternalName } from './legacy-excel-external-books.js';
import { XlsFormulaError } from './legacy-excel-formula-parse.js';
import { externalRange } from './legacy-excel-reference-tables.js';
import { refuse, XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCellValue, XlsExternalCell, XlsExternalName, XlsRange } from './legacy-excel-workbook-types.js';

/**
 * A workbook that formulas or pivot tables refer to. `parseXls(bytes).workbook` is one; the
 * cells of other formats can be given in the same form.
 */
export interface XlsLinkedWorkbook {
	readonly sheets: readonly {
		readonly name: string;
		readonly cells: readonly {
			readonly row: number;
			readonly col: number;
			readonly value: XlsCellValue;
			/** A position in `xfs`. */
			readonly xf?: number;
			/** For `FORMULATEXT` and `ISFORMULA`. */
			readonly formula?: string;
			readonly arrayRange?: XlsRange;
		}[];
		/** What `CELL` tells of formats and columns; see `XlsSheet`. */
		readonly rows?: readonly { readonly row: number; readonly xf?: number }[];
		readonly columns?: readonly { readonly firstCol: number; readonly lastCol: number; readonly width: number; readonly hidden?: boolean; readonly customWidth?: boolean; readonly xf?: number }[];
		readonly defaultColWidth?: number;
	}[];
	/** Defined names. Only those that stand for one range have values for other workbooks. */
	readonly names?: readonly { readonly name: string; readonly localSheet?: number; readonly formula?: string }[];
	/** Number formats, which tell a pivot table that a number is a date. */
	readonly xfs?: readonly { readonly numFmt: string; readonly locked?: boolean; readonly alignment?: { readonly horizontal?: string } }[];
	readonly date1904?: boolean;
}

/** Text of a linked cell that the file keeps; Excel cuts the rest. */
const MAX_TEXT = 255;
/** Cells looked at when a link is updated. */
const MAX_VISITS = 50_000_000;

const fold = (text: string): string => text.toLowerCase();
const same = (a: XlsCellValue, b: XlsCellValue): boolean => JSON.stringify(a) === JSON.stringify(b);

type Rows = Map<number, Map<number, XlsCellValue>>;

/** Values of the supplied workbooks by book index and sheet index; `missing` for sheets they do not have. */
export type LinkValues = Map<string, Rows | 'missing'>;

function rowsOf(cells: Iterable<{ readonly row: number; readonly col: number; readonly value: XlsCellValue }>): Rows {
	const rows: Rows = new Map();
	for (const { row, col, value } of cells) {
		if (value === null) continue;
		const list = rows.get(row);
		if (list) list.set(col, value);
		else rows.set(row, new Map([[col, value]]));
	}
	return rows;
}

const at = (corner: Corner, row: number, col: number): { row: number; col: number } => ({
	row: corner.offset && corner.rowRel ? (corner.row + row) & 0xffff : corner.row,
	col: corner.offset && corner.colRel ? (corner.col + col) & 0xff : corner.col,
});

/** Ranges of other workbooks that formulas name, whether or not this calculation reads them. */
function usedAreas(editor: XlsWorkbookEditor, units: Iterable<CalcUnit>, names: CalcWorkbook['names']): Map<string, Map<string, XlsRange>> {
	const xtis = editor.references.xtis();
	const self = editor.references.selfXtis();
	const out = new Map<string, Map<string, XlsRange>>();
	const walk = (root: () => CalcNode, row: number, col: number): void => {
		let nodes: CalcNode[];
		try {
			nodes = [root()];
		} catch (error) {
			// Such a formula is not calculated either.
			if (error instanceof XlsUncalculated) return;
			throw error;
		}
		for (let node = nodes.pop(); node; node = nodes.pop()) {
			if (node.type === 'call') nodes.push(...node.args);
			else if (node.type === 'binary') nodes.push(node.left, node.right);
			else if (node.type === 'unary') nodes.push(node.arg);
			else if (node.type === 'group') nodes.push(node.inner);
			if (node.type !== 'ref' || node.ixti === undefined || self.has(node.ixti)) continue;
			const target = xtis[node.ixti];
			if (!target || target.first !== target.last) continue;
			const [a, b] = [at(node.first, row, col), at(node.last, row, col)];
			const range = ordered(a.row, b.row, a.col, b.col);
			const key = `${target.book}:${target.first}`;
			const list = out.get(key) ?? new Map<string, XlsRange>();
			list.set(Object.values(range).join(), range);
			out.set(key, list);
		}
	};
	for (const unit of units) walk(unit.tree, unit.row, unit.col);
	for (const { tree } of names) walk(tree, 0, 0);
	return out;
}

const ordered = (r1: number, r2: number, c1: number, c2: number): XlsRange => ({
	firstRow: Math.min(r1, r2),
	lastRow: Math.max(r1, r2),
	firstCol: Math.min(c1, c2),
	lastCol: Math.max(c1, c2),
});

/** Positions between two bounds, by the shorter way. */
function* within<T>(list: ReadonlyMap<number, T>, first: number, last: number): Generator<[number, T]> {
	if (last - first < list.size)
		for (let key = first; key <= last; key++) {
			const value = list.get(key);
			if (value !== undefined) yield [key, value];
		}
	else for (const item of list) if (item[0] >= first && item[0] <= last) yield item;
}

/** The range that a name of a supplied workbook stands for. */
function nameTarget(source: XlsLinkedWorkbook, item: XlsExternalName): XlsExternalName['refersTo'] {
	const owner = item.sheet === undefined ? undefined : source.sheets.findIndex(({ name }) => fold(name) === fold(item.sheet!));
	const found = source.names?.find(({ name, localSheet }) => fold(name) === fold(item.name) && localSheet === owner);
	if (!found?.formula) return undefined;
	try {
		return externalRange(item.name, found.formula);
	} catch (error) {
		if (error instanceof XlsRefusal || error instanceof XlsFormulaError) return undefined;
		throw error;
	}
}

/** Updates what the file keeps of the workbooks that `supply` knows. */
export function updateLinks(
	editor: XlsWorkbookEditor,
	units: Iterable<CalcUnit>,
	names: CalcWorkbook['names'],
	supply: (path: string) => XlsLinkedWorkbook | undefined,
): LinkValues {
	const { globals } = editor.stream;
	const out: LinkValues = new Map();
	const sources = new Map<number, XlsLinkedWorkbook>();
	for (const { index, book } of externalBooks(globals)) {
		const source = supply(book.path);
		if (source === undefined) continue;
		if (!Array.isArray(source?.sheets)) refuse('invalid-calculation-options');
		sources.set(index, source);
	}
	if (!sources.size) return out;
	const used = usedAreas(editor, units, names);
	for (const entry of externalBooks(globals)) {
		const source = sources.get(entry.index);
		for (const item of (source && entry.book.names) ?? []) {
			const refersTo = nameTarget(source!, item);
			if (refersTo && !(item.refersTo && JSON.stringify(item.refersTo) === JSON.stringify(refersTo)))
				setExternalName(globals, entry.book.path, { ...item, refersTo });
		}
	}
	let left = MAX_VISITS;
	for (const { index, book } of externalBooks(globals)) {
		const source = sources.get(index);
		if (!source) continue;
		book.sheets.forEach(({ name, cells }, sheet) => {
			const key = `${index}:${sheet}`;
			const found = source.sheets.find((item) => fold(item.name) === fold(name));
			const ranges = [...(used.get(key)?.values() ?? [])];
			for (const { refersTo } of book.names ?? []) if (refersTo?.sheet === name) ranges.push(refersTo.range);
			if (!found) {
				if (ranges.length) out.set(key, 'missing');
				return;
			}
			const rows = rowsOf(found.cells);
			out.set(key, rows);
			// Objects and charts can use cached cells too, so those stay in the cache.
			const next = new Map<number, XlsExternalCell>();
			const add = (row: number, col: number, value: XlsCellValue | undefined): void => {
				if (left-- <= 0) refuse('external-cell-limit');
				if (value !== undefined) next.set(row * 256 + col, { row, col, value: typeof value === 'string' ? value.slice(0, MAX_TEXT) : value });
			};
			for (const { row, col } of cells ?? []) add(row, col, rows.get(row)?.get(col));
			for (const { firstRow, lastRow, firstCol, lastCol } of ranges)
				for (const [row, list] of within(rows, firstRow, lastRow))
					for (const [col, value] of within(list, firstCol, lastCol)) add(row, col, value);
			const known = new Map((cells ?? []).map(({ row, col, value }) => [row * 256 + col, value]));
			if (cells && known.size === next.size && [...next].every(([at, { value }]) => known.has(at) && same(known.get(at)!, value))) return;
			if (cells || next.size) setExternalCells(globals, book.path, name, [...next.values()]);
		});
	}
	return out;
}

/** Links of the calculator: this workbook's sheets by `XTI`, and the values of others. */
export function calcLinks(
	editor: XlsWorkbookEditor,
	fresh: LinkValues = new Map(),
): Pick<CalcWorkbook, 'xti' | 'external' | 'externalName'> {
	const xtis = editor.references.xtis();
	const self = editor.references.selfXtis();
	const books = new Map(externalBooks(editor.stream.globals).map(({ index, book }) => [index, book]));
	const cached = new Map<string, Rows>();
	const read = (book: number, sheet: number, range: XlsRange): LinkedMatrix | undefined => {
		const key = `${book}:${sheet}`;
		let rows = fresh.get(key) ?? cached.get(key);
		if (rows === 'missing') return undefined;
		if (!rows) {
			const cells = books.get(book)?.sheets[sheet]?.cells;
			if (!cells) return undefined;
			cached.set(key, (rows = rowsOf(cells)));
		}
		const { firstRow, lastRow, firstCol, lastCol } = range;
		return LinkedMatrix.from(range, (row, col): Scalar => {
			const value = rows.get(row)?.get(col) ?? null;
			return typeof value === 'object' && value ? errorOf(value.error) : value;
		}, lastRow - firstRow + 1, lastCol - firstCol + 1, { book, sheet });
	};
	return {
		xti: (index) => {
			const item = xtis[index];
			if (!item || !self.has(index)) return undefined;
			if (item.first === 0xffff) return 'deleted';
			return { first: Math.min(item.first, item.last), last: Math.max(item.first, item.last) };
		},
		external: (index, area) => {
			const item = xtis[index];
			// Excel has no 3-D references into other workbooks.
			if (!item || item.first !== item.last) return undefined;
			return read(item.book, item.first, ordered(area.firstRow, area.lastRow, area.firstCol, area.lastCol));
		},
		externalName: (index, name) => {
			const at = xtis[index]?.book ?? -1;
			const book = books.get(at);
			const item = book?.names?.[name - 1];
			if (!item) return undefined;
			// The file keeps `#REF!` for a name that does not stand for a range.
			if (item.lost) throw E.REF;
			const { refersTo } = item;
			return refersTo && read(at, book.sheets.findIndex((sheet) => sheet.name === refersTo.sheet), refersTo.range);
		},
	};
}
