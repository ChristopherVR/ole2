/**
 * Finds the cell of a pivot table that shows a result, for `GETPIVOTDATA`.
 *
 * @module legacy-excel-pivot-lookup
 */
import { XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { axisItems, readPivotCache, type PivotCacheData } from './legacy-excel-pivot-cache.js';
import { ALL_ITEMS, isBare, readPivotView, VALUES, viewRanges, type PivotLine, type PivotView } from './legacy-excel-pivot-view.js';
import type { PivotStreams } from './legacy-excel-pivots.js';
import { viewOf, XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

/** The cell with a result, or undefined when the table does not show it. */
export type PivotLookup = (
	tab: number,
	row: number,
	col: number,
	value: string,
	items: readonly (readonly [field: string, item: Scalar])[],
) => { row: number; col: number } | undefined;

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

export function pivotLookup(editor: XlsWorkbookEditor, streams: PivotStreams): PivotLookup {
	const views = new Map<number, PivotView[]>();
	const caches = new Map<number, PivotCacheData>();
	const supported = <T>(run: () => T): T => {
		try {
			return run();
		} catch (error) {
			throw error instanceof XlsRefusal ? new XlsUncalculated(error.reason) : error;
		}
	};
	const tables = (tab: number): PivotView[] => {
		let list = views.get(tab);
		if (!list) {
			const { records } = editor.sheet(tab);
			list = supported(() => viewRanges(records).map(({ start, end }) => readPivotView(records.slice(start, end))));
			views.set(tab, list);
		}
		return list;
	};
	const cacheOf = ({ cache: index }: PivotView): PivotCacheData => {
		let cache = caches.get(index);
		if (!cache) {
			const id = editor.stream.globals.filter(({ op, data }) => op === 0x00d5 && data.length >= 2)[index];
			const bytes = id && streams(viewOf(id.data).getUint16(0, true).toString(16).toUpperCase().padStart(4, '0'));
			if (!bytes) throw new XlsUncalculated('pivot-cache-not-supported');
			caches.set(index, (cache = supported(() => readPivotCache(bytes))));
		}
		return cache;
	};
	return (tab, row, col, wanted, items) => {
		const view = tables(tab).find((item) => {
			if (row >= item.row && row <= item.lastRow && col >= item.col && col <= item.lastCol) return true;
			// Page fields lie above the table, after an empty row.
			const top = item.row - 1 - item.pages.length;
			return item.pages.length > 0 && row >= top && row < item.row - 1 && col >= item.col && col <= item.col + 1;
		});
		if (!view) return undefined;
		const cache = cacheOf(view);
		const { fields, values } = view;
		let value = values.findIndex(({ name }) => same(name, wanted));
		if (value < 0) value = values.findIndex(({ field }) => same(cache.fields[field]!.name, wanted));
		if (value < 0) return undefined;
		const chosen = new Map<number, number>();
		for (const [name, item] of items) {
			const field = fields.findIndex((entry, i) => same(cache.fields[i]!.name, name) || (entry.caption !== undefined && same(entry.caption, name)));
			const at = fields[field]?.items?.findIndex((entry) => {
				const stored = entry.name ?? axisItems(cache.fields[field]!)![entry.cache]!;
				const plain = stored === null ? '(blank)' : typeof stored !== 'object' ? stored : 'date' in stored ? stored.date : stored.error;
				if (typeof plain === 'string') return typeof item === 'string' && same(plain, item);
				if (typeof item === 'string') {
					// Which text stands for a date depends on the computer.
					if (typeof stored === 'object' && !entry.name) throw new XlsUncalculated('pivot-date-as-text');
					return same(String(plain), item);
				}
				return plain === item;
			});
			if (at === undefined || at < 0 || chosen.has(field)) return undefined;
			chosen.set(field, at);
		}
		for (const { field, item } of view.pages) {
			if (chosen.has(field) && (item === ALL_ITEMS || chosen.get(field) !== item)) return undefined;
			chosen.delete(field);
		}
		// Every line shows the total of the items on its path.
		const line = (axis: readonly number[], lines: readonly PivotLine[]): number => {
			const count = axis.filter((field) => chosen.has(field)).length;
			return lines.findIndex((entry) => {
				const { type, path, value: own } = entry;
				if ((type > 1 && type !== 13) || isBare(view, axis, entry)) return false;
				if (axis.includes(VALUES) && own !== value) return false;
				return (
					path.length - (path.some((_, i) => axis[i] === VALUES) ? 1 : 0) === count &&
					path.every((item, i) => axis[i] === VALUES || chosen.get(axis[i]!) === item)
				);
			});
		};
		const [r, c] = [line(view.rows, view.rowLines), line(view.columns, view.columnLines)];
		return r < 0 || c < 0 ? undefined : { row: view.firstData + r, col: view.firstDataCol + c };
	};
}
