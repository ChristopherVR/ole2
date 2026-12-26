/**
 * References to parts of a list, such as `Table1[Price]`. BIFF8 has no token for them:
 * Excel stores the cells they stand for when it saves a `.xls` file, always with the
 * name of the sheet, and so does this package. They do not follow the list afterwards.
 *
 * @module legacy-excel-structured-refs
 */
import { XlsFormulaError, type CellPoint, type FormulaNode, type ListItem } from './legacy-excel-formula-parse.js';
import { readList, type ListData } from './legacy-excel-list-codec.js';
import { isListRecord, joinList } from './legacy-excel-list-record.js';
import type { XlsStreamModel } from './legacy-excel-stream-model.js';

export interface ListOnSheet {
	tab: number;
	list: ListData;
}

/** The lists of all sheets that can be read. */
export function listsOf(stream: XlsStreamModel): ListOnSheet[] {
	const out: ListOnSheet[] = [];
	let tab = 0;
	for (const bound of stream.globals) {
		if (bound.op !== 0x0085) continue;
		const records = stream.bounds.get(bound)?.records ?? [];
		records.forEach(({ op }, index) => {
			const list = isListRecord(op) ? readList(joinList(records, index)) : undefined;
			if (list) out.push({ tab, list });
		});
		tab++;
	}
	return out;
}

const fold = (text: string): string => text.toLowerCase();

/** The cells a reference stands for; `at` is the cell of the formula. */
export function resolveListReference(
	node: FormulaNode & { type: 'list' },
	lists: readonly ListOnSheet[],
	at: { tab: number; row: number; col: number } | undefined,
	sheets: readonly string[],
): FormulaNode & { type: 'ref' | 'refError' } {
	const { ws, list: name, items } = node;
	const found = lists.find(({ tab, list: { name: own, range } }) =>
		name !== undefined
			? fold(own) === fold(name)
			: at?.tab === tab && at.row >= range.firstRow && at.row <= range.lastRow && at.col >= range.firstCol && at.col <= range.lastCol,
	);
	if (!found) throw new XlsFormulaError('formula-unknown-name', name ?? 'structured reference outside a list');
	const { list, tab } = found;
	const { range, fields } = list;
	const column = (text: string): number => {
		const index = fields.findIndex(({ caption }) => fold(caption) === fold(text));
		if (index < 0) throw new XlsFormulaError('formula-unknown-name', `${list.name}[${text}]`);
		return range.firstCol + index;
	};
	const ends = node.from === undefined ? [range.firstCol, range.lastCol] : [column(node.from), column(node.to ?? node.from)];
	const span = rowsOf(list, items, at);
	if (!span) return { ws, type: 'refError' };
	const point = (row: number, col: number): CellPoint => ({ row, col, rowRel: items.includes('row'), colRel: false });
	const first = point(span.first, Math.min(...ends));
	const last = point(span.last, Math.max(...ends));
	const sheet = sheets[tab]!;
	return {
		ws,
		type: 'ref',
		first,
		...(first.row === last.row && first.col === last.col ? {} : { last }),
		sheets: { first: sheet, last: sheet },
	};
}

/** Rows of the chosen parts; undefined when the list has none of them. */
function rowsOf(list: ListData, items: readonly ListItem[], at: { row: number } | undefined): { first: number; last: number } | undefined {
	const { firstRow, lastRow } = list.range;
	const start = firstRow + (list.header ? 1 : 0);
	const end = lastRow - (list.total ? 1 : 0);
	const key = [...new Set(items)].sort().join();
	switch (key) {
		case '':
		case 'data':
			return end < start ? undefined : { first: start, last: end };
		case 'all':
			return { first: firstRow, last: lastRow };
		case 'headers':
			return list.header ? { first: firstRow, last: firstRow } : undefined;
		case 'totals':
			return list.total ? { first: lastRow, last: lastRow } : undefined;
		case 'data,headers':
			return { first: firstRow, last: end };
		case 'data,totals':
			return { first: start, last: lastRow };
		case 'row':
			return at && at.row >= start && at.row <= end ? { first: at.row, last: at.row } : undefined;
		default:
			throw new XlsFormulaError('invalid-formula', 'structured reference');
	}
}
