/**
 * Reference text of `INDIRECT` as a token tree.
 *
 * @module legacy-excel-calc-reference
 */
import type { CalcNode, Corner } from './legacy-excel-calc-tokens.js';
import { parseFormula, XlsFormulaError, type CellPoint, type FormulaNode } from './legacy-excel-formula-parse.js';
import type { XlsReferenceTables } from './legacy-excel-reference-tables.js';

interface Place {
	tab: number;
	row: number;
	col: number;
}

const fixed = (row: number, col: number): Corner => ({ row, col, rowRel: false, colRel: false, offset: false });
const corner = (point: CellPoint): Corner => fixed(point.row, point.col);

/** Undefined when the text is not a reference within this workbook. `tab` spans one sheet only. */
export function parseReferenceText(
	source: string,
	a1: boolean,
	place: Place,
	tables: XlsReferenceTables,
): CalcNode | undefined {
	const text = source.trim();
	if (!text || text.startsWith('=') || text.length > 1024) return undefined;
	if (!a1) return parseR1C1(text, place, tables);
	let node: FormulaNode;
	try {
		node = parseFormula(text);
	} catch (error) {
		if (error instanceof XlsFormulaError) return undefined;
		throw error;
	}
	if (node.type === 'ref') {
		if (node.sheets && (node.sheets.deleted || node.sheets.first !== node.sheets.last)) return undefined;
		const tab = node.sheets ? tables.tab(node.sheets.first) : place.tab;
		if (tab < 0) return undefined;
		const first = corner(node.first);
		return { type: 'ref', first, last: node.last ? corner(node.last) : first, cls: 'R', tab };
	}
	if (node.type !== 'name') return undefined;
	const scope = node.sheet === undefined ? place.tab : tables.tab(node.sheet);
	if (scope < 0) return undefined;
	const { name } = node;
	const matches = tables.names().filter((item) => !item.macro && item.name.toLowerCase() === name.toLowerCase());
	const found = matches.find((item) => item.sheet === scope) ?? matches.find((item) => item.sheet === undefined);
	return found && { type: 'name', index: found.index, cls: 'R' };
}

function parseR1C1(text: string, place: Place, tables: XlsReferenceTables): CalcNode | undefined {
	const match = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?([^!]+)$/.exec(text);
	if (!match) return undefined;
	const sheet = match[1]?.replace(/''/g, "'") ?? match[2];
	const tab = sheet === undefined ? place.tab : tables.tab(sheet);
	if (tab < 0) return undefined;
	const parts = match[3]!.split(':').map((part) => {
		const cell = /^(?:R(\[-?\d+\]|\d+)?)?(?:C(\[-?\d+\]|\d+)?)?$/i.exec(part);
		if (!part || !cell) return undefined;
		const at = (field: string | undefined, own: number): number =>
			field === undefined ? own : field.startsWith('[') ? own + Number(field.slice(1, -1)) : Number(field) - 1;
		const [hasRow, hasCol] = [/^r/i.test(part), /c/i.test(part)];
		const row = at(cell[1], place.row);
		const col = at(cell[2], place.col);
		if ((hasRow && (row < 0 || row > 65535)) || (hasCol && (col < 0 || col > 255))) return undefined;
		return hasRow && hasCol
			? { first: fixed(row, col), last: fixed(row, col) }
			: hasRow
				? { first: fixed(row, 0), last: fixed(row, 255) }
				: { first: fixed(0, col), last: fixed(65535, col) };
	});
	const [first, last = first] = parts;
	if (!first || !last || parts.length > 2) return undefined;
	return { type: 'ref', first: first.first, last: last.last, cls: 'R', tab };
}
