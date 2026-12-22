/**
 * Cell references of charts.
 *
 * @module chart-picture/references
 */

import { UnsupportedOle2EditError } from '../ole2-document-error.js';

export function refuse(reason: string): never {
	throw new UnsupportedOle2EditError(reason);
}

export interface SheetRange {
	sheet: string;
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}

export function columnName(col: number): string {
	return (col > 25 ? String.fromCharCode(64 + Math.floor(col / 26)) : '') + String.fromCharCode(65 + (col % 26));
}
export const cellName = (row: number, col: number): string => `$${columnName(col)}$${row + 1}`;
export const quoteSheet = (name: string): string => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`);

/** Ranges of a chart reference; undefined for names and other formulas. */
export function parseReference(formula: string): SheetRange[] | undefined {
	const text = formula.replace(/^=/, '').replace(/^\((.*)\)$/s, '$1');
	const part = /(?:'((?:[^']|'')+)'|([^'!,()]+))!\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?(?:,|$)/gy;
	const out: SheetRange[] = [];
	const column = (letters: string): number => [...letters].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1;
	while (part.lastIndex < text.length) {
		const match = part.exec(text);
		if (!match || out.length > 255) return undefined;
		const [, quoted, plain, col, row, endCol, endRow] = match;
		const [a, b] = [column(col!), column(endCol ?? col!)];
		const [c, d] = [Number(row) - 1, Number(endRow ?? row) - 1];
		out.push({ sheet: quoted?.replaceAll("''", "'") ?? plain!, firstRow: Math.min(c, d), lastRow: Math.max(c, d), firstCol: Math.min(a, b), lastCol: Math.max(a, b) });
	}
	return out.length ? out : undefined;
}
