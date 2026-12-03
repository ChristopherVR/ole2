/**
 * Formula cells of a BIFF8 worksheet: the `FORMULA` cached result, the
 * `SHRFMLA` / `ARRAY` definitions a `PtgExp` token points at, and decoding of
 * every collected formula once the whole substream has been read (shared
 * definitions follow the first cell that uses them).
 *
 * @module legacy-excel-workbook-formulas
 */
import type { XlsGlobals } from './legacy-excel-workbook-globals.js';
import { BIFF_ERRORS, decodeFormula } from './legacy-excel-workbook-ptg.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsCell, XlsRange } from './legacy-excel-workbook-types.js';

export interface PendingFormula {
	cell: XlsCell;
	rgce: Uint8Array;
	extra: Uint8Array;
}

export interface FormulaDefinition {
	range: XlsRange;
	rgce: Uint8Array;
	extra: Uint8Array;
}

function readRefU(r: ByteReader): XlsRange {
	return { firstRow: r.u16(), lastRow: r.u16(), firstCol: r.u8(), lastCol: r.u8() };
}

export function formulaDefinition(data: Uint8Array, headerBytes: number): FormulaDefinition {
	const r = new ByteReader(data);
	const range = readRefU(r);
	r.skip(headerBytes);
	const cce = r.u16();
	return {
		range,
		rgce: data.subarray(r.pos, r.pos + cce),
		extra: data.subarray(r.pos + cce),
	};
}

export function formulaValue(data: Uint8Array): XlsCell['value'] | 'string' {
	if (data[12] === 0xff && data[13] === 0xff) {
		const type = data[6];
		if (type === 0) return 'string';
		if (type === 1) return data[8] !== 0;
		if (type === 2) return { error: BIFF_ERRORS[data[8] ?? 0] ?? '#N/A' };
		return '';
	}
	return new ByteReader(data, 6).f64();
}

/** Longest formula Excel itself accepts (characters); a longer decode is reported undecoded. */
export const MAX_FORMULA_CHARS = 8192;

/**
 * Work one workbook may spend decoding formulas: token bytes read plus characters produced, for
 * every attempt whether or not it succeeds. Generous for real files, linear in the stream, and
 * capped because decoded strings are retained (as ropes, tens of bytes per character).
 */
export function formulaBudgetFor(streamLength: number): { remaining: number } {
	return { remaining: Math.min(32_000_000, Math.max(4_000_000, streamLength * 8)) };
}

function inRange(range: XlsRange, cell: XlsCell): boolean {
	return (
		cell.row >= range.firstRow &&
		cell.row <= range.lastRow &&
		cell.col >= range.firstCol &&
		cell.col <= range.lastCol
	);
}

export function resolveFormulas(
	formulas: PendingFormula[],
	shared: Map<string, FormulaDefinition>,
	arrays: Map<string, FormulaDefinition>,
	globals: XlsGlobals,
): void {
	const budget = (globals.formulaBudget ??= formulaBudgetFor(0));
	for (const { cell, rgce, extra } of formulas) {
		let text: string | undefined;
		if (budget.remaining <= 0) {
			cell.formulaUndecoded = true;
			continue;
		}
		if (rgce.length === 5 && rgce[0] === 0x01) {
			const anchor = new ByteReader(rgce, 1);
			const key = `${anchor.u16()},${anchor.u16()}`;
			const array = arrays.get(key);
			const definition = shared.get(key);
			if (array) {
				if (array.range.firstRow !== cell.row || array.range.firstCol !== cell.col) continue;
				cell.arrayRange = array.range;
				budget.remaining -= array.rgce.length + array.extra.length + 1;
				text = decodeFormula(array.rgce, array.extra, globals.context, cell);
			} else if (definition && inRange(definition.range, cell)) {
				cell.sharedFormula = true;
				budget.remaining -= definition.rgce.length + definition.extra.length + 1;
				text = decodeFormula(definition.rgce, definition.extra, globals.context, {
					row: cell.row,
					col: cell.col,
					shared: true,
				});
			}
		} else {
			budget.remaining -= rgce.length + extra.length + 1;
			text = decodeFormula(rgce, extra, globals.context, cell);
		}
		if (text === undefined || text.length > MAX_FORMULA_CHARS) cell.formulaUndecoded = true;
		else {
			budget.remaining -= text.length + 1;
			cell.formula = text;
		}
	}
}
