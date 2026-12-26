/**
 * Formula cells of a BIFF8 worksheet: the `FORMULA` cached result, the
 * `SHRFMLA` / `ARRAY` definitions a `PtgExp` token points at, and decoding of
 * every collected formula once the whole substream has been read (shared
 * definitions follow the first cell that uses them).
 *
 * @module legacy-excel-workbook-formulas
 */
import type { XlsGlobals } from './legacy-excel-workbook-globals.js';
import { BIFF_ERRORS, decodeFormulaBounded, type PtgOptions } from './legacy-excel-workbook-ptg.js';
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
 * What one workbook may spend decoding formulas. `remaining` is work: token bytes read plus
 * characters produced, for every attempt whether it succeeds, fails or is refused (a refused decode
 * stops once it passes `MAX_FORMULA_CHARS`, so it costs about that). `retained` is the characters of
 * accepted formulas, which stay in memory as ropes, tens of bytes per character. Both are generous
 * for real files (a shared formula over half a million cells decodes in full) and linear in the stream.
 */
export interface FormulaBudget {
	remaining: number;
	retained?: number;
}

export function formulaBudgetFor(streamLength: number): { remaining: number; retained: number } {
	return {
		remaining: Math.min(160_000_000, Math.max(8_000_000, streamLength * 16)),
		retained: Math.min(64_000_000, Math.max(4_000_000, streamLength * 8)),
	};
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
	budget.retained ??= formulaBudgetFor(0).retained;
	for (const { cell, rgce, extra } of formulas) {
		if (budget.remaining <= 0 || budget.retained <= 0) {
			cell.formulaUndecoded = true;
			continue;
		}
		let tokens: Uint8Array = rgce;
		let trailing: Uint8Array = extra;
		let options: PtgOptions = cell;
		if (rgce.length === 5 && rgce[0] === 0x01) {
			const anchor = new ByteReader(rgce, 1);
			const key = `${anchor.u16()},${anchor.u16()}`;
			const array = arrays.get(key);
			const definition = shared.get(key);
			if (array) {
				if (array.range.firstRow !== cell.row || array.range.firstCol !== cell.col) continue;
				cell.arrayRange = array.range;
				({ rgce: tokens, extra: trailing } = array);
			} else if (definition && inRange(definition.range, cell)) {
				cell.sharedFormula = true;
				({ rgce: tokens, extra: trailing } = definition);
				options = { row: cell.row, col: cell.col, shared: true };
			} else {
				cell.formulaUndecoded = true;
				continue;
			}
		}
		if (globals.marks && !cell.arrayRange) options = { row: cell.row, col: cell.col, marks: true, ...(options === cell ? {} : { shared: true }) };
		const result = decodeFormulaBounded(tokens, trailing, globals.context, options, {
			maxChars: MAX_FORMULA_CHARS,
			work: budget.remaining,
		});
		budget.remaining -= result.work + 1;
		if (result.text === undefined || result.text.length > MAX_FORMULA_CHARS)
			cell.formulaUndecoded = true;
		else {
			budget.retained -= result.text.length + 1;
			cell.formula = result.text;
		}
	}
}
