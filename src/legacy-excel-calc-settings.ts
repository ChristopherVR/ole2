/**
 * Calculation settings of a workbook: circular references (`CALCITER`, `CALCCOUNT`,
 * `DELTA`) and "precision as displayed" (`CALCPRECISION`). Every sheet has a copy of
 * the former; Excel follows the first sheet.
 *
 * @module legacy-excel-calc-settings
 */
import { ByteWriter, rec, refuse, viewOf, type XlsRec, type XlsStreamModel } from './legacy-excel-stream-model.js';
import type { XlsCalculationSettings } from './legacy-excel-workbook-types.js';

const COUNT = 0x000c;
const PRECISION = 0x000e;
const DELTA = 0x0010;
const ITERATE = 0x0011;
/** `BOF`, `INDEX` and `UNCALCED` come before the settings. */
const BEFORE = new Set([0x0809, 0x020b, 0x005e]);

interface Item {
	op: number;
	data: Uint8Array;
}

/** The settings, by the records of the globals and of the first worksheet. */
export function readCalculationSettings(globals: Iterable<Item>, sheet: Iterable<Item>): XlsCalculationSettings {
	const settings: XlsCalculationSettings = {
		iterate: false,
		maxIterations: 100,
		maxChange: 0.001,
		precisionAsDisplayed: false,
	};
	for (const { op, data } of globals)
		if (op === PRECISION && data.length >= 2) settings.precisionAsDisplayed = viewOf(data).getUint16(0, true) === 0;
	for (const { op, data } of sheet) {
		if (op === ITERATE && data.length >= 2) settings.iterate = viewOf(data).getUint16(0, true) !== 0;
		if (op === COUNT && data.length >= 2) settings.maxIterations = viewOf(data).getUint16(0, true);
		if (op === DELTA && data.length >= 8) settings.maxChange = viewOf(data).getFloat64(0, true);
	}
	return settings;
}

/** Circular reference settings to change; the others stay as they are. */
export interface XlsIterationInput {
	/** Calculate circular references repeatedly instead of reporting them. */
	iterate?: boolean;
	/** Most repetitions, 1 to 32767. */
	maxIterations?: number;
	/** Stop when no number changes by this much. */
	maxChange?: number;
}

export function setIteration(stream: XlsStreamModel, input: XlsIterationInput): void {
	const { iterate, maxIterations, maxChange } = input;
	const records: XlsRec[] = [];
	if (maxIterations !== undefined) {
		if (!Number.isInteger(maxIterations) || maxIterations < 1 || maxIterations > 32767) refuse('invalid-calculation-options');
		records.push(rec(COUNT, new ByteWriter().u16(maxIterations).done()));
	}
	if (iterate !== undefined) {
		if (typeof iterate !== 'boolean') refuse('invalid-calculation-options');
		records.push(rec(ITERATE, new ByteWriter().u16(iterate ? 1 : 0).done()));
	}
	if (maxChange !== undefined) {
		if (!Number.isFinite(maxChange) || maxChange < 0) refuse('invalid-calculation-options');
		records.push(rec(DELTA, new ByteWriter().f64(maxChange).done()));
	}
	for (const sheet of stream.substreams) {
		if (sheet.kind !== 0x0010) continue;
		for (const { op, data } of records) {
			const at = sheet.records.findIndex((record) => record.op === op);
			const next = rec(op, data);
			if (at >= 0) sheet.records[at] = next;
			else sheet.records.splice(sheet.records.findIndex((record) => !BEFORE.has(record.op)), 0, next);
		}
	}
}
