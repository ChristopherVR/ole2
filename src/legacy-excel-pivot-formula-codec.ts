/**
 * How the formulas of calculated fields are stored in a pivot table, and their text (MS-XLS 2.2.5.3.5).
 *
 * @module legacy-excel-pivot-formula-codec
 */
import { ByteWriter, refuse } from './legacy-excel-stream-model.js';
import { decodeFormulaBounded } from './legacy-excel-workbook-ptg.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

export interface CalculatedField {
	rgce: Uint8Array;
	/** Fields that the tokens name, by their position in this list. */
	fields: number[];
}

const PLAIN = /^[\p{L}_][\p{L}\p{N}_]*$/u;
/** Names that would read as a cell are quoted as well. */
const CELL = /^[a-z]{1,3}\d+$|^r\d*c\d*$|^(true|false)$/i;

export function readCalculated(data: Uint8Array, fields: number[]): CalculatedField {
	const r = new ByteReader(data);
	const size = r.u16();
	if (r.u16() !== fields.length || size > r.remaining) refuse('pivot-calculation-not-supported');
	return { rgce: new Uint8Array(data.subarray(r.pos, r.pos + size)), fields };
}

export const writeCalculated = ({ rgce, fields }: CalculatedField): Uint8Array =>
	new ByteWriter().u16(rgce.length).u16(fields.length).bytes(rgce).done();

/** Formula text with the names of the fields. */
export function calculatedText({ rgce, fields }: CalculatedField, names: readonly string[]): string | undefined {
	const none = (): undefined => undefined;
	const context = {
		sheetPrefix: none,
		name: none,
		externName: none,
		field: (index: number): string | undefined => {
			const name = names[fields[index] ?? -1];
			if (name === undefined) return undefined;
			return PLAIN.test(name) && !CELL.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
		},
	};
	return decodeFormulaBounded(rgce, new Uint8Array(), context, { row: 0, col: 0 }, { maxChars: 65536, work: 1e6 }).text;
}
