import { describe, expect, it } from 'vitest';

import { readXlsWorkbook } from '../src/legacy-excel-workbook.js';

const u16 = (value: number): number[] => [value & 0xff, (value >> 8) & 0xff];
const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16(value >>> 16)];
const record = (opcode: number, data: number[]): number[] => [
	...u16(opcode),
	...u16(data.length),
	...data,
];
const bof = (type: number): number[] =>
	record(0x0809, [...u16(0x0600), ...u16(type), ...new Array<number>(12).fill(0)]);
const EOF = record(0x000a, []);

function workbook(sheetRecords: number[]): Uint8Array {
	const name = [0x53];
	const globalsHead = bof(0x0005);
	const sheetOffset = globalsHead.length + (4 + 8 + name.length) + EOF.length;
	const boundSheet = record(0x0085, [...u32(sheetOffset), 0, 0, name.length, 0, ...name]);
	return new Uint8Array([
		...globalsHead,
		...boundSheet,
		...EOF,
		...bof(0x0010),
		...sheetRecords,
		...EOF,
	]);
}

/** A FORMULA record whose rgce is a PtgExp pointing at the shared anchor (0, 1). */
const formulaCell = (row: number, col: number): number[] =>
	record(0x0006, [
		...u16(row),
		...u16(col),
		...u16(0),
		...new Array<number>(8).fill(0),
		...u16(0x08),
		...u32(0),
		...u16(5),
		0x01,
		...u16(0),
		...u16(1),
	]);

/** A SHRFMLA over column 1, rows 0 to `lastRow`, whose rgce is one integer and `parens` PtgParen. */
function sharedDefinition(parens: number, lastRow = 0xffff): number[] {
	const rgce = [0x1e, ...u16(1), ...new Array<number>(parens).fill(0x15)];
	return record(0x04bc, [...u16(0), ...u16(lastRow), 1, 1, 0, 0, ...u16(rgce.length), ...rgce]);
}

describe('XLS shared-formula fan-out', () => {
	it('stops decoding once the workbook-wide formula budget is spent', () => {
		// Unfixed, 3,000 cells each re-decoded a 16,000 character definition: 48 million
		// characters (and, scaled to a full sheet, gigabytes) from a ~90 KB file.
		const cells = Array.from({ length: 3000 }, (_, row) => formulaCell(row, 1));
		const stream = workbook([...cells.flat(), ...sharedDefinition(8000)]);
		const sheet = readXlsWorkbook(stream).sheets[0];
		const decoded = (sheet?.cells ?? []).filter((cell) => cell.formula !== undefined);
		const total = decoded.reduce((sum, cell) => sum + (cell.formula?.length ?? 0), 0);
		expect(decoded.length).toBeGreaterThan(0);
		expect(decoded.length).toBeLessThan(3000);
		// The budget is 64 characters per stream byte (at least four million).
		expect(total).toBeLessThan(64 * stream.length + 100_000);
		expect(sheet?.cells.at(-1)?.formulaUndecoded).toBe(true);
	});

	it('does not decode a shared formula for a cell outside its range', () => {
		const stream = workbook([
			...formulaCell(70, 1),
			...formulaCell(0, 1),
			...sharedDefinition(1, 10),
		]);
		const cells = readXlsWorkbook(stream).sheets[0]?.cells ?? [];
		expect(cells).toHaveLength(2);
		expect(cells[0]).toMatchObject({ row: 70, formulaUndecoded: true });
		expect(cells[0]?.formula).toBeUndefined();
		expect(cells[1]?.formula).toBe('(1)');
	});
});
