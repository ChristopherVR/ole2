import { describe, expect, it } from 'vitest';

import { readXlsWorkbook } from '../src/legacy-excel-workbook.js';
import {
	formulaBudgetFor,
	formulaDefinition,
	resolveFormulas,
	type PendingFormula,
} from '../src/legacy-excel-workbook-formulas.js';
import type { XlsGlobals } from '../src/legacy-excel-workbook-globals.js';
import type { XlsCell } from '../src/legacy-excel-workbook-types.js';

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
function sharedDefinition(parens: number, lastRow = 0xffff, trailing: number[] = []): number[] {
	const rgce = [0x1e, ...u16(1), ...new Array<number>(parens).fill(0x15), ...trailing];
	return record(0x04bc, [...u16(0), ...u16(lastRow), 1, 1, 0, 0, ...u16(rgce.length), ...rgce]);
}

describe('XLS shared-formula fan-out', () => {
	it('stops decoding once the workbook-wide formula budget is spent', () => {
		// Unfixed, 3,000 cells each re-decoded a 6,000 character definition: 48 million
		// characters (and, scaled to a full sheet, gigabytes) from a ~90 KB file.
		const cells = Array.from({ length: 3000 }, (_, row) => formulaCell(row, 1));
		const stream = workbook([...cells.flat(), ...sharedDefinition(3000)]);
		const sheet = readXlsWorkbook(stream).sheets[0];
		const decoded = (sheet?.cells ?? []).filter((cell) => cell.formula !== undefined);
		const total = decoded.reduce((sum, cell) => sum + (cell.formula?.length ?? 0), 0);
		expect(decoded.length).toBeGreaterThan(0);
		expect(decoded.length).toBeLessThan(3000);
		// The budget is 8 characters per stream byte (at least four million), shared with the work read.
		expect(total).toBeLessThan(formulaBudgetFor(stream.length).remaining);
		expect(sheet?.cells.at(-1)?.formulaUndecoded).toBe(true);
	});

	it('charges failed decodes so a definition that fails cannot be re-decoded per cell', () => {
		// A trailing PtgInt leaves two values on the stack, so every decode of this 8,000 paren
		// definition fails after reading it in full. Unfixed, the budget never moved on failure.
		const rgce = [0x1e, ...u16(1), ...new Array<number>(8000).fill(0x15), 0x1e, ...u16(2)];
		const data = Uint8Array.from([...u16(0), ...u16(0xffff), 1, 1, 0, 0, ...u16(rgce.length), ...rgce]);
		const definition = formulaDefinition(data, 2);
		const anchor = Uint8Array.from([0x01, ...u16(0), ...u16(1)]);
		const cells: XlsCell[] = Array.from({ length: 5000 }, (_, row) => ({ row, col: 1, xf: 0, value: null }));
		const pending: PendingFormula[] = cells.map((cell) => ({ cell, rgce: anchor, extra: new Uint8Array(0) }));
		const budget = { remaining: 200_000 };
		const globals = { formulaBudget: budget, context: {} } as unknown as XlsGlobals;
		resolveFormulas(pending, new Map([['0,1', definition]]), new Map(), globals);
		// Each attempt costs the definition's token bytes, so about 25 attempts fit; the rest are skipped.
		expect(budget.remaining).toBeGreaterThan(-rgce.length * 2);
		expect(budget.remaining).toBeLessThanOrEqual(0);
		expect(cells.every((cell) => cell.formulaUndecoded && cell.formula === undefined)).toBe(true);
		expect(cells.filter((cell) => cell.sharedFormula)).toHaveLength(
			Math.ceil(200_000 / (rgce.length + 1)),
		);
	});

	it('reports a decode longer than Excel allows as undecoded', () => {
		const stream = workbook([...formulaCell(0, 1), ...sharedDefinition(5000)]);
		const cell = readXlsWorkbook(stream).sheets[0]?.cells[0];
		expect(cell?.formula).toBeUndefined();
		expect(cell?.formulaUndecoded).toBe(true);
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
