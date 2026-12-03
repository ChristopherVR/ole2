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
		const stream = workbook([...cells.flat(), ...sharedDefinition(2000)]);
		const sheet = readXlsWorkbook(stream).sheets[0];
		const decoded = (sheet?.cells ?? []).filter((cell) => cell.formula !== undefined);
		const total = decoded.reduce((sum, cell) => sum + (cell.formula?.length ?? 0), 0);
		expect(decoded.length).toBeGreaterThan(0);
		expect(decoded.length).toBeLessThan(3000);
		// Retained text is capped at 8 characters per stream byte (at least four million).
		expect(total).toBeLessThan(formulaBudgetFor(stream.length).retained);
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
		// Each attempt costs at least the definition's token bytes, so only a few fit; the rest are skipped.
		expect(budget.remaining).toBeLessThanOrEqual(0);
		expect(cells.every((cell) => cell.formulaUndecoded && cell.formula === undefined)).toBe(true);
		const attempted = cells.filter((cell) => cell.sharedFormula).length;
		expect(attempted).toBeGreaterThan(0);
		expect(attempted).toBeLessThanOrEqual(Math.ceil(200_000 / (rgce.length + 1)));
	});

	it('charges the characters a refused decode produced and stops it early', () => {
		// One shared definition of 1,000 PtgRef3d joined by PtgAdd, each reference expanding to a
		// 60,000 character external sheet prefix, fanned out over 2,000 cells.
		const ref3d = [0x3a, ...u16(0), ...u16(0), ...u16(0)];
		const rgce = [...ref3d];
		for (let i = 1; i < 1000; i++) rgce.push(...ref3d, 0x03);
		const data = Uint8Array.from([...u16(0), ...u16(0xffff), 1, 1, 0, 0, ...u16(rgce.length), ...rgce]);
		const definition = formulaDefinition(data, 2);
		const anchor = Uint8Array.from([0x01, ...u16(0), ...u16(1)]);
		const cells: XlsCell[] = Array.from({ length: 2000 }, (_, row) => ({ row, col: 1, xf: 0, value: null }));
		const pending: PendingFormula[] = cells.map((cell) => ({ cell, rgce: anchor, extra: new Uint8Array(0) }));
		const huge = 'x'.repeat(60_000);
		let calls = 0;
		const context = {
			sheetPrefix: () => {
				calls++;
				return huge;
			},
		};
		const budget = { remaining: 50_000_000, retained: 50_000_000 };
		const globals = { formulaBudget: budget, context } as unknown as XlsGlobals;
		resolveFormulas(pending, new Map([['0,1', definition]]), new Map(), globals);
		expect(cells.every((cell) => cell.formulaUndecoded && cell.formula === undefined)).toBe(true);
		// Each attempt stops at its first oversized reference and is charged what it produced.
		expect(calls).toBeLessThanOrEqual(cells.length);
		expect(50_000_000 - budget.remaining).toBeGreaterThan(60_000 * 400);
		expect(budget.retained).toBe(50_000_000);
	});

	it('decodes every cell of a large shared formula with a realistic definition', () => {
		// 8 columns x 27,500 rows = 220,000 cells sharing an 85 character lookup, well past the point
		// where the old cap of 32 million units left the remaining cells undecoded.
		const text = 'a'.repeat(40);
		const rgce = [
			0x4c, ...u16(0), ...u16(0xc000 | 0x3fff), // PtgRefN, same row, column - 1 (relative)
			0x25, ...u16(0), ...u16(999), ...u16(0), ...u16(2), // PtgArea $A$1:$C$1000
			0x1e, ...u16(3),
			0x17, text.length, 0, ...[...text].map((c) => c.charCodeAt(0)),
			0x1d, 0,
			0x42, 5, ...u16(102), // VLOOKUP, five arguments
		];
		const rows = 27_500;
		const parts: number[][] = [];
		for (let col = 1; col <= 8; col++)
			for (let row = 0; row < rows; row++) parts.push(formulaCell(row, col));
		const definition = record(0x04bc, [
			...u16(0), ...u16(rows - 1), 1, 8, 0, 0, ...u16(rgce.length), ...rgce,
		]);
		const stream = workbook([...parts.flat(), ...definition]);
		const cells = readXlsWorkbook(stream).sheets[0]?.cells ?? [];
		expect(cells).toHaveLength(8 * rows);
		expect(cells.filter((cell) => cell.formulaUndecoded)).toHaveLength(0);
		expect(cells.filter((cell) => cell.formula !== undefined)).toHaveLength(8 * rows);
		expect(cells[0]?.formula?.length).toBeGreaterThan(70);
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
