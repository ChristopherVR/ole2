import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd } from '../src/index.js';
import { readVsdRecordCells, vsdCellLayout } from '../src/vsd-cells.js';
import { readVsdChunks } from '../src/vsd-chunks.js';
import { readVsdFormula } from '../src/vsd-formula.js';
import { readVsdDrawing } from '../src/vsd-reader.js';

const read = (path: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));
const native = readdirSync(new URL('./fixtures/vsd/', import.meta.url)).filter((name) => /^native.*\.vsd$/.test(name));

function* records(bytes: Uint8Array): Generator<{ type: number; data: Uint8Array }> {
	for (const block of readVsdDrawing(bytes, true).blocks) {
		if (![8, 12, 13].includes(block.format >>> 4)) continue;
		for (const { type, start, length } of readVsdChunks(block.bytes)) {
			if (vsdCellLayout(type)) yield { type, data: block.bytes.subarray(start, start + length) };
		}
	}
}

describe('VSD cell records', () => {
	it.each(native)('finds the flag of every record with formulas in %s', (name) => {
		for (const { type, data } of records(read(`vsd/${name}`))) {
			const { layout, blocks } = readVsdRecordCells(type, data);
			// Visio also sets bit 3 in rows of a master that was edited while in use.
			if (blocks.some(({ kind }) => kind === 2)) expect([type, data[layout.flag]! & ~8]).toEqual([type, 1]);
		}
	});

	it('marks a new page size as constants and leaves the other marks', () => {
		const marks = (bytes: Uint8Array): number[] => {
			for (const { type, data } of records(bytes)) if (type === 0x92 && data.length >= 132 && data[125]) return [...data.subarray(125, 132)];
			throw new Error('no page record');
		};
		const doc = createVsd();
		const before = marks(doc.getBytes());
		doc.pages[0]!.setSize({ width: 9, height: 7 });
		expect(before).toEqual([1, 0xff, 3, 0, 0x1c, 0x7c, 0]);
		expect(marks(doc.getBytes())).toEqual(before);
	});

	it.each(['Visio5PlanWithDimensions', 'v5_Connection_Types'])('reads every formula of %s', (name) => {
		for (const { type, data } of records(read(`vsd-legacy/${name}.vsd`))) {
			for (const { kind, offset, length } of readVsdRecordCells(type, data).blocks) {
				if (kind === 2) expect(readVsdFormula(data.subarray(offset + 6, offset + length))).toBeDefined();
			}
		}
	});
});
