import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { chart, oldSheet, records } from './helpers/old-xls.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-biff5-text-links.xls', import.meta.url)));
const EXPECTED = [
	['Plain', 'Plain', undefined],
	['Own', 'box', 'Data!$E$2'],
	['Other', 'Other sheet', "'My notes'!$B$2"],
	['Rectangle', 'Other sheet', "'My notes'!$B$2"],
];

const upgraded = (bytes: Uint8Array): XlsDocument => {
	const document = parseXls(bytes);
	expect(document.upgradeToBiff8()).toEqual([]);
	const saved = document.serialize();
	checkXlsPointers(saved);
	return parseXls(saved);
};
const links = (document: XlsDocument): unknown[] => {
	const [sheet] = document.workbook.sheets;
	const list = [sheet!.shapes ?? [], sheet!.charts[0]!.shapes ?? []];
	return list.map((shapes) => shapes.filter(({ type }) => type === 'textBox').map(({ name, text }) => [name, text?.text, text?.formula]));
};

describe('texts that show a cell', () => {
	it('keep it when a workbook of Excel 5.0/95 is upgraded', () => {
		const document = upgraded(input);
		expect(links(document)).toEqual([EXPECTED, EXPECTED]);
		expect(document.workbook.sheets[0]!.charts[0]!.title).toMatchObject({ text: 'Main title', formula: 'Data!$E$1' });
	});

	it('keep it when a workbook is saved for Excel 5.0/95', () => {
		const { bytes, lost } = upgraded(input).toBiff5();
		expect(lost.map(({ part }) => part)).not.toContain('links of texts to cells');
		expect(links(upgraded(bytes))).toEqual([EXPECTED, EXPECTED]);
	});

	it('lose it when the text needs a second record, which Excel does not open', () => {
		const long = (length: number) => {
			const document = upgraded(input);
			document.sheets[0]!.setCell(1, 4, 'x'.repeat(length));
			document.sheets[0]!.shapes.find(({ snapshot }) => snapshot.name === 'Own')!.setText({ formula: 'E2' });
			const { bytes, lost } = document.toBiff5();
			return { lost: lost.map(({ part }) => part), own: (links(upgraded(bytes))[0] as unknown[][])[1] };
		};
		expect(long(1900)).toEqual({ lost: ['text past 255 characters'], own: ['Own', 'x'.repeat(1900), '$E$2'] });
		expect(long(3000)).toEqual({ lost: expect.arrayContaining(['links of texts to cells']), own: ['Own', 'x'.repeat(3000), undefined] });
	});

	it('are carried over at any length', () => {
		for (const letter of ['x', '\u20ac']) {
			const document = upgraded(input);
			document.sheets[0]!.shapes.find(({ snapshot }) => snapshot.name === 'Plain')!.setText({ text: letter.repeat(9000) });
			expect((links(upgraded(document.toBiff5().bytes))[0] as unknown[][])[0]).toEqual(['Plain', letter.repeat(9000), undefined]);
		}
	});

	it.each([2, 3, 4] as const)('keep it in a chart of Excel %i', (version) => {
		const r = records(version);
		const content = [0, 1, 2].flatMap((row) => [0, 1, 2].flatMap((col) => r.number(row, col, row * 3 + col)));
		const document = upgraded(Uint8Array.from(oldSheet(version, { content, end: chart(version, { linked: [2, 1] }) })));
		expect(links(document)[1]).toEqual([[undefined, 'A remark', 'Sheet1!$B$3']]);
		expect(document.workbook.sheets[0]!.charts[0]!.title).toMatchObject({ text: '7', formula: 'Sheet1!$B$3' });
	});
});
