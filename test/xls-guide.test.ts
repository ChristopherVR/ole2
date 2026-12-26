import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as ole2 from '../src/index.js';
import { bmpImage, emfImage } from './helpers/images.js';

const guide = readFileSync(new URL('../docs/formats/excel.md', import.meta.url), 'utf8').replace(/\r\n/g, '\n');

/** The examples of one section, without their imports. */
function example(heading: string): string {
	const section = guide.split(/^## /m).find((part) => part.startsWith(`${heading}\n`))!;
	return [...section.matchAll(/```ts\n([\s\S]*?)```/g)]
		.map((match) => match[1]!.replace(/^import .*$/gm, ''))
		.join('\n');
}

function workbook(): ole2.XlsDocument {
	const document = ole2.createXls({ sheets: ['Data', 'Two', 'Three'] });
	document.sheets[0]!.setCells(
		[['Month', 'North', 'Target'], ['Jan', 10, 4], ['Feb', 14, 9], ['Mar', 7, 12], ['Apr', 18, 6]].flatMap(
			(row, r) => row.map((value, col) => ({ row: r, col, value })),
		),
	);
	return document;
}

describe('XLS guide', () => {
	it.each(['Creating', 'Pictures', 'Shapes', 'Form controls', 'Embedded objects', 'Charts', 'Sheets and names', 'Lists and filters', 'Query tables', 'Protection'])('runs the examples under %s', (heading) => {
		const code = example(heading);
		expect(code.length).toBeGreaterThan(50);
		const document = workbook();
		if (heading === 'Lists and filters')
			document.sheets[0]!.setCells([['Item', 'Price', 'Quantity', 'Sum'], ['Tea', 4, 1], ['Milk', 5, 2], ['Salt', 6, 3], ['Rice', 7, 4], ['Oats', 8, 5]].flatMap((row, r) => row.map((value, col) => ({ row: r, col, value }))));
		if (heading === 'Query tables') document.sheets[0]!.clearRange({ firstRow: 0, lastRow: 4, firstCol: 0, lastCol: 2 });
		const scope: Record<string, unknown> = {
			...ole2,
			document,
			sheet: document.sheets[0],
			pngBytes: bmpImage(4, 3),
			jpegBytes: bmpImage(4, 3, 9),
			emfBytes: emfImage(),
			state: Uint8Array.of(1, 2),
			otherState: Uint8Array.of(3),
			newRows: [['Salt', 6]],
		};
		// In a block of its own an example may declare any of these names itself.
		new Function(...Object.keys(scope), `{${code}}`)(...Object.values(scope));
		const saved = ole2.parseXls(document.serialize());
		expect(saved.workbook).toEqual(document.workbook);
	});
});
