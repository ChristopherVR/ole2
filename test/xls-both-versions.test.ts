import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildCompoundFile, createXls, listCompoundFile, parseOle2, parseXls, readXlsWorkbook } from '../src/index.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

/** One file for Excel 97 and Excel 5.0/95, as "Microsoft Excel 97-2003 & 5.0/95 Workbook" had it. */
function both(): Uint8Array {
	const old = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-biff5.xls', import.meta.url)));
	const document = createXls({ sheets: ['New'] });
	document.sheets[0]!.setCell(0, 0, 'kept');
	return buildCompoundFile([
		{ path: ['Book'], data: readCompoundFileStream(old, ['Book'])! },
		{ path: ['_VBA_PROJECT'] },
		{ path: ['_VBA_PROJECT', 'dir'], data: Uint8Array.of(1, 2, 3) },
		...listCompoundFile(document.serialize()).nodes,
	]);
}

describe('workbooks saved for two versions of Excel', () => {
	it('opens the newer one and returns the file unchanged without an edit', () => {
		const bytes = both();
		const document = parseXls(bytes);
		expect(document.workbook.biffVersion).toBe(8);
		expect(document.sheets.map(({ name }) => name)).toEqual(['New']);
		expect(document.dirty).toBe(false);
		expect(document.serialize()).toEqual(bytes);
		expect(parseOle2(bytes).kind).toBe('xls');
		expect(parseOle2(bytes, { expect: 'cfb' }).getStream('Book')).toBeDefined();
	});

	it('drops the copy for Excel 5.0/95 when something changes, as Excel does', () => {
		const document = parseXls(both());
		document.sheets[0]!.setCell(1, 0, 'added');
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(listCompoundFile(bytes).nodes.map(({ path }) => path[0]!).filter((name) => /^(book|_vba_project)$/i.test(name))).toEqual([]);
		expect(readXlsWorkbook(bytes).sheets[0]!.cells.map(({ value }) => value)).toEqual(['kept', 'added']);
	});
});
