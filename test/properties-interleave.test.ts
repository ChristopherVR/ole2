import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseVsd, parseXls } from '../src/ole2-document.js';

const load = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));

describe('content and property edits on one document', () => {
	it('keeps both in a workbook', () => {
		const doc = parseXls(load('xls/workbook-features.xls')), sheet = doc.sheets[0]!;
		sheet.setCell(40, 3, 'Before');
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		sheet.setCell(41, 3, 'After');
		const reopened = parseXls(doc.serialize());
		expect([40, 41].map((row) => reopened.sheets[0]!.cell(row, 3).value)).toEqual(['Before', 'After']);
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
	it('keeps both in a drawing', () => {
		const doc = parseVsd(load('vsd/native-visio16-v11.vsd')), shape = doc.pages[0]!.shapes.find((item) => item.text)!;
		shape.text = 'Before the property edit\n\n';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		shape.text = 'After the property edit\n\n';
		const reopened = parseVsd(doc.serialize());
		expect(reopened.pages[0]!.shapes.find((item) => item.id === shape.id)!.text).toBe('After the property edit\n\n');
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
});
