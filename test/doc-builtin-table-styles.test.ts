import { describe, expect, it } from 'vitest';

import { DocDocument, createDoc, UnsupportedOle2EditError } from '../src/index.js';

const reasonOf = (run: () => unknown): unknown => {
	try { run(); } catch (error) { return error instanceof UnsupportedOle2EditError ? error.reason : error; }
	return undefined;
};

describe('built-in table and list styles of Word', () => {
	it('writes all of them on request and only then', () => {
		const some = createDoc({ builtInStyles: true }), all = createDoc({ builtInStyles: 'all' });
		expect(some.styles.some((s) => s.name === 'Table Classic 1')).toBe(false);
		const tables = all.styles.filter((s) => s.type === 'table'), lists = all.styles.filter((s) => s.type === 'list');
		// Table Normal and Table Grid are part of the smaller set.
		expect(tables).toHaveLength(247);
		expect(lists.map((s) => s.name).filter((n) => n.includes('/'))).toEqual(['1 / a / i', '1 / 1.1 / 1.1.1', 'Article / Section']);
		expect(new Set(all.styles.map((s) => s.name.toLowerCase())).size).toBe(all.styles.length);
		some.addBuiltInStyles({ all: true });
		expect(some.styles.map((s) => s.name).sort()).toEqual(all.styles.map((s) => s.name).sort());
		const before = all.getBytes();
		all.addBuiltInStyles({ all: true });
		expect(all.getBytes()).toEqual(before);
	});

	it('gives a style by name the look that Word has for it', () => {
		const doc = createDoc();
		const style = doc.addStyle({ name: 'Grid Table 4 Accent 6', type: 'table' });
		expect(style.name).toBe('Grid Table 4 - Accent 6');
		const again = new DocDocument(doc.getBytes());
		const format = again.styles.find((s) => s.name === style.name)!.table!;
		expect(format.parts.firstRow).toMatchObject({ shading: { background: '70AD47' }, character: { bold: true, color: 'FFFFFF' } });
		expect(format.parts.oddRows?.shading?.background).toBe('E2EFD9');
	});

	it('numbers paragraphs with a list style', () => {
		const doc = createDoc();
		const style = doc.addStyle({ name: 'article / section', type: 'list' });
		expect([style.name, style.type]).toEqual(['Article / Section', 'list']);
		doc.replaceRange(0, 0, 'one\rtwo');
		doc.paragraphs.slice(0, 2).forEach((p, level) => p.setFormat({ ilfo: doc.listInstances.length, ilvl: level }));
		expect(new DocDocument(doc.getBytes()).paragraphs.slice(0, 2).map((p) => p.listNumber?.text)).toEqual(['Article I.', 'Section 1.01']);
	});

	it('makes a list style of the caller and refuses formats it cannot have', () => {
		const doc = createDoc();
		expect(doc.addStyle({ name: 'Steps', type: 'list', list: { levels: [{ text: 'Step %1' }] } }).type).toBe('list');
		expect(reasonOf(() => doc.addStyle({ name: 'Bad', type: 'list', character: { bold: true } }))).toBe('unsupported-style-type');
		expect(reasonOf(() => doc.addStyle({ name: 'Bad', type: 'table', list: {} }))).toBe('unsupported-style-type');
	});

	it('reads and writes the fonts of table parts as numbers of the list of Word', () => {
		const doc = createDoc();
		const own = doc.addStyle({ name: 'Own', type: 'table', table: { parts: { firstRow: { character: { font: 'calibri light' } } } } });
		const table = doc.paragraphs[0]!.insertTableBefore({ rows: 2, columns: 1, styleId: own.istd, texts: [['head'], ['body']] });
		table.applyStyle({ firstRow: true });
		const again = new DocDocument(doc.getBytes());
		expect(again.styles.find((s) => s.name === 'Own')!.table!.parts.firstRow?.character.fonts).toEqual({ ascii: 'Calibri Light', hAnsi: 'Calibri Light' });
		expect(again.tables[0]!.rows.map((r) => r.cells[0]!.paragraphs[0]!.runs[0]!.format.fonts?.ascii)).toEqual(['Calibri Light', 'Calibri']);
		expect(reasonOf(() => doc.addStyle({ name: 'Other', type: 'table', table: { parts: { firstRow: { character: { font: 'Georgia' } } } } }))).toBe('unsupported-table-part-font');
	});
});
