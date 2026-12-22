import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, parseDoc, readDocModel } from '../src/index.js';

const word = () => new DocDocument(new Uint8Array(readFileSync(new URL('./fixtures/doc/table-styles.doc', import.meta.url))));
const istd = (doc: DocDocument, name: string) => doc.styles.find((s) => s.name === name)!.istd;
const reopen = (doc: DocDocument) => {
	const saved = doc.serialize();
	expect(readDocModel(saved).warnings).toStrictEqual([]);
	return new DocDocument(saved);
};
/** Fill and borders by row and cell. */
const look = (doc: DocDocument, table: number) => doc.tables[table]!.rows.map((r) => r.cells.map((c) => {
	const p = c.props!;
	return [p.shading?.fill ?? '-', ...(['top', 'left', 'bottom', 'right'] as const).map((e) => p.borders[e]?.style ?? '-')].join(' ');
}));
const refused = (doc: DocDocument, edit: () => void, reason: string) => {
	const before = doc.serialize();
	expect(edit).toThrow(reason);
	expect(doc.serialize()).toStrictEqual(before);
};
const line = { type: 1, widthPt: 1, color: '1F4E79' };
const mine = {
	borders: { top: line, bottom: line, insideH: { type: 1, widthPt: 0.5 } },
	rowsPerBand: 1,
	parts: {
		firstRow: { shading: { pattern: 0, background: '1F4E79' }, character: { bold: true, color: 'FFFFFF' }, paragraph: { alignment: 'center' as const }, borders: { bottom: { type: 3, widthPt: 1 } } },
		evenRows: { shading: { pattern: 0, background: 'DDEBF7' } },
		lastColumn: { verticalAlign: 'bottom' as const, borders: { left: line, right: null } },
	},
};

describe('DOC table styles', () => {
	it('reads the parts of a style Word wrote', () => {
		const doc = word(), rich = doc.styles.find((s) => s.name === 'Rich')!.table!;
		expect(Object.keys(rich.parts)).toHaveLength(12);
		expect(rich).toMatchObject({ rowsPerBand: 1, columnsPerBand: 1, shading: { background: 'F0F0F0' }, borders: { insideV: { style: 'single', color: '800000' } } });
		expect(rich.parts.firstRow).toMatchObject({ shading: { background: '400010' }, character: { color: 'FFFFFF' }, paragraph: { alignment: 'center' }, borders: { top: null, bottom: { style: 'double' } } });
		expect(doc.styles.find((s) => s.name === 'Normal')!.table).toBeUndefined();
		expect(doc.tables[0]!.styleOptions).toStrictEqual({ firstRow: true, lastRow: true, firstColumn: true, lastColumn: true, rowBands: true, columnBands: false });
	});

	it('gives cells the look Word gave them for the same style', () => {
		// The second table got its look before its options were changed, so they are given here.
		const second = { firstRow: true, firstColumn: true, lastRow: false, lastColumn: false, rowBands: true, columnBands: false };
		for (const [table, options] of [[0, {}], [1, second]] as const) {
			const doc = word(), before = look(doc, table), text = doc.text;
			doc.tables[table]!.applyStyle({ styleId: istd(doc, 'Rich'), ...options });
			const after = reopen(doc);
			expect(look(after, table)).toStrictEqual(before);
			expect(after.tables[table]!.styleId).toBe(istd(doc, 'Rich'));
			expect(after.text).toBe(text);
			expect(look(after, 2)).toStrictEqual(look(word(), 2));
		}
	});

	it('makes a style with parts and uses it, also under a password', () => {
		const doc = createDoc();
		const style = doc.addStyle({ name: 'Mine', type: 'table', character: { sizePt: 11 }, table: mine });
		const table = doc.paragraphs[0]!.insertTableBefore({ rows: 4, columns: 2, styleId: style.istd, texts: [['a', 'b'], ['c', 'd']] });
		table.applyStyle({ firstRow: true, lastColumn: true, columnBands: false });
		const saved = doc.serialize({ password: 'secret' });
		const after = parseDoc(saved, { password: 'secret' });
		expect(look(after, 0)).toStrictEqual([
			['1F4E79 - - double -', '1F4E79 - single double -'], ['- - - - -', '- - single - -'],
			['DDEBF7 - - - -', 'DDEBF7 - single - -'], ['- - - - -', '- - single - -'],
		]);
		expect(after.tables[0]!.rows[1]!.cells.map((c) => c.props!.verticalAlign)).toStrictEqual(['top', 'bottom']);
		const read = after.styles.find((s) => s.name === 'Mine')!;
		expect(read.character.sizePt).toBe(11);
		expect(read.table!.parts).toMatchObject({ firstRow: { character: { bold: true } }, lastColumn: { borders: { right: null } } });
		read.setFormat({ table: { borders: null, rowsPerBand: 2, parts: { firstRow: null, evenRows: { shading: null }, oddRows: { shading: { pattern: 0, background: 'EEEEEE' } } } } });
		after.tables[0]!.applyStyle();
		expect(read.table!.borders).toStrictEqual({});
		expect(Object.keys(read.table!.parts)).toStrictEqual(['oddRows', 'lastColumn']);
		expect(look(after, 0).map((r) => r[0]!.split(' ')[0])).toStrictEqual(['-', 'EEEEEE', 'EEEEEE', '-']);
	});

	it('takes away direct text formatting that hides the style when asked', () => {
		const doc = word(), size = () => doc.tables[0]!.rows[1]!.cells[1]!.paragraphs[0]!.runs[0]!.format.sizePt;
		doc.tables[0]!.applyStyle({ styleId: istd(doc, 'Rich') });
		expect(size()).toBe(9);
		doc.tables[0]!.applyStyle({ replaceText: true });
		expect(size()).not.toBe(9);
		expect(reopen(doc).text).toBe(word().text);
	});

	it('refuses what a table style cannot hold', () => {
		const doc = word(), rich = doc.styles.find((s) => s.name === 'Rich')!;
		refused(doc, () => rich.setFormat({ table: { rowsPerBand: 4 } }), 'invalid-formatting');
		refused(doc, () => rich.setFormat({ table: { parts: { middle: {} } as never } }), 'invalid-formatting');
		refused(doc, () => doc.styles[0]!.setFormat({ table: {} }), 'unsupported-style-type');
		refused(doc, () => doc.tables[0]!.applyStyle({ styleId: 0 }), 'unknown-style');
		refused(doc, () => doc.tables[0]!.applyStyle({ firstRow: 1 as never }), 'invalid-formatting');
	});
});
