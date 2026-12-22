import { describe, expect, it } from 'vitest';
import { createVsd, UnsupportedOle2EditError, VsdDocument, type VsdCreateOptions } from '../src/index.js';

const reopen = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.getBytes());

describe('createVsd', () => {
	it('starts with one empty Letter page and the built-in styles', () => {
		const doc = createVsd();
		expect([doc.kind, doc.dirty, doc.revision]).toEqual(['vsd', false, 0]);
		expect(doc.pages.map(({ name, width, height, shapes }) => [name, width, height, shapes.length])).toEqual([
			['Page-1', 8.5, 11, 0],
		]);
		expect(doc.styles.map(({ name }) => name)).toEqual(['No Style', 'Text Only', 'None', 'Normal', 'Guide']);
		expect(doc.fonts.map(({ name }) => name)).toEqual(['Arial', 'Symbol', 'Wingdings', 'Calibri']);
		expect(doc.masters).toEqual([]);
	});

	it('gives the same bytes every time', () => {
		expect(Buffer.compare(createVsd().getBytes(), createVsd().getBytes())).toBe(0);
	});

	it('takes page names, sizes, units and a font', () => {
		const doc = createVsd({
			unit: 'mm',
			font: 'Georgia',
			pages: [
				{ name: 'Back', background: true },
				{ name: 'Plan', width: 420 / 25.4, height: 297 / 25.4 },
				{ name: 'Notes', unit: 'in' },
			],
		});
		const plan = doc.pages.find(({ name }) => name === 'Plan')!;
		const notes = doc.pages.find(({ name }) => name === 'Notes')!;
		expect(plan.cell('PageWidth')).toMatchObject({ formula: '420 mm', unit: 'mm' });
		expect(plan.cell('DrawingScale').formula).toBe('1 mm');
		expect(notes.cell('PageWidth').formula).toBe('8.5 in');
		expect(doc.pages.filter(({ background }) => background).map(({ name }) => name)).toEqual(['Back']);
		expect(doc.fonts.at(-1)!.name).toBe('Georgia');
	});

	it('shares the text of a page name with the names that every drawing has', () => {
		const doc = createVsd({ pages: [{ name: 'Guide' }] });
		expect(doc.pages[0]!.name).toBe('Guide');
		expect(doc.styles[4]!.name).toBe('Guide');
	});

	it('can be drawn on', () => {
		const doc = createVsd();
		const page = doc.pages[0]!;
		const box = page.addShape({ kind: 'rectangle', pinX: 2, pinY: 3, width: 2, height: 1, text: 'Start\n' });
		box.setLine({ weight: 0.03, color: { red: 255, green: 0, blue: 0 } });
		box.setLayerIndexes([page.addLayer('First')]);
		box.setFormula('Height', 'Width*0.5');
		const style = doc.addStyle('Mine');
		box.setStyles({ line: style, fill: style, text: style });
		const master = doc.addMaster('Box', { pageId: page.id, shapeId: box.id });
		page.addMasterInstance(master.id, { x: 5, y: 5 });
		doc.addPage({ name: 'Second' });
		const saved = reopen(doc);
		expect(saved.pages.map(({ name }) => name)).toEqual(['Page-1', 'Second']);
		expect(saved.pages[0]!.shapes).toHaveLength(2);
		expect(saved.pages[0]!.shape(box.id).text).toContain('Start');
		expect(saved.masters.map(({ name }) => name)).toEqual(['Box']);
	});

	it.each<[string, VsdCreateOptions, string]>([
		['no page', { pages: [] }, 'invalid-page'],
		['only a background page', { pages: [{ name: 'Back', background: true }] }, 'last-page'],
		['a page of no size', { pages: [{ name: 'A', width: 0 }] }, 'invalid-page-size'],
		['a unit that is none', { unit: 'px' as 'in' }, 'invalid-page-unit'],
		['a font without a name', { font: '' }, 'invalid-name'],
		['two pages with one name', { pages: [{ name: 'A' }, { name: 'a' }] }, 'duplicate-name'],
	])('refuses %s', (_, options, reason) => {
		expect(() => createVsd(options)).toThrow(UnsupportedOle2EditError);
		expect(() => createVsd(options)).toThrow(reason);
	});
});
