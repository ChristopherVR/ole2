import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseVsd, type VsdDocument } from '../src/index.js';

const fixture = (): Uint8Array =>
	new Uint8Array(readFileSync(new URL('./fixtures/vsd/native-rich.vsd', import.meta.url)));
const open = (): VsdDocument => parseVsd(fixture());
const reopen = (doc: VsdDocument): VsdDocument => parseVsd(doc.serialize());

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.getBytes();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(doc.getBytes(), before)).toBe(0);
	expect(doc.revision).toBe(revision);
}

describe('VSD text fields', () => {
	it('inserts, changes and deletes fields and keeps their order', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		expect(box.text).toBe('Box\n');
		expect(box.insertField(0, 'Width')).toBe(0);
		expect(box.insertField(2, '"H "&Height')).toBe(1);
		expect(box.insertField(1, 'Height', '0.00 u')).toBe(1);
		expect(box.text).toBe('\ufffc\ufffcB\ufffcox\n');
		expect(box.fields).toEqual([
			{ position: 0, formula: 'Width', format: 'FIELDPICTURE(0)', text: expect.any(String) },
			{ position: 1, formula: 'Height', format: '"0.00 u"', text: '1.00 in.' },
			{ position: 3, formula: '"H "&Height', format: 'FIELDPICTURE(37)', text: 'H 1"' },
		]);
		box.deleteField(0);
		box.setField(0, { formula: 'Width*2', format: 7 });
		const saved = reopen(doc).page(0).shape(2);
		expect(saved.text).toBe('\ufffcB\ufffcox\n');
		expect(saved.fields.map(({ formula }) => formula)).toEqual(['Width*2', '"H "&Height']);
		expect(saved.fields[0]!.text).toMatch(/ in\.$/);
	});

	it('follows the cells that a field reads', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.insertField(0, 'Width', '0.0');
		box.transform = { ...box.transform!, width: 4 };
		expect(reopen(doc).page(0).shape(2).fields[0]!.text).toBe('4.0');
	});

	it('keeps formatting runs around a field', () => {
		const doc = open();
		const shape = doc.page(0).shape(1);
		const length = shape.text!.length;
		const count = shape.characterRuns.length;
		shape.insertField(3, 'PinX', '0.0');
		const saved = reopen(doc).page(0).shape(1);
		expect(saved.text).toHaveLength(length + 1);
		expect(saved.characterRuns).toHaveLength(count);
		expect(saved.fields).toHaveLength(1);
	});

	it('gives a first text to shapes, groups and pictures', () => {
		const doc = open();
		const page = doc.page(0);
		for (const id of [4, 10, 14]) {
			expect(page.shape(id).text).toBeUndefined();
			page.shape(id).text = `Text ${id}\n`;
		}
		page.shape(8).insertField(0, '"oval "&Width');
		const saved = reopen(doc).page(0);
		expect([4, 10, 14].map((id) => saved.shape(id).text)).toEqual(['Text 4\n', 'Text 10\n', 'Text 14\n']);
		expect(saved.shape(8).text).toBe('\ufffc\n');
		expect(saved.shape(8).fields[0]!.text).toBe('oval 1"');
	});

	it('empties a text and fills it again', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.text = '';
		expect(reopen(doc).page(0).shape(2).text).toBe('');
		box.text = 'Again\n';
		expect(reopen(doc).page(0).shape(2).text).toBe('Again\n');
	});

	it('refuses bad places, formulas and formats without a change', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		expectRefusal(doc, 'invalid-text-position', () => box.insertField(4, 'Width'));
		expectRefusal(doc, 'formula', () => box.insertField(0, 'Width+'));
		expectRefusal(doc, 'invalid-field-format', () => box.insertField(0, 'Width', 1.5));
		expectRefusal(doc, 'missing-field', () => box.setField(0, { formula: '1' }));
		expectRefusal(doc, 'missing-field', () => box.deleteField(0));
		box.insertField(0, 'Width');
		box.setUserRow('Copy', { formula: 'Fields.Value' });
		expectRefusal(doc, 'referenced-field', () => box.deleteField(0));
	});
});

describe('VSD rows with formulas', () => {
	it('adds, changes and deletes actions', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.setAction('Grow', {
			menu: 'Say "hi"',
			action: 'SETF(GetRef(Width),"3 in")',
			checked: true,
			beginGroup: true,
		});
		box.setAction('Hide', { menu: '&Hide', invisible: true, sortKey: 'b' });
		expect(reopen(doc).page(0).shape(2).actions).toEqual([
			{
				name: 'Grow',
				menu: 'Say "hi"',
				prompt: '',
				action: 'SETF(GetRef(Width),"3 in")',
				checked: true,
				disabled: false,
				invisible: false,
				beginGroup: true,
				sortKey: '',
			},
			expect.objectContaining({ name: 'Hide', menu: '&Hide', invisible: true, sortKey: 'b' }),
		]);
		box.setAction('Grow', { action: '', disabled: true });
		expect(box.actions[0]).toMatchObject({ action: '', disabled: true, checked: true });
		box.deleteAction('Hide');
		expect(reopen(doc).page(0).shape(2).actions).toHaveLength(1);
	});

	it('calculates user cells and shape data and keeps them up to date', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.setUserRow('Total', { formula: 'Width*2' });
		box.setUserRow('Text', { formula: '"T "&User.Total', prompt: 'a "b"' });
		box.setProperty('Length', { formula: 'User.Total+1 in', type: 'number' });
		box.transform = { ...box.transform!, width: 3 };
		const saved = reopen(doc).page(0).shape(2);
		expect(saved.userRows).toEqual([
			{ name: 'Total', value: 6, formula: 'Width*2', prompt: '' },
			{ name: 'Text', value: 'T 6"', formula: '"T "&User.Total', prompt: 'a "b"' },
		]);
		expect(saved.properties[0]).toMatchObject({ value: 7, formula: 'User.Total+1 in' });
		// A constant takes the place of the formula, and its readers follow.
		saved.setUserRow('Total', { value: 'x' });
		expect(saved.userRows[1]!.value).toBe('T x');
		expect(saved.userRows[0]!.formula).toBeUndefined();
	});

	it('keeps the edits when document properties change between them', () => {
		const doc = open();
		doc.page(0).shape(2).insertField(0, 'Width');
		doc.documentProperties.setBuiltIn('title', 'Fields');
		doc.page(0).shape(2).setAction('A', { menu: 'a' });
		const saved = reopen(doc);
		expect(saved.page(0).shape(2).fields).toHaveLength(1);
		expect(saved.page(0).shape(2).actions).toHaveLength(1);
		expect(saved.documentProperties.builtIn.title).toBe('Fields');
	});

	it('refuses a value together with a formula', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		expectRefusal(doc, 'unsupported-row-field', () => box.setUserRow('A', { value: 1, formula: '2' }));
	});
});
