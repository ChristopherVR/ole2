import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdShape } from '../src/index.js';

const rich = new Uint8Array(
	readFileSync(new URL('./fixtures/vsd/native-rich.vsd', import.meta.url)),
);
const open = (): VsdDocument => new VsdDocument(new Uint8Array(rich));
const saved = (doc: VsdDocument, page: number, id: number): VsdShape =>
	new VsdDocument(doc.getBytes()).page(page).shape(id);

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.getBytes();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(doc.getBytes(), before)).toBe(0);
	expect(doc.revision).toBe(revision);
}

describe('VSD user cells and shape data', () => {
	it('adds, changes and deletes user cells', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.setUserRow('Extra', { value: 7 });
		box.setUserRow('Words', { value: 'hey', prompt: 'ask' });
		box.setUserRow('Flag', { value: true });
		box.setUserRow('extra', { value: -1.5 });
		box.setUserRow('Words', { value: 12 });
		expect(saved(doc, 0, 2).userRows).toEqual([
			{ name: 'Extra', value: -1.5, prompt: '' },
			{ name: 'Words', value: 12, prompt: 'ask' },
			{ name: 'Flag', value: true, prompt: '' },
		]);
		box.setUserRow('Words', { value: 'text again' });
		box.deleteUserRow('Extra');
		expect(saved(doc, 0, 2).userRows).toEqual([
			{ name: 'Words', value: 'text again', prompt: 'ask' },
			{ name: 'Flag', value: true, prompt: '' },
		]);
	});

	it('writes every field of shape data', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		const cost = {
			label: 'Cost',
			value: 'abc',
			type: 'list',
			format: 'abc;def',
			prompt: 'why',
			sortKey: '1',
			invisible: true,
			ask: true,
		} as const;
		box.setProperty('Cost', cost);
		box.setProperty('Empty', {});
		expect(saved(doc, 0, 2).properties).toEqual([
			{ name: 'Cost', ...cost },
			{
				name: 'Empty',
				label: '',
				value: '',
				type: 'string',
				format: '',
				prompt: '',
				sortKey: '',
				invisible: false,
				ask: false,
			},
		]);
		box.setProperty('Cost', { type: 'number', value: 12.5, invisible: false });
		expect(saved(doc, 0, 2).properties[0]).toEqual({
			name: 'Cost',
			...cost,
			type: 'number',
			value: 12.5,
			invisible: false,
		});
		box.deleteProperty('Cost');
		box.deleteProperty('Empty');
		expect(saved(doc, 0, 2).properties).toEqual([]);
	});

	it('keeps rows in groups and copies apart', () => {
		const doc = open();
		const page = doc.page(0);
		const group = page.shape(14);
		group.setUserRow('Owner', { value: 'group' });
		page.shape(12).setUserRow('Owner', { value: 'child' });
		const copy = group.duplicate();
		copy.setUserRow('Owner', { value: 'copy' });
		const reopened = new VsdDocument(doc.getBytes()).page(0);
		expect(reopened.shape(14).userRows).toEqual([{ name: 'Owner', value: 'group', prompt: '' }]);
		expect(reopened.shape(12).userRows).toEqual([{ name: 'Owner', value: 'child', prompt: '' }]);
		expect(reopened.shape(copy.id).userRows[0]!.value).toBe('copy');
	});

	it('refuses bad names and values without a change', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		box.setUserRow('A', { value: 1 });
		expectRefusal(doc, 'invalid-name', () => box.setUserRow('1 two', { value: 1 }));
		expectRefusal(doc, 'invalid-row-value', () => box.setUserRow('A', { value: NaN }));
		expectRefusal(doc, 'invalid-row-value', () => box.setUserRow('A', { value: 'a\0b' }));
		expectRefusal(doc, 'string-length', () => box.setUserRow('A', { value: 'x'.repeat(32_001) }));
		expectRefusal(doc, 'unsupported-row-field', () =>
			box.setUserRow('A', { label: 'x' } as object),
		);
		expectRefusal(doc, 'missing-row', () => box.deleteUserRow('B'));
		expectRefusal(doc, 'missing-row', () => box.deleteAction('B'));
		expect(box.actions).toEqual([]);
	});
});

describe('VSD row texts of more than 255 characters', () => {
	it.each([255, 256, 32_000])('keeps %i characters', (length) => {
		const doc = open();
		doc.page(0).shape(2).setUserRow('A', { value: 'x'.repeat(length) });
		expect(saved(doc, 0, 2).userRows.find(({ name }) => name === 'A')!.value).toBe('x'.repeat(length));
	});
});

describe('VSD connection points', () => {
	it('adds, moves and deletes points', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		expect(box.addConnectionPoint({ x: 2, y: 0.5 })).toBe(0);
		expect(box.addConnectionPoint({ x: 0, y: 0.5 })).toBe(1);
		expect(box.addConnectionPoint({ x: 1, y: 1 })).toBe(2);
		box.transform = { ...box.transform!, width: 4 };
		box.setConnectionPoint(2, { x: 1 });
		box.deleteConnectionPoint(1);
		box.transform = { ...box.transform!, height: 2 };
		const direction = { directionX: 0, directionY: 0 };
		expect(saved(doc, 0, 2).connectionPoints).toEqual([
			{ x: 4, y: 1, ...direction },
			{ x: 1, y: 2, ...direction },
		]);
		expectRefusal(doc, 'missing-connection-point', () => box.setConnectionPoint(2, { x: 0 }));
		expectRefusal(doc, 'missing-connection-point', () => box.deleteConnectionPoint(-1));
		expectRefusal(doc, 'invalid-connection-point', () =>
			box.addConnectionPoint({ x: Infinity, y: 0 }),
		);
	});
});
