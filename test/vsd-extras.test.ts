import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError, VsdDocument, type VsdShape } from '../src/index.js';

const extras = new Uint8Array(readFileSync(new URL('./fixtures/vsd/native-extras.vsd', import.meta.url)));
const open = (): VsdDocument => new VsdDocument(new Uint8Array(extras));
const reopen = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.getBytes());
const [GUIDES, REFERENCES, LINKS, CONTAINER] = [0, 4, 5, 6];
const DATE = new Date('2026-12-22T03:58:55Z');

const expectRefusal = (doc: VsdDocument, edit: () => unknown, reason: string): void => {
	const bytes = doc.getBytes();
	const { revision, dirty } = doc;
	expect(edit).toThrow(reason);
	expect(edit).toThrow(UnsupportedOle2EditError);
	expect(Buffer.compare(doc.getBytes(), bytes)).toBe(0);
	expect([doc.revision, doc.dirty]).toEqual([revision, dirty]);
};
const formula = (shape: VsdShape, cell: string): string => shape.cell(cell).formula;

describe('deleting VSD shapes that others read', () => {
	it('leaves the last results as constants', () => {
		const doc = open();
		const page = doc.page(REFERENCES);
		const reader = page.shape(2);
		const { width } = reader.transform!;
		expect(formula(reader, 'Width')).toContain('Sheet.1!Width');
		page.shape(1).delete();
		const saved = reopen(doc).page(REFERENCES).shape(2);
		expect(saved.transform!.width).toBe(width);
		expect(formula(saved, 'Width')).not.toContain('Sheet.1');
		expect(saved.userRows).toEqual([{ name: 'Name', value: 4, prompt: '' }]);
	});

	it('releases shapes from a deleted guide and copies guides', () => {
		const doc = open();
		const page = doc.page(GUIDES);
		const before = [3, 4].map((id) => page.shape(id).transform);
		const copy = page.shape(1).duplicate({ x: 0, y: 1 });
		expect(copy.kind).toBe('guide');
		page.shape(1).delete();
		page.shape(2).delete();
		const saved = reopen(doc).page(GUIDES);
		expect(saved.shapes.map(({ id }) => id)).not.toContain(1);
		[3, 4].forEach((id, i) => {
			expect(saved.shape(id).transform!.pinX).toBeCloseTo(before[i]!.pinX, 9);
			expect(saved.shape(id).transform!.pinY).toBeCloseTo(before[i]!.pinY, 9);
			expect(formula(saved.shape(id), 'PinY')).not.toContain('Align');
		});
	});
});

describe('VSD hyperlinks', () => {
	it('reads what Visio stored', () => {
		const page = open().page(LINKS);
		expect(page.hyperlinks.map(({ name, address }) => [name, address])).toEqual([
			['OnPage', 'https://example.invalid/page'],
		]);
		expect(page.shape(1).hyperlinks).toEqual([
			{
				name: 'Site',
				description: 'Example',
				address: 'https://example.invalid/a',
				subAddress: '',
				extraInfo: '',
				frame: '',
				sortKey: '',
				newWindow: false,
				isDefault: false,
				invisible: false,
			},
			{
				name: 'Quoted',
				description: '',
				address: 'https://example.invalid/?q="x"',
				subAddress: 'part',
				extraInfo: 'a=1',
				frame: 'main',
				sortKey: 'k9',
				newWindow: true,
				isDefault: true,
				invisible: false,
			},
		]);
	});

	it('changes, adds and deletes links of shapes and pages', () => {
		const doc = open();
		const page = doc.page(LINKS);
		page.shape(1).setHyperlink('Quoted', { address: 'https://example.invalid/new', isDefault: false });
		page.shape(1).deleteHyperlink('Site');
		page.shape(2).setHyperlink('First', { address: 'a "quoted" place', invisible: true });
		page.shape(2).setHyperlink('Next', { subAddress: 'Guides' });
		page.setHyperlink('Other', { description: 'Second of the page' });
		const saved = reopen(doc).page(LINKS);
		const [quoted, ...rest] = saved.shape(1).hyperlinks;
		expect(rest).toEqual([]);
		expect(quoted).toMatchObject({ address: 'https://example.invalid/new', isDefault: false, frame: 'main' });
		expect(saved.shape(2).hyperlinks).toMatchObject([
			{ name: 'First', address: 'a "quoted" place', invisible: true },
			{ name: 'Next', address: '', subAddress: 'Guides' },
		]);
		expect(saved.hyperlinks.map(({ name }) => name)).toEqual(['OnPage', 'Other']);
		expectRefusal(doc, () => page.shape(1).deleteHyperlink('Site'), 'missing-row');
	});
});

describe('VSD comments', () => {
	it('reads text, writer, shape and place', () => {
		const { comments } = open().page(LINKS);
		expect(comments.map(({ text, author, initials, shapeId, x, y }) => [text, author, initials, shapeId, x, y])).toEqual([
			['First', 'Test User', 'TU', 1, 3, 2],
			['Second', 'Test User', 'TU', 2, 7, 2],
			['Page', 'Test User', 'TU', undefined, 0.25, 0.5],
			['Third "quoted"', 'Test User', 'TU', 1, 3.25, 1.75],
		]);
		expect(comments.every(({ date }) => date.getUTCFullYear() === 2026)).toBe(true);
	});

	it('adds, changes and deletes them', () => {
		const doc = open();
		const page = doc.page(REFERENCES);
		const long = 'Long text. '.repeat(60);
		expect(page.addComment({ text: long, author: 'Other Person', date: DATE, shapeId: 1 })).toBe(0);
		expect(page.addComment({ text: 'On the page', author: 'Test User', date: DATE })).toBe(1);
		page.setComment(1, { text: 'Say "yes"', date: DATE });
		const saved = reopen(doc).page(REFERENCES);
		expect(saved.comments).toEqual([
			{ index: 0, text: long, author: 'Other Person', initials: 'OP', date: DATE, shapeId: 1, x: 3, y: 2 },
			{ index: 1, text: 'Say "yes"', author: 'Test User', initials: 'TU', date: DATE, x: 0.25, y: 0.5 },
		]);
		page.deleteComment(0);
		expect(reopen(doc).page(REFERENCES).comments.map(({ text }) => text)).toEqual(['Say "yes"']);
		expectRefusal(doc, () => page.deleteComment(1), 'missing-comment');
		expectRefusal(doc, () => page.addComment({ text: 'x', author: ' ' }), 'invalid-comment');
		expectRefusal(doc, () => page.addComment({ text: 'x', author: 'A', shapeId: 99 }), 'missing-shape');
	});

	it('takes them along when their shape moves, is copied or goes', () => {
		const doc = open();
		const page = doc.page(LINKS);
		page.shape(1).transform = { ...page.shape(1).transform!, pinX: 7, pinY: 7 };
		const places = () => page.comments.filter(({ shapeId }) => shapeId === 1).map(({ x, y }) => [x, y]);
		expect(places()).toEqual([[8, 7.5], [8.25, 7.25]]);
		const copy = page.shape(1).duplicate({ x: 1, y: 0 });
		expect(page.comments.filter(({ shapeId }) => shapeId === copy.id).map(({ text }) => text)).toEqual([
			'First',
			'Third "quoted"',
		]);
		page.shape(1).delete();
		expect(places()).toEqual([]);
		expect(reopen(doc).page(LINKS).comments).toHaveLength(4);
	});
});

describe('VSD containers', () => {
	it('reads members and containers', () => {
		const page = open().page(CONTAINER);
		expect(page.shapes.map(({ isContainer }) => isContainer)).toEqual([false, false, true]);
		expect([...page.shape(3).containerMembers].sort()).toEqual([1, 2]);
		expect(page.shape(1).containers).toEqual([3]);
	});

	it('changes members and forgets deleted ones', () => {
		const doc = open();
		const page = doc.page(CONTAINER);
		page.shape(3).removeContainerMember(1);
		expect(page.shape(1).containers).toEqual([]);
		page.shape(3).addContainerMember(1);
		page.shape(2).delete();
		const saved = reopen(doc).page(CONTAINER);
		expect(saved.shape(3).containerMembers).toEqual([1]);
		saved.shape(3).delete();
		expect(saved.shape(1).containers).toEqual([]);
		expectRefusal(doc, () => page.shape(1).addContainerMember(3), 'not-a-container');
		expectRefusal(doc, () => page.shape(3).addContainerMember(3), 'circular-container');
	});

	it('draws a container around shapes, behind them', () => {
		const doc = open();
		const page = doc.page(REFERENCES);
		const box = page.addContainer([1, 2], { margin: 0.5, text: 'Box\n' });
		const saved = reopen(doc).page(REFERENCES);
		expect(saved.topLevelShapeIds![0]).toBe(box.id);
		expect(saved.shape(box.id)).toMatchObject({ isContainer: true, text: 'Box\n' });
		expect([...saved.shape(box.id).containerMembers].sort()).toEqual([1, 2]);
		expectRefusal(doc, () => page.addContainer([]), 'invalid-container');
	});

	it('fits and grows containers as Visio 16 did', () => {
		const doc = new VsdDocument(
			new Uint8Array(readFileSync(new URL('./fixtures/vsd/native-containers.vsd', import.meta.url))),
		);
		const cells = ['PinX', 'PinY', 'Width', 'Height'];
		expect(doc.pages).toHaveLength(16);
		for (const page of doc.pages) {
			const box = page.shapes.find(({ isContainer }) => isContainer)!;
			const extra = page.shapes.find(({ name }) => name === 'Extra')!;
			const old = ['Width', 'Height', 'PinX', 'PinY'].map((name) => [name, box.cell(name).value as number] as const);
			const check = (result: string): void => {
				for (const cell of cells) {
					expect(box.cell(cell).value, `${page.name} ${result} ${cell}`).toBeCloseTo(
						page.cell(`User.${result}${cell}`).value as number, 6);
				}
				for (const [name, value] of old) box.setFormula(name, `${value} in`);
			};
			box.fitContainer();
			check('Fit');
			box.addContainerMember(extra.id, { resize: 'expand' });
			check('Grown');
			box.removeContainerMember(extra.id);
			box.addContainerMember(extra.id, { resize: 'setting' });
			for (const [name, value] of old) expect(box.cell(name).value).toBeCloseTo(value, 9);
		}
	});

	it('draws a container with a heading and moves it with its members', () => {
		const doc = open();
		const page = doc.page(REFERENCES);
		const box = page.addContainer([1, 2], { margin: 0.25, heading: 'Team', resize: 'fit' });
		const heading = page.shapes.find(({ parentId }) => parentId === box.id)!;
		expect(heading.text).toBe('Team\n');
		const size = (): number[] => ['PinX', 'PinY', 'Width', 'Height'].map((cell) => box.cell(cell).value as number);
		const before = size();
		// The heading already has its room.
		box.fitContainer();
		size().forEach((value, i) => expect(value).toBeCloseTo(before[i]!, 9));
		const pins = [1, 2].map((id) => page.shape(id).cell('PinX').value as number);
		box.moveContainer(0.5, -0.25);
		expect(size()[0]).toBeCloseTo(before[0]! + 0.5, 9);
		expect(size()[1]).toBeCloseTo(before[1]! - 0.25, 9);
		[1, 2].forEach((id, i) => expect(page.shape(id).cell('PinX').value).toBeCloseTo(pins[i]! + 0.5, 9));
		const added = page.addShape({ kind: 'rectangle', pinX: 9, pinY: 9, width: 1, height: 1 });
		box.addContainerMember(added.id, { resize: 'setting' });
		expect((box.cell('PinX').value as number) + (box.cell('Width').value as number) / 2).toBeCloseTo(9.75, 9);
		expectRefusal(doc, () => page.addContainer([1], { heading: 'x', headingHeight: 0 }), 'invalid-container');
	});
});
