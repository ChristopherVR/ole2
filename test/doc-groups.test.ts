import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, readDocModel } from '../src/index.js';
import type { DocEditableShape, DocEditableShapeMember } from '../src/index.js';
import { DrawingEditor } from '../src/doc-edit-drawing.js';
import { openEditSource } from '../src/doc-edit-source.js';

const file = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));
const png = file('objects-input-a.png');
const textOf = (doc: DocDocument) => doc.paragraphs.map((p) => p.text);
const reopen = (doc: DocDocument) => {
	const saved = doc.serialize();
	expect(readDocModel(saved).warnings).toStrictEqual([]);
	// Shape counts of the drawing match its shapes.
	for (const label of [0, 1]) {
		const shapes = new DrawingEditor(openEditSource(saved)).shapes(label).map((s) => s.children!.find((c) => c.type === 0xf00a)!.data.slice(0, 4).join());
		expect(new Set(shapes).size).toBe(shapes.length);
	}
	return new DocDocument(saved);
};
const expectRefused = (doc: DocDocument, edit: () => void, reason: string) => {
	const before = [doc.serialize(), doc.revision];
	expect(edit).toThrow(reason);
	expect([doc.serialize(), doc.revision]).toStrictEqual(before);
};
type Tree = [string | undefined, number[], string | undefined, Tree[]];
const tree = (s: DocEditableShape | DocEditableShapeMember): Tree => {
	const d = s.details;
	return [d.name, [d.leftTwips, d.topTwips, d.widthTwips, d.heightTwips], s.textBox?.text, s.members.map(tree)];
};
const named = (doc: DocDocument, name: string) => doc.shapes.find((s) => s.details.name === name)!;
const group = () => {
	const doc = new DocDocument(file('shapes-group.doc'));
	return { doc, g: named(doc, 'G2') };
};
const linked = () => new DocDocument(file('shapes-linked.doc'));
const lines = Array.from({ length: 12 }, (_, i) => `line ${i + 1}`).join('\r');
const texts = (doc: DocDocument) => Object.fromEntries(doc.shapes.map((s) => [s.details.name ?? '', s.textBox?.text]));

describe('DOC grouped shapes', () => {
	it('lists the members Word grouped with their place in the outermost group', () => {
		expect(tree(group().g)).toStrictEqual(['G2', [-440, 560, 4000, 2800], undefined, [
			['G1', [0, 0, 4000, 1400], undefined, [['R1', [0, 0, 1600, 800], undefined, []], ['T1', [2000, 400, 2000, 1000], 'Box text', []]]],
			['O1', [200, 2000, 800, 800], undefined, []],
		]]);
	});

	it('changes, adds and deletes members and fits the group around them', () => {
		const { doc, g } = group();
		const [inner, circle] = g.members;
		circle!.setFormat({ leftTwips: 2600, topTwips: 2200, widthTwips: 1600, fillColor: '00FF00' });
		inner!.members[0]!.setFormat({ leftTwips: -400, name: 'Moved' });
		inner!.members[1]!.textBox!.text = 'New text';
		inner!.addMember({ picture: png, widthTwips: 600, leftTwips: 0, topTwips: 1500, name: 'Pic' });
		const box = g.addMember({ type: 'textBox', text: 'Added', leftTwips: 4600, topTwips: 0, name: 'Box' });
		expect(box.textBox!.text).toBe('Added');
		const after = reopen(doc), next = named(after, 'G2');
		expect(tree(next)).toStrictEqual(['G2', [-840, 560, 6040, 3000], undefined, [
			['G1', [0, 0, 4400, 1950], undefined, [
				['Moved', [0, 0, 1600, 800], undefined, []], ['T1', [2400, 400, 2000, 1000], 'New text', []], ['Pic', [0, 1500, 600, 450], undefined, []],
			]],
			['O1', [3000, 2200, 1600, 800], undefined, []],
			['Box', [4600, 0, 1440, 720], 'Added', []],
		]]);
		expect(next.members[1]!.details.fill?.colorRgb).toBe(0x00ff00);
		expect(next.members[0]!.members[2]!.details.blip?.format).toBe('png');
		next.members[0]!.members[1]!.remove();
		next.members[2]!.remove();
		next.members[1]!.remove();
		const last = reopen(after);
		expect(last.textBoxes).toHaveLength(0);
		expect(named(last, 'G2').details).toMatchObject({ widthTwips: 1600, heightTwips: 1950 });
		expect(textOf(last)).toStrictEqual(textOf(group().doc));
	});

	it('scales a group with its members, and gives its colours to them', () => {
		const { doc, g } = group();
		g.setFormat({ widthTwips: 8000, heightTwips: 5600, lineColor: 'FF0000' });
		const after = named(reopen(doc), 'G2');
		expect(after.members[1]!.details).toMatchObject({ leftTwips: 400, topTwips: 4000, widthTwips: 1600, heightTwips: 1600, line: { colorRgb: 0xff0000 } });
	});

	it('ungroups and groups again without moving anything', () => {
		const { doc, g } = group();
		const parts = g.ungroup();
		expect(parts.map((p) => p.details.name)).toStrictEqual(['G1', 'O1']);
		parts[0]!.ungroup();
		const flat = reopen(doc);
		expect(flat.shapes.map(tree)).toStrictEqual([
			['R2', [4560, 4560, 600, 600], undefined, []], ['R1', [-440, 560, 1600, 800], undefined, []],
			['T1', [1560, 960, 2000, 1000], 'Box text', []], ['O1', [-240, 2560, 800, 800], undefined, []],
		]);
		const made = flat.groupShapes([named(flat, 'T1'), named(flat, 'O1'), named(flat, 'R1')], { name: 'Again' });
		expect(tree(made)).toStrictEqual(['Again', [-440, 560, 4000, 2800], undefined, [
			['R1', [0, 0, 1600, 800], undefined, []], ['T1', [2000, 400, 2000, 1000], 'Box text', []], ['O1', [200, 2000, 800, 800], undefined, []],
		]]);
		const again = reopen(flat);
		expect(again.shapes).toHaveLength(2);
		named(again, 'Again').remove();
		expect(reopen(again).shapes.map((s) => s.details.name)).toStrictEqual(['R2']);
	});

	it('refuses edits that would lose the group', () => {
		const { doc, g } = group();
		const [inner, circle] = g.members;
		expectRefused(doc, () => circle!.addMember({}), 'not-a-group');
		expectRefused(doc, () => circle!.setFormat({ wrap: 'tight' }), 'group-member');
		expectRefused(doc, () => circle!.replacePicture(png), 'not-a-picture');
		expectRefused(doc, () => named(doc, 'R2').ungroup(), 'not-a-group');
		expectRefused(doc, () => doc.groupShapes([g]), 'invalid-group');
		named(doc, 'R2').setFormat({ relativeX: 'page' });
		expectRefused(doc, () => doc.groupShapes([g, named(doc, 'R2')]), 'different-positions');
		inner!.members[1]!.remove();
		expectRefused(doc, () => inner!.members[0]!.remove(), 'last-group-member');
		g.setFormat({ rotationDegrees: 30 });
		expectRefused(doc, () => g.ungroup(), 'rotated-group');
		expect(() => { inner!.remove(); inner!.remove(); }).toThrow('stale-shape');
	});
});

describe('DOC WordArt', () => {
	it('adds text drawn as a shape and changes it', () => {
		const doc = createDoc();
		doc.paragraphs[0]!.text = 'Body';
		doc.addShape(0, { wordArt: { text: 'Two\nlines', font: 'Impact', italic: true }, fillColor: '3366CC', name: 'W' });
		const after = reopen(doc), art = named(after, 'W');
		expect(art.details).toMatchObject({ shapeType: 136, wordArt: { text: 'Two\nlines', font: 'Impact', bold: false, italic: true } });
		art.setFormat({ wordArt: { text: 'Other', bold: true } });
		expect(named(reopen(after), 'W').details.wordArt).toStrictEqual({ text: 'Other', font: 'Impact', bold: true, italic: true });
		expectRefused(after, () => art.setFormat({ wordArt: { text: '' } }), 'invalid-text');
		expectRefused(after, () => after.addShape(0, { type: 1, wordArt: { text: 'x' } }), 'invalid-formatting');
		const plain = after.addShape(0);
		expectRefused(after, () => plain.setFormat({ wordArt: { text: 'x' } }), 'not-word-art');
	});
});

describe('DOC linked text boxes', () => {
	it('shows the text of a chain in each of its boxes', () => {
		const doc = linked();
		expect(texts(doc)).toStrictEqual({ '': 'Other', B3: lines, B2: lines, B1: lines });
	});

	it('ends a chain and starts one', () => {
		const doc = linked();
		named(doc, 'B2').unlink();
		expect(texts(reopen(doc))).toStrictEqual({ '': 'Other', B3: '', B2: lines, B1: lines });
		named(doc, 'B1').unlink();
		named(doc, 'B1').linkTo(named(doc, 'B3'));
		const after = reopen(doc);
		expect(texts(after)).toStrictEqual({ '': 'Other', B3: lines, B2: '', B1: lines });
		expect(after.textBoxes).toHaveLength(3);
		named(after, 'B3').textBox!.text = 'Shared';
		expect(texts(reopen(after))).toStrictEqual({ '': 'Other', B3: 'Shared', B2: '', B1: 'Shared' });
	});

	it('keeps the text while a box of the chain is left', () => {
		const doc = linked();
		named(doc, 'B1').remove();
		expect(texts(reopen(doc))).toStrictEqual({ '': 'Other', B3: lines, B2: lines });
		named(doc, 'B3').remove();
		named(doc, 'B2').remove();
		expect(texts(reopen(doc))).toStrictEqual({ '': 'Other' });
		expect(doc.textBoxes).toHaveLength(1);
	});

	it('refuses links that would hide text', () => {
		const doc = linked(), other = doc.shapes.find((s) => s.details.name === undefined)!;
		expectRefused(doc, () => named(doc, 'B3').linkTo(other), 'text-box-not-empty');
		expectRefused(doc, () => named(doc, 'B1').linkTo(other), 'text-box-already-linked');
		expectRefused(doc, () => other.unlink(), 'text-box-not-linked');
		const plain = doc.addShape(0);
		expectRefused(doc, () => named(doc, 'B3').linkTo(plain), 'not-a-text-box');
	});
});
