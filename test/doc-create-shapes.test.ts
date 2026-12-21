import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocModel, readDocObjects } from '../src/index.js';
import { DrawingEditor, writeArt } from '../src/doc-edit-drawing.js';
import { openEditSource } from '../src/doc-edit-source.js';
import { expectRefused } from './doc-edit-assert.js';
import { emf } from './doc-metafiles.js';

const file = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));
const load = (name: string) => file(`${name}.doc`);
const open = (name: string) => new DocDocument(load(name));
const png = file('objects-input-a.png');
const named = (doc: DocDocument, name: string) => doc.shapes.find((s) => s.details.name === name)!;
/** Shape by anchor order: id, story, type, text and picture. */
const list = (doc: DocDocument) => new DocDocument(doc.serialize()).shapes.map((s) => [s.details.story, s.details.shapeType, s.textBox?.text ?? s.details.blip?.format]);
const clean = (doc: DocDocument) => expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);

/** Every anchor index, text id and shape count of the drawing agrees with the tables. */
function consistent(doc: DocDocument): void {
	const bytes = doc.serialize(), src = openEditSource(bytes), drawing = new DrawingEditor(src);
	for (const [label, story] of [[0, 'main'], [1, 'headers']] as const) {
		const anchors = src.objects.floatingShapes.filter((s) => s.story === story);
		const spids = drawing.shapes(label).filter((s) => s.children!.some((c) => c.type === 0xf010)).map((s) => {
			const child = (type: number) => s.children!.find((c) => c.type === type)!.data;
			const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
			return [view(child(0xf010)).getInt32(0, true), view(child(0xf00a)).getUint32(0, true)] as const;
		});
		expect([...spids].sort((a, b) => a[0] - b[0])).toStrictEqual(anchors.map((s, i) => [i, s.spid]));
	}
	for (const box of doc.textBoxes) {
		const shape = src.objects.floatingShapes.find((s) => s.spid === box.shapeId)!;
		const same = doc.textBoxes.filter((b) => b.story === box.story).findIndex((b) => b.shapeId === box.shapeId);
		expect(shape.textboxId).toBe((same + 1) * 0x10000);
	}
	expect(writeArt(drawing.shapes(0)[0] ?? drawing.shapes(1)[0]!).length).toBeGreaterThan(8);
}

describe('DOC floating shapes', () => {
	it('creates the drawing, text boxes, shapes and pictures of a plain document', () => {
		const doc = open('rich-runs'), text = openStoryContext(doc.serialize()).text;
		const box = doc.addTextBox(3, 'Hello\nline two', { leftTwips: 4000, topTwips: 1000, widthTwips: 3000, heightTwips: 1200, name: 'Box', fillColor: 'FFFF00' });
		const oval = doc.addShape(0, { type: 'ellipse', relativeX: 'page', relativeY: 'margin', lineColor: '#FF0000', lineWidthPt: 3, rotationDegrees: -30, wrap: 'none', behindText: true });
		const picture = doc.addFloatingPicture(doc.paragraphs[2]!.cpStart, png, { widthTwips: 2000, alt: 'Alt text' });
		const labelled = doc.addShape(20, { type: 2, text: 'inside', lineColor: null, fillOpacity: 0.5 });
		expect(list(doc)).toStrictEqual([['main', 3, undefined], ['main', 202, 'Hello\rline two'], ['main', 2, 'inside'], ['main', 75, 'png']]);
		expect(box.details).toMatchObject({ leftTwips: 4000, topTwips: 1000, widthTwips: 3000, heightTwips: 1200, relativeX: 'column', relativeY: 'paragraph', wrap: 'square', name: 'Box', fill: { enabled: true, colorRgb: 0xffff00 } });
		expect(oval.details).toMatchObject({ relativeX: 'page', relativeY: 'margin', wrap: 'none', behindText: true, rotationDegrees: 330, line: { colorRgb: 0xff0000, widthEmu: 38100 } });
		expect(picture.details).toMatchObject({ widthTwips: 2000, heightTwips: 1500, alt: 'Alt text', isPicture: true });
		expect(labelled.details).toMatchObject({ line: { enabled: false }, fill: { opacity: 0.5 } });
		consistent(doc);
		clean(doc);
		box.textBox!.text = 'Changed';
		doc.paragraphs[0]!.insertBefore('Earlier text');
		box.remove();
		expect(list(doc)).toStrictEqual([['main', 3, undefined], ['main', 2, 'inside'], ['main', 75, 'png']]);
		consistent(doc);
		for (const shape of [labelled, oval, picture]) shape.remove();
		doc.paragraphs[0]!.remove();
		expect(openStoryContext(doc.serialize()).text).toBe(text);
		expect(() => oval.details).toThrow('stale-shape');
		clean(doc);
	});

	it('keeps text boxes and anchors matched when boxes come and go', () => {
		const doc = open('structure-textbox');
		const [one, two] = doc.shapes, second = doc.textBoxes[1]!;
		doc.addTextBox(5, 'Middle');
		consistent(doc);
		one!.remove();
		expect(second.text).toBe('Text box two');
		expect(second.shapeId).toBe(two!.details.spid);
		expect(list(doc).map((s) => s[2])).toStrictEqual(['Middle', 'Text box two']);
		consistent(doc);
		two!.remove();
		doc.shapes[0]!.remove();
		expect([doc.textBoxes.length, openStoryContext(doc.serialize()).extents.textboxes.length]).toStrictEqual([0, 0]);
		expect(doc.addTextBox(1, 'Again').textBox!.text).toBe('Again');
		consistent(doc);
	});

	it('adds shapes to headers next to those of the main text', () => {
		const doc = open('structure-headers'), header = doc.headersFooters[1]!;
		doc.addTextBox(header.cpStart, 'Header box');
		doc.addShape(doc.headersFooters[7]!.cpStart, { type: 'diamond' });
		doc.addFloatingPicture(doc.headersFooters[7]!.cpStart, png);
		doc.addShape(2, { type: 'line', heightTwips: 0 });
		expect(list(doc)).toStrictEqual([['main', 20, undefined], ['headers', 202, 'Header box'], ['headers', 75, 'png'], ['headers', 4, undefined]]);
		expect(doc.textBoxes[0]!.story).toBe('headerTextboxes');
		consistent(doc);
		clean(doc);
		doc.shapes[1]!.remove();
		consistent(doc);
	});

	it('changes place, size, look and picture of shapes Word drew', () => {
		const doc = open('objects'), before = readDocObjects(doc.serialize())!;
		named(doc, 'FloatPng').replacePicture(emf(400, 300));
		named(doc, 'Rect').setFormat({ fillColor: '0000FF', lineColor: null, widthTwips: 4000 });
		named(doc, 'FloatJpg').setFormat({ relativeX: 'margin', relativeY: 'page', leftTwips: 0, topTwips: 10, wrap: 'none', behindText: true });
		named(doc, 'Tbox').setFormat({ name: 'Renamed' });
		const after = new DocDocument(doc.serialize());
		expect(named(after, 'FloatPng').details).toMatchObject({ blip: { format: 'emf' }, widthTwips: 2000 });
		expect(named(after, 'Rect').details).toMatchObject({ widthTwips: 4000, heightTwips: 1200, fill: { enabled: true, colorRgb: 0x0000ff }, line: { enabled: false } });
		expect(named(after, 'FloatJpg').details).toMatchObject({ relativeX: 'margin', relativeY: 'page', leftTwips: 0, topTwips: 10, wrap: 'none', behindText: true, blip: { format: 'jpeg' } });
		expect(named(after, 'Renamed').textBox!.text).toBe('Textbox content');
		expect(readDocObjects(doc.serialize())!.inlinePictures).toStrictEqual(before.inlinePictures);
		consistent(doc);
	});

	it('refuses shapes outside the main text and headers and wrong values', () => {
		const bytes = load('rich-runs');
		expectRefused(load('structure-notes'), (d) => d.addTextBox(d.footnotes[0]!.cpStart, 'x'), 'drawing-outside-main-text');
		expectRefused(bytes, (d) => d.addShape(0, { type: 'line', text: 'x' }), 'text-in-line');
		expectRefused(bytes, (d) => d.addShape(0, { fillColor: 'red' }), 'invalid-formatting');
		expectRefused(bytes, (d) => d.addShape(0, { type: 75 }), 'invalid-formatting');
		expectRefused(load('objects'), (d) => named(d, 'Rect').replacePicture(png), 'not-a-picture');
		expectRefused(load('objects'), (d) => named(d, 'Rect').setFormat({ widthTwips: -1 }));
	});
});
