import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';
import { listCompoundFile } from '../src/ole2-tree-write.js';
import { objectType, PO } from '../src/pub/contents.js';
import { childrenOf, numberOf } from '../src/pub/fields.js';
import { PubSession } from '../src/pub/session.js';

const bytes = new Uint8Array(readFileSync(new URL('./fixtures/pub/publication.pub', import.meta.url)));
const PNG = new Uint8Array(
	Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'),
);

/** Publisher refuses a file whose lists of frames and stories disagree with its shapes and text. */
function expectIndexes(document: PubDocument): void {
	const session = new PubSession(document.serialize());
	const objects = [...session.contents.objects.values()];
	const list = (type: number): number[] =>
		childrenOf(objects.find((object) => objectType(object) === type)?.fields, 2).map(
			(item) => numberOf(item.fields, type === PO.frameIndex ? 3 : 1) ?? 0,
		);
	expect(list(PO.storyIndex)).toEqual(session.quill.stories.map((story) => story.id));
	const frames = objects.filter((object) => objectType(object) === PO.shape && numberOf(object.fields, 0x27) !== undefined);
	expect([...list(PO.frameIndex)].sort()).toEqual(frames.map((object) => object.handle).sort());
}
/** Apply an edit, then check what a freshly opened copy reads. */
function edit(change: (document: PubDocument) => void): PubDocument {
	const document = parsePub(bytes);
	change(document);
	expect(document.dirty).toBe(true);
	expectIndexes(document);
	return parsePub(document.serialize());
}
const describeShape = (shape: PubShape): unknown => ({
	id: shape.id,
	type: shape.type,
	frame: shape.frame,
	rotation: shape.rotationDegrees,
	fill: shape.fill,
	line: shape.line,
	text: shape.text?.text,
	runs: shape.text?.runs,
	children: shape.children.map(describeShape),
});
const describePage = (document: PubDocument, index: number): unknown => document.pages[index]!.shapes.map(describeShape);
const ofType = (document: PubDocument, type: string): PubShape => document.pages[0]!.shapes.find((shape) => shape.type === type)!;
const near = (value: number, expected: number): void => expect(value).toBeCloseTo(expected, 2);

describe('Publisher editing', () => {
	it('writes the same model back when nothing changes', () => {
		const document = parsePub(bytes);
		expect(document.dirty).toBe(false);
		expect(document.serialize()).toEqual(bytes);
	});
	it('replaces text of any length and keeps the rest', () => {
		const before = parsePub(bytes);
		const long = 'word '.repeat(4000).trim();
		const after = edit((document) => {
			document.pages[0]!.shapes[0]!.text!.replaceText({ start: 0, end: 9 }, long);
		});
		const old = before.pages[0]!.shapes[0]!.text!.text;
		expect(after.pages[0]!.shapes[0]!.text!.text).toBe(long + old.slice(9));
		expect(after.pages[0]!.shapes.slice(1).map(describeShape)).toEqual(before.pages[0]!.shapes.slice(1).map(describeShape));
		for (const page of [1, 2]) expect(describePage(after, page)).toEqual(describePage(before, page));
		const other = (data: Uint8Array): unknown =>
			listCompoundFile(data)
				.nodes.map(({ path, data: content }) => [path.join('/'), content] as const)
				.filter(([path]) => !/^(Contents|Escher\/|Quill\/QuillSub\/CONTENTS)/.test(path))
				.sort(([a], [b]) => (a < b ? -1 : 1));
		expect(other(after.serialize())).toEqual(other(bytes));
	});
	it('formats characters and paragraphs', () => {
		const after = edit((document) => {
			const text = document.pages[0]!.shapes[0]!.text!;
			text.format({ bold: true, fontName: 'Verdana', fontSizePoints: 22, color: { rgb: '00AA55' }, underline: 'double' }, { start: 0, end: 9 });
			text.formatParagraphs({ alignment: 'right', leftIndentPoints: 18, spaceAfterPoints: 5, lineSpacing: { lines: 1.5 } }, text.paragraphs[1]);
		});
		const text = after.pages[0]!.shapes[0]!.text!;
		expect(text.runs[0]!.direct).toMatchObject({ bold: true, fontName: 'Verdana', fontSizePoints: 22, color: { rgb: '00AA55' }, underline: 'double' });
		expect(text.paragraphs[1]!.direct).toMatchObject({ alignment: 'right', leftIndentPoints: 18, spaceAfterPoints: 5, lineSpacing: { lines: 1.5 } });
		expect(text.text).toBe(parsePub(bytes).pages[0]!.shapes[0]!.text!.text);
	});
	it('moves, resizes, turns and flips shapes', () => {
		const after = edit((document) => {
			const shapes = document.pages[0]!.shapes;
			shapes[0]!.setFrame({ x: 50, y: 60, width: 320, height: 180 });
			shapes[1]!.flipHorizontal = true;
			shapes[2]!.rotationDegrees = 120;
		});
		const [first, second, third] = after.pages[0]!.shapes;
		near(first!.frame.x, 50);
		near(first!.frame.width, 320);
		expect(second!.flipHorizontal).toBe(true);
		expect(third!.rotationDegrees).toBe(120);
		near(third!.frame.width, parsePub(bytes).pages[0]!.shapes[2]!.frame.width);
	});
	it('scales a sideways child of a group the way Publisher does', () => {
		const child = (document: PubDocument): PubShape => ofType(document, 'group').children.find((shape) => shape.rotationDegrees === 90)!;
		const after = edit((document) => {
			const group = ofType(document, 'group');
			group.setFrame({ width: group.frame.width * 2 });
		});
		const old = child(parsePub(bytes)).frame;
		near(child(after).frame.width, old.width);
		near(child(after).frame.height, old.height * 2);
	});
	it('changes fill and line and replaces a picture', () => {
		const after = edit((document) => {
			const shapes = document.pages[0]!.shapes;
			shapes[1]!.setFill({ color: { rgb: 'FF00FF' }, opacity: 0.5 });
			shapes[2]!.setLine({ widthPoints: 5, dash: 'dash' });
			ofType(document, 'picture').replacePicture(PNG, { fileName: 'dot.png' });
		});
		expect(after.pages[0]!.shapes[1]!.fill).toMatchObject({ color: { rgb: 'FF00FF' } });
		expect(after.pages[0]!.shapes[2]!.line).toMatchObject({ widthPoints: 5, dash: 'dash' });
		expect(ofType(after, 'picture').picture!.data).toEqual(PNG);
	});
	it('adds text boxes, shapes, lines, pictures and tables', () => {
		const after = edit((document) => {
			const page = document.pages[2]!;
			page.addTextBox({ x: 50, y: 50, width: 200, height: 60 }, 'New box\nsecond');
			page.addShape('star5', { x: 60, y: 200, width: 80, height: 90 }).name = 'Star';
			page.addLine({ x: 300, y: 300 }, { x: 200, y: 250 });
			page.addPicture(PNG, { x: 300, y: 60, width: 50, height: 40 });
			page.addTable({ x: 50, y: 400, width: 300, height: 90, rows: 3, columns: 2, texts: [['a', 'b'], ['c']] });
		});
		const added = after.pages[2]!.shapes.slice(-5);
		expect(added.map((shape) => shape.type)).toEqual(['textBox', 'shape', 'line', 'picture', 'table']);
		expect(added[0]!.text!.text).toBe('New box\rsecond');
		expect(added[1]!.name).toBe('Star');
		expect(added[4]!.table!.cell(1, 0).text.text).toBe('c');
		expect(describePage(after, 0)).toEqual(describePage(parsePub(bytes), 0));
	});
	it('deletes shapes with their stories, also linked frames', () => {
		const before = parsePub(bytes);
		const after = edit((document) => {
			ofType(document, 'table').delete();
			ofType(document, 'group').delete();
			document.pages[1]!.shapes[0]!.delete();
		});
		expect(after.pages[0]!.shapes).toHaveLength(before.pages[0]!.shapes.length - 2);
		expect(after.pages[1]!.shapes).toHaveLength(before.pages[1]!.shapes.length - 1);
		expect(after.pages[1]!.shapes[0]!.linkedShapeIds).toHaveLength(1);
		expect(after.stories).toHaveLength(before.stories.length - 1);
	});
	it('adds and deletes pages', () => {
		const after = edit((document) => {
			const page = document.addPage({ after: document.pages[0]! });
			page.addTextBox({ x: 20, y: 20, width: 200, height: 40 }, 'Inserted page');
			page.name = 'Extra';
			document.pages[2]!.delete();
		});
		expect(after.pages).toHaveLength(3);
		expect(after.pages[1]!.name).toBe('Extra');
		expect(after.pages[1]!.shapes[0]!.text!.text).toBe('Inserted page');
		expect(describePage(after, 0)).toEqual(describePage(parsePub(bytes), 0));
	});
	it('changes table rows, columns and cells', () => {
		const after = edit((document) => {
			const table = ofType(document, 'table').table!;
			table.insertRow(1);
			table.cell(1, 1).text.text = 'new row';
			table.insertColumn(0);
			table.cell(0, 0).text.text = 'new col';
			table.setColumnWidth(2, 55);
		});
		const table = ofType(after, 'table').table!;
		expect([table.rowCount, table.columnCount]).toEqual([4, 4]);
		expect(table.cell(1, 2).text.text).toBe('new row');
		expect(table.cell(0, 0).text.text).toBe('new col');
		near(table.columnWidths[2]!, 55);
	});
	it('groups, ungroups, restacks and links', () => {
		const after = edit((document) => {
			const page = document.pages[0]!;
			page.shapes.at(-1)!.ungroup();
			page.group([page.shapes[1]!, page.shapes[2]!]).name = 'Pair';
			page.shapes[0]!.zOrder = 2;
			page.shapes[2]!.text!.addLink({ start: 0, end: 9 }, { url: 'https://example.org/a' });
		});
		const shapes = after.pages[0]!.shapes;
		expect(shapes.some((shape) => shape.name === 'Pair' && shape.children.length === 2)).toBe(true);
		expect(shapes[2]!.text!.links[0]).toMatchObject({ start: 0, end: 9, url: 'https://example.org/a' });
	});
	it('sets margins, vertical alignment, wrapping and page settings', () => {
		const document = parsePub(bytes);
		const box = document.pages[0]!.shapes[0]!;
		box.setMargins({ left: 10, top: 7 });
		box.verticalAlignment = 'middle';
		document.pages[0]!.shapes[1]!.wrap = 'topAndBottom';
		document.pages[0]!.shapes[2]!.wrap = 'tight';
		document.pages[0]!.ignoreMaster = true;
		document.pages[1]!.name = 'Renamed';
		const after = parsePub(document.serialize());
		const [first, second, third] = after.pages[0]!.shapes;
		expect(first!.margins).toMatchObject({ left: 10, top: 7, right: 2.88 });
		expect(first!.verticalAlignment).toBe('middle');
		expect([second!.wrap, third!.wrap]).toEqual(['topAndBottom', 'tight']);
		expect(after.pages[0]!.ignoreMaster).toBe(true);
		expect(after.pages[1]!.name).toBe('Renamed');
		// Publisher refuses a file in which the alignment is stored in 16 bits.
		const session = new PubSession(document.serialize());
		expect(session.fields(first!.id).find((field) => field.id === 0x35)!.data).toHaveLength(4);
	});
	it('refuses without a trace', () => {
		const document = parsePub(bytes);
		const shape = document.pages[0]!.shapes[0]!;
		const attempts: (() => unknown)[] = [
			() => shape.setFrame({ width: -1 }),
			() => shape.setFrame({ x: Number.NaN }),
			() => shape.text!.replaceText({ start: 0, end: 1e6 }, 'x'),
			() => ofType(document, 'picture').replacePicture(new Uint8Array([1, 2, 3])),
			() => document.pages[0]!.addShape('no-such-shape', { x: 0, y: 0, width: 10, height: 10 }),
			() => document.pages[0]!.group([shape]),
			() => ofType(document, 'table').table!.cell(99, 0).text,
		];
		for (const attempt of attempts) expect(attempt).toThrow(UnsupportedOle2EditError);
		expect(document.dirty).toBe(false);
		expect(document.revision).toBe(parsePub(bytes).revision);
		expect(document.serialize()).toEqual(bytes);
	});
});
